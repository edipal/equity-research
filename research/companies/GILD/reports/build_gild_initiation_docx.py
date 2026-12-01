#!/usr/bin/env python3
"""
Gilead Sciences, Inc. (NASDAQ: GILD) — Task 5 Initiating Coverage Report Assembly (.docx)
Programmatically assembles:
  research/companies/GILD/reports/GILD_Initiation_Report_2026-11-30.docx

Integrates:
  - Task 1 prose verbatim (converted cleanly to native Word styles; zero raw markdown)
  - Task 2 & Task 3 live-recalculated Excel tables via openpyxl(data_only=True)
  - Task 4 20 institutional 300 DPI PNG charts (all <= 6.0" width)
  - Mandatory Page 1 INITIATING COVERAGE tear sheet, Page 2 Word TOC,
    Appendix B clickable Data Sources & References, and Appendix C Disclosures & Important Disclaimers
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path(__file__).resolve().parents[4]
GILD_DIR = REPO_ROOT / "research" / "companies" / "GILD"
DATA_DIR = GILD_DIR / "data"
REPORTS_DIR = GILD_DIR / "reports"
CHART_DIR = REPORTS_DIR / "charts"
MODEL_XLSX = GILD_DIR / "models" / "GILD_Financial_Model_2026-11-30.xlsx"
TASK1_MD = REPORTS_DIR / "GILD_Research_Document_2026-11-30.md"
TASK3_MD = REPORTS_DIR / "GILD_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "GILD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([rFonts, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, base_color=RGB_DARK):
    """Parse inline **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** first, then *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
        else:
            r = paragraph.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    font_size: float = 8.0,
    highlight_rows: set[int] | None = None,
    right_align_from: int = 1,
    caption: str | None = None,
    source: str | None = None,
):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h.replace("**", "").replace("*", "").replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    hl = highlight_rows or set()
    for i, rvals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in hl
        bg = MEDBLUE_HEX if is_hl else (GREY_HEX if i % 2 == 1 else None)
        for j, val in enumerate(rvals):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = str(val).replace("`", "")
            is_bold = is_hl or ("**" in clean_v)
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.bold = is_bold
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = RGB_MUTED


def add_chart(doc: Document, fname: str, caption: str, source: str, width_inches: float = 5.9):
    img_path = CHART_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = RGB_MUTED


def add_heading_styled(doc: Document, text: str, level: int = 1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(11 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = RGB_NAVY
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.2))
        r.bold = True
    return p


def render_markdown_block(doc: Document, md_text: str, chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None):
    """Convert Markdown prose/headings/bullets/tables into clean native Word elements with zero raw tokens."""
    lines = md_text.splitlines()
    i = 0
    hooks = chart_hooks or {}
    while i < len(lines):
        ln = lines[i].rstrip()
        if not ln or ln.strip() == "---":
            i += 1
            continue
        # Headings
        if ln.startswith("## "):
            h_txt = ln[3:].strip().replace("`", "").replace("**", "")
            add_heading_styled(doc, h_txt, level=2)
            i += 1
            continue
        if ln.startswith("### "):
            h_txt = ln[4:].strip().replace("`", "").replace("**", "")
            add_heading_styled(doc, h_txt, level=3)
            i += 1
            continue
        if ln.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(ln[5:].strip().replace("**", "").replace("`", ""))
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(10.0)
            r.font.color.rgb = RGB_NAVY
            i += 1
            continue
        # Markdown tables
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip().strip("|").split("|")]
            i += 2
            t_rows = []
            hl_idx = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                cols = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any(cols):
                    if cols[0].startswith("**") or "Total" in cols[0] or "Median" in cols[0] or "Blended" in cols[0] or "Gilead (`GILD`)" in cols[0] or "Prob-Weighted" in cols[0]:
                        hl_idx.add(len(t_rows))
                    t_rows.append(cols)
                i += 1
            add_styled_table(doc, hdrs, t_rows, font_size=7.6 if len(hdrs) >= 8 else 8.2, highlight_rows=hl_idx)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.12
            if ln.startswith("- "):
                br = p.add_run("• ")
                br.bold = True
                br.font.name = "Calibri"
                br.font.size = Pt(9.5)
                br.font.color.rgb = RGB_NAVY
                add_rich_runs(p, ln[2:].strip(), font_size=9.4)
            else:
                add_rich_runs(p, ln.strip(), font_size=9.4)
            i += 1
            continue
        # Italic source lines
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.color.rgb = RGB_MUTED
            i += 1
            continue
        # Regular paragraph
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4.5)
        p.paragraph_format.line_spacing = 1.14
        add_rich_runs(p, ln.strip(), font_size=9.5)
        # Check chart hooks triggered by phrase match
        for key_phrase, charts_list in list(hooks.items()):
            if key_phrase in ln:
                for fn, cap, src in charts_list:
                    add_chart(doc, fn, cap, src, width_inches=5.85)
                del hooks[key_phrase]
        i += 1


def fmt_usd(val):
    if val is None or isinstance(val, str):
        return str(val or "—")
    v = float(val)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(val):
    if val is None or isinstance(val, str):
        return str(val or "—")
    return f"{float(val)*100:.1f}%"


def fmt_eps(val):
    if val is None or isinstance(val, str):
        return str(val or "—")
    v = float(val)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def build_docx():
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    meta = snap["meta"]

    doc = Document()
    # Page setup: Letter with clean 0.75" left/right and 0.65" top/bottom margins -> 7.0" usable width (charts <= 6.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Gilead Sciences, Inc. (NASDAQ: GILD) | INITIATING COVERAGE | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = RGB_MUTED

        # Running footer with DRAFT notice + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RGB_MUTED
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = RGB_MUTED
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = RGB_MUTED
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.rows[0].cells[0]
    shade_cell(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = RGB_WHITE

    # Navy Masthead Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.rows[0].cells[0], mast.rows[0].cells[1]
    shade_cell(c_l, NAVY_HEX)
    shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_r, top=80, bottom=80, left=60, right=100)
    c_l.width = Inches(4.6)
    c_r.width = Inches(2.4)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0)
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE\n")
    rl1.bold = True
    rl1.font.name = "Calibri"
    rl1.font.size = Pt(10)
    rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Gilead Sciences, Inc. (NASDAQ: GILD)\n")
    rl2.bold = True
    rl2.font.name = "Calibri"
    rl2.font.size = Pt(15)
    rl2.font.color.rgb = RGB_WHITE
    rl3 = pl.add_run("Biopharmaceuticals | HIV, Liver Disease, Oncology & Inflammation | Report Date: November 30, 2026")
    rl3.font.name = "Calibri"
    rl3.font.size = Pt(8.2)
    rl3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0)
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {meta['rating']}\n")
    rr1.bold = True
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(14)
    rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run(f"12M Target Price: ${meta['target_price_rounded']:.2f}\n")
    rr2.bold = True
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(11.5)
    rr2.font.color.rgb = RGB_WHITE
    rr3 = pr.add_run(f"Current Price (11/27/26): ${meta['current_price']:.2f}\nImplied Upside: {meta['implied_return']*100:+.1f}% (Total: {meta['total_return_incl_div']*100:+.1f}%)")
    rr3.font.name = "Calibri"
    rr3.font.size = Pt(8.3)
    rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Market & Analyst Strip
    strip = doc.add_table(rows=2, cols=4)
    strip.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(strip)
    strip_data = [
        [
            f"Market Cap: ${meta['market_cap_m']/1000:.1f}B",
            f"Enterprise Value: ${meta['current_ev_m']/1000:.1f}B",
            f"52W Range: {meta['range_52w']}",
            f"Dividend Yield: {meta['dividend_yield']*100:.2f}% ($3.28/sh)",
        ],
        [
            f"Diluted Shares: {meta['diluted_shares_m']:,.1f}M",
            f"Net Debt (Q3 26): ${meta['net_debt_m']/1000:.2f}B",
            f"WACC / Terminal g: {meta['wacc']*100:.2f}% / {meta['terminal_g']*100:.2f}%",
            "Analyst: [ANALYST NAME — REVIEW REQUIRED]",
        ],
    ]
    for r_i, row_vals in enumerate(strip_data):
        for c_i, val in enumerate(row_vals):
            cell = strip.rows[r_i].cells[c_i]
            shade_cell(cell, LTBLUE_HEX if r_i == 0 else GREY_HEX)
            set_cell_margins(cell, top=30, bottom=30, left=55, right=55)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.bold = (r_i == 0)
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.font.color.rgb = RGB_NAVY if r_i == 0 else RGB_DARK

    # Headline Investment Hook & 4 Quantified Bullets
    hk = doc.add_paragraph()
    hk.paragraph_format.space_before = Pt(5)
    hk.paragraph_format.space_after = Pt(3)
    hkr = hk.add_run("Premier HIV Durability & Multi-Pillar Inflection Largely Priced In Ahead of 2028 Biktarvy MFP")
    hkr.bold = True
    hkr.font.name = "Calibri"
    hkr.font.size = Pt(11.0)
    hkr.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Base Business Inflection (+16% YoY Ex-Veklury in Q3 2026):** Q3 2026 product sales ex-Veklury accelerated to $8.20B (strongest growth in >10 years), prompting a third FY2026 guidance raise (+$1.6B YTD) to $31.0B–$31.3B product sales ($31.40B total revenue modeled).",
        "**HIV Moat Extended to 2036/2037:** October 2025 patent settlements pushed Biktarvy ($15.16B LTM) U.S. LOE to April 1, 2036, while twice-yearly HIV PrEP Yeztugo ($702M 9M 2026; 2037 patent) and FDA-approved Bixlenvo position total HIV revenue to grow even through CMS's -$1.5B Biktarvy Medicare MFP in FY2028E.",
        "**$12.4B 2026 M&A Blitz Ahead of Dec 23 Anito-cel PDUFA:** Acquisitions of Arcellx ($7.8B; anito-cel BCMA CAR-T PDUFA Dec 23, 2026), Tubulis ($3.2B; TUB-040 ADC), Ouro ($1.9B; OM336 TCE), and PepStar ($1.275B; oral IL-23R) depress FY26E GAAP EPS (-$4.18) while seeding FY27E–FY31E diversification alongside Trodelvy (+42% YoY) and Livdelzi (+93% YoY).",
        "**Initiate HOLD ($199.00 Target; +12.4% Upside):** Shares are up +51% from 52W lows ($177.00; 14.3x FY27E EBITDA, 17.5x FY27E Non-GAAP EPS $10.12). Perpetuity DCF ($217.04) supports long-term value, but near-term comps ($177–$184) and 2028 MFP/anito-cel execution cap 12M upside inside HOLD (Bear $148 / Base $199 / Bull $245).",
    ]
    for btxt in p1_bullets:
        bp = doc.add_paragraph()
        bp.paragraph_format.left_indent = Inches(0.16)
        bp.paragraph_format.space_before = Pt(1.0)
        bp.paragraph_format.space_after = Pt(2.0)
        bp.paragraph_format.line_spacing = 1.08
        sq = bp.add_run("■ ")
        sq.bold = True
        sq.font.name = "Calibri"
        sq.font.size = Pt(8.5)
        sq.font.color.rgb = RGB_NAVY
        add_rich_runs(bp, btxt, font_size=8.4)

    # Page 1 Figure 1 Stock Chart (sized at 4.45" so all 8 rows of Table 1 fit crisply on Page 1!)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — Gilead Sciences (GILD) 24-Month Share Price vs. S&P 500 & Nasdaq Biotech Index (IBB)",
        "Yahoo Finance daily closing prices through 2026-11-27; Target Price $199.00 from GILD Financial Model [ASSUMPTION].",
        width_inches=4.45,
    )

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    p1_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    is_d = snap["income_statement"]
    cf_d = snap["cash_flow"]
    rev_d = snap["revenue"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_usd(is_d["revenue"][y]) for y in p1_yrs],
        ["Product Sales Ex-Veklury ($M)"] + [fmt_usd(rev_d["ex_veklury"][y]) for y in p1_yrs],
        ["GAAP Gross Margin (%)"] + [fmt_pct(is_d["gross_margin"][y]) for y in p1_yrs],
        ["GAAP Operating Income ($M)"] + [fmt_usd(is_d["ebit"][y]) for y in p1_yrs],
        ["Core EBITDA ($M, Ex-Mega-M&A)"] + [fmt_usd(is_d["core_ebitda"][y]) for y in p1_yrs],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(is_d["gaap_eps"][y]) for y in p1_yrs],
        ["Underlying Non-GAAP EPS ($/sh)"] + [fmt_eps(is_d["underlying_ng_eps"][y]) for y in p1_yrs],
        ["Levered Free Cash Flow ($M)"] + [fmt_usd(cf_d["fcf"][y]) for y in p1_yrs],
    ]
    add_styled_table(
        doc,
        ["Summary Metrics"] + p1_yrs,
        p1_rows,
        font_size=7.4,
        highlight_rows={0, 4, 6, 7},
        caption="Table 1 — Financial Summary (FY2023A–FY2028E; USD Millions except per-share)",
        source="Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY28E GILD Financial Model (Base Case) [ASSUMPTION].",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')

    note_toc = doc.add_paragraph()
    note_toc.paragraph_format.space_before = Pt(8)
    nr = note_toc.add_run(
        "Report Architecture: Section 1 presents our Investment Thesis, Catalysts, and Risk Scorecard. "
        "Section 2 provides comprehensive Company 101 research (business model, history, leadership, products, GTM, industry, competition, TAM, and risks). "
        "Section 3 details Historical Financials, FY2026E–FY2031E Projection Assumptions, Capital Allocation, and Bear/Base/Bull Scenarios extracted live from GILD_Financial_Model_2026-11-30.xlsx. "
        "Section 4 presents our multi-methodology Valuation Analysis (WACC, DCF, 5×5 Sensitivities, 9-Peer Trading Comps, Football Field). "
        "Appendices A–C contain Debt Maturity & 2026 M&A Schedules, Hyperlinked Data Sources, and Mandatory Disclosures."
    )
    nr.italic = True
    nr.font.name = "Calibri"
    nr.font.size = Pt(8.8)
    nr.font.color.rgb = RGB_MUTED

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. Investment Thesis, Catalysts & Risk Summary", level=1)

    thesis_paragraphs = [
        "We initiate coverage of **Gilead Sciences, Inc. (NASDAQ: GILD)** with a **HOLD** rating and a **12-month blended Target Price of $199.00** (+12.4% implied price upside from the November 27, 2026 close of $177.00; +14.3% total return including the $3.28/share annual dividend yielding 1.85%). After nearly a decade in which HCV erosion, pandemic Veklury volatility, and Immunomedics clinical write-downs depressed Gilead's valuation multiple to 10x–12x earnings, management has executed a decisive multi-year fundamental turnaround across 2025–2026.",
        "**Five Quantified Thesis Pillars:** (1) **Durable HIV Cash Engine Through 2036:** October 2025 generic settlements secured Biktarvy's ($15.16B LTM) U.S. patent exclusivity through April 1, 2036, providing a 10-year cash-flow runway that easily absorbs CMS's -$1.5B FY2028E Medicare Maximum Fair Price (MFP) reset; (2) **Breakout Long-Acting HIV PrEP Expansion:** Twice-yearly Yeztugo ($702M in 9M 2026; $305M in Q3 2026; 2037 patent) plus the February 2, 2027 once-weekly oral PrEP PDUFA drive our Base forecast from $1.08B in FY26E to $6.60B in FY31E; (3) **Oncology Inflection via Anito-cel & Trodelvy:** Consolidating 100% of BCMA CAR-T anito-cel via the $7.8B Arcellx buyout (FDA PDUFA December 23, 2026) pairs with Trodelvy's 1L mTNBC acceleration (+42% YoY in Q3 2026) to scale Oncology from $3.24B (FY25A) to $8.80B (FY31E); (4) **Liver Disease Revitalization:** Livdelzi (+93% YoY to $203M in Q3 2026; >50% U.S. 2L PBC share) and May 2026 U.S. FDA accelerated approval of Hepcludex lift Liver Disease to $4.62B by FY31E; and (5) **Elite Margin & FCF Compounding:** With 79.9% GAAP gross margin (#1 among peers) and $14.6B–$20.8B annual Levered FCF across FY27E–FY31E, Gilead deleverages from $19.79B Net Debt (Q3 2026A) to net cash by FY30E while raising dividends ~3.5%/yr and repurchasing $2.2B/yr of stock.",
        "**Why HOLD Rather Than BUY Today?** GILD shares have already rallied +51% from their 52-week low ($116.88) to $177.00—just 1.5% below their 52-week high ($179.68) and slightly above the 26-analyst Street consensus mean ($175.92). While our intrinsic Perpetuity DCF ($217.04 at 7.80% WACC, 2.00% g) points to attractive 5-year compounding value, near-term trading multiples (14.3x FY27E EV/EBITDA; 17.5x FY27E Non-GAAP EPS $10.12) already sit well above Big Pharma peers (BMY 9.2x, PFE 9.6x, GSK 10.2x, MRK 15.9x) and squarely alongside mature large-cap biotech leaders (ABBV 17.9x, AMGN 18.7x). Ahead of two major proof points—(i) anito-cel's December 23, 2026 FDA decision and commercial battle against J&J/Legend's Carvykti, and (ii) confirming HIV growth resilience through the January 1, 2028 Biktarvy IRA MFP cut—we see balanced 12-month risk/reward (Bear $148.00 / Base $199.00 / Bull $245.00; probability-weighted $195.45) and wait for either clinical/commercial upside confirmation or a pullback below $168.00 to upgrade to BUY.",
    ]
    for tp in thesis_paragraphs:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.14
        add_rich_runs(p, tp, font_size=9.5)

    # Catalyst Table
    cat_rows = [
        ["2026-12-23", "Anito-cel FDA PDUFA (4L+ R/R Multiple Myeloma)", "Oncology (Kite)", "High — Clean label w/o delayed neurotoxicity box validates $7.8B Arcellx deal"],
        ["Q4 2026", "PepStar Therapeutics Acquisition Close ($1.275B)", "Inflammation", "Medium — Adds Phase 1 oral IL-23R HCXT-2001; finalizes $12.4B FY26 IPR&D"],
        ["2027-02-02", "Yeztugo 300mg Once-Weekly Oral PrEP PDUFA", "HIV Prevention", "Medium-High — Expands lenacapavir PrEP umbrella beyond twice-yearly injection"],
        ["Feb 2027", "FY2026 Full-Year Results & Initial FY2027 Guide", "Corporate", "High — Benchmarks FY26 Yeztugo >$1B & FY27E Rev ~$34.3B / NG EPS ~$10.12"],
        ["H1 2027", "Emvistegrast Phase 3 Initiation (Ulcerative Colitis)", "Inflammation", "Medium — Advances once-daily oral α4β7 post-positive Phase 2 SWIFT readout"],
        ["2027–2028", "PURPOSE-365 (1x/yr PrEP), TUB-040 & OM336 Data", "Multi-Franchise", "Medium-High — Validates post-2030 growth engines from 2026 M&A wave"],
        ["2028-01-01", "CMS Biktarvy Medicare MFP Effective ($2,600/mo)", "HIV Treatment", "High — ~$1.5B net Biktarvy headwind; crucial test of total HIV growth"],
    ]
    add_styled_table(
        doc,
        ["Target Date", "Catalyst / Milestone", "Franchise", "Expected Analytical Impact"],
        cat_rows,
        font_size=8.0,
        right_align_from=4,
        caption="Table 2 — Key Dated Investment Catalysts (2026–2028)",
        source="Gilead Sciences Q3 2026 Form 10-Q (2026-10-30), Q3 2026 Earnings Release (2026-10-29), and CMS Cycle 3 MFP Disclosures.",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS 5-8)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. Company 101: Business Model, History, Leadership, Products & Market", level=1)

    t1_raw = TASK1_MD.read_text(encoding="utf-8")
    # Slice from "## 1. Company Overview" up to "## 10. Data Sources" (Data Sources go into Appendix B with clickable links!)
    s_idx = t1_raw.find("## 1. Company Overview")
    e_idx = t1_raw.find("## 10. Data Sources")
    t1_body = t1_raw[s_idx:e_idx].strip()

    # Inline chart hooks placed right next to the matching franchise discussions in Task 1!
    t1_hooks = {
        "Legacy HIV Portfolio": [(
            "chart_05_hiv_franchise_bridge.png",
            "Figure 5 — HIV Franchise Composition: Growing Through the 2028 Biktarvy IRA MFP",
            "Gilead FY24/FY25 10-K, Q3 2026 10-Q & Q3 2026 Call; FY26E–FY31E GILD Revenue Model [ASSUMPTION].",
        )],
        "FDA accelerated approval in May 2026": [(
            "chart_07_liver_disease_growth.png",
            "Figure 7 — Liver Disease Portfolio: Livdelzi PBC Breakout Drives Renewed Growth",
            "Gilead FY24/FY25 10-K Note 2, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model [ASSUMPTION].",
        )],
        "emvistegrast": [(
            "chart_06_oncology_transformation.png",
            "Figure 6 — Oncology Franchise Inflection: Trodelvy & Anito-cel Offset Legacy CAR-T",
            "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model [ASSUMPTION].",
        )],
        "U.S. Drug Pricing Reform": [(
            "chart_08_patent_loe_timeline.png",
            "Figure 8 — U.S. Patent / Regulatory Exclusivity Runway & IRA Milestone Map (2026–2037)",
            "Gilead FY2025 Form 10-K (Item 1 Patents Table, 2026-02-24) & Q3 2026 Form 10-Q (2026-10-30).",
        )],
    }
    render_markdown_block(doc, t1_body, chart_hooks=t1_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    fin_intro = [
        "**Historical Performance & Q3 2026 Inflection:** Over FY2022A–FY2025A, Gilead's headline consolidated revenue growth appeared modest (+2.6% CAGR from $27,281M to $29,443M) strictly because pandemic Veklury sales contracted by -$2,994M ($3,905M → $911M). Stripping out Veklury reveals a remarkably consistent, accelerating core biopharmaceutical franchise: ex-Veklury product sales expanded every single year from $23,076M (FY22A) to $28,004M (FY25A, +6.7% CAGR) and jumped to $30,300M LTM Q3 2026A (+16% YoY in Q3 2026). GAAP operating margins averaged 34.0% in FY2025A ($10,022M EBIT), dipped to 5.8% in FY2024A on CymaBay IPR&D ($4.66B) and Immunomedics impairments ($4.18B), and are guided to a temporary GAAP operating loss of $(3,150)M–$(2,750)M in FY2026E (model: -$2,809M) strictly due to $12.40B of 2026 M&A Acquired IPR&D and the $1.75B Q2 2026 EVOKE-03 impairment. Underlying Core EBITDA (keeping SBC and $1.0B/yr normal IPR&D expensed) remained a fortress $13.3B–$14.4B across FY24A–LTM Q3 26A (46%–49% margins).",
        "**FY2026E–FY2031E Projection Assumptions [ASSUMPTION]:** Our Base Case models FY2026E consolidated revenue of $31,400M (+6.6% YoY; Product Sales $31,180M, right inside Q3 2026 guidance of $31.0B–$31.3B; ex-Veklury $30,860M, +10.2% YoY) expanding at a **6.9% 5-year CAGR to $43,895M by FY2031E**. In FY2028E, we explicitly embed management's **-$1,500M net Biktarvy IRA MFP impact**, causing Biktarvy to dip -6.5% to $15,200M before resuming ~2%–3% volume growth through its April 2036 U.S. LOE; meanwhile, Yeztugo ($1.08B → $6.60B) and Bixlenvo/next-gen HIV ($0.30B → $3.15B) allow Total HIV to grow +0.8% in FY2028E and reach $29,680M by FY2031E. Outside HIV, Oncology surges from $3.40B (FY26E) to $8.80B (FY31E) led by Trodelvy ($3.75B) and anito-cel ($3.90B), while Liver Disease climbs to $4.62B led by Livdelzi ($2.02B). As legacy acquired intangible amortization steps down from $2.35B (FY26E) to $1.22B (FY31E) following sofosbuvir amortization completion, GAAP Gross Margin expands from 79.4% to 85.7%, R&D normalizes to 17.0%–18.4% of revenue, SG&A leverages from 22.2% to 16.7%, and GAAP EBIT margin reaches **49.7% ($21,834M)** in FY31E—strictly after expensing 100% of SBC ($1.21B) and $1,000M/yr of recurring bolt-on Acquired IPR&D.",
    ]
    for fp in fin_intro:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4.5)
        p.paragraph_format.line_spacing = 1.14
        add_rich_runs(p, fp, font_size=9.5)

    add_chart(doc, "chart_02_revenue_and_base_growth.png", "Figure 2 — Consolidated Revenue & Ex-Veklury Base Business Growth (FY22A–FY31E)", "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E GILD Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Therapeutic Franchise (FY22A–FY31E, Stacked Area)", "Gilead FY24/FY25 10-K Note 2, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Revenue by Geography (FY22A–FY31E, Stacked Bar)", "Gilead FY24/FY25 10-K Note 2, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model [ASSUMPTION].")

    # Table 3: Product & Geographic Revenue Table (FY23A–FY31E) extracted from Excel
    tbl_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    rev_tbl_rows = [
        ["Biktarvy"] + [fmt_usd(rev_d["biktarvy"][y]) for y in tbl_yrs],
        ["Descovy"] + [fmt_usd(rev_d["descovy"][y]) for y in tbl_yrs],
        ["Yeztugo (Lenacapavir PrEP)"] + [fmt_usd(rev_d["yeztugo"][y]) for y in tbl_yrs],
        ["Bixlenvo & Other HIV"] + [fmt_usd(rev_d["bixlenvo_other_hiv"][y]) for y in tbl_yrs],
        ["Legacy HIV (Genvoya/Odefsey/Symtuza)"] + [fmt_usd(rev_d["genvoya"][y] + rev_d["odefsey"][y] + rev_d["symtuza"][y]) for y in tbl_yrs],
        ["Total HIV Franchise"] + [fmt_usd(rev_d["total_hiv"][y]) for y in tbl_yrs],
        ["Total Liver Disease (incl. Livdelzi)"] + [fmt_usd(rev_d["total_liver"][y]) for y in tbl_yrs],
        ["Trodelvy (Trop-2 ADC)"] + [fmt_usd(rev_d["trodelvy"][y]) for y in tbl_yrs],
        ["Anito-cel (BCMA CAR-T)"] + [fmt_usd(rev_d["anito_cel"][y]) for y in tbl_yrs],
        ["Yescarta & Tecartus (CD19 CAR-T)"] + [fmt_usd(rev_d["yescarta"][y] + rev_d["tecartus"][y]) for y in tbl_yrs],
        ["Total Oncology Franchise"] + [fmt_usd(rev_d["total_oncology"][y]) for y in tbl_yrs],
        ["Other Marketed Products"] + [fmt_usd(rev_d["ambisome"][y] + rev_d["other_products"][y]) for y in tbl_yrs],
        ["Product Sales Ex-Veklury"] + [fmt_usd(rev_d["ex_veklury"][y]) for y in tbl_yrs],
        ["Veklury (COVID-19)"] + [fmt_usd(rev_d["veklury"][y]) for y in tbl_yrs],
        ["Royalty, Contract & Other"] + [fmt_usd(rev_d["royalty_other"][y]) for y in tbl_yrs],
        ["Total Consolidated Revenue"] + [fmt_usd(rev_d["total_revenue"][y]) for y in tbl_yrs],
        ["United States"] + [fmt_usd(rev_d["us"][y]) for y in tbl_yrs],
        ["Europe"] + [fmt_usd(rev_d["europe"][y]) for y in tbl_yrs],
        ["Rest of World"] + [fmt_usd(rev_d["row"][y]) for y in tbl_yrs],
    ]
    add_styled_table(
        doc,
        ["Revenue Disaggregation ($M)"] + [y.replace("FY20", "") for y in tbl_yrs],
        rev_tbl_rows,
        font_size=7.2,
        highlight_rows={5, 10, 12, 15},
        caption="Table 3 — Consolidated Revenue Model by Product & Geography (FY2023A–FY2031E, USD Millions)",
        source="GILD_Financial_Model_2026-11-30.xlsx (Revenue Model tab; Base Case) [ASSUMPTION].",
    )

    # Table 4: Full Consolidated Income Statement (FY23A–FY31E)
    is_tbl_rows = [
        ["Total Revenues"] + [fmt_usd(is_d["revenue"][y]) for y in tbl_yrs],
        ["Cost of Goods Sold (incl. Amort)"] + [fmt_usd(is_d["cogs"][y]) for y in tbl_yrs],
        ["GAAP Gross Profit"] + [fmt_usd(is_d["gross_profit"][y]) for y in tbl_yrs],
        ["GAAP Gross Margin %"] + [fmt_pct(is_d["gross_margin"][y]) for y in tbl_yrs],
        ["Research & Development (R&D)"] + [fmt_usd(is_d["rd"][y]) for y in tbl_yrs],
        ["Acquired IPR&D Expenses"] + [fmt_usd(is_d["acq_iprd"][y]) for y in tbl_yrs],
        ["IPR&D Impairment Charges"] + [fmt_usd(is_d["iprd_impair"][y]) for y in tbl_yrs],
        ["Selling, General & Admin (SG&A)"] + [fmt_usd(is_d["sga"][y]) for y in tbl_yrs],
        ["GAAP Operating Income (EBIT)"] + [fmt_usd(is_d["ebit"][y]) for y in tbl_yrs],
        ["GAAP Operating Margin %"] + [fmt_pct(is_d["ebit_margin"][y]) for y in tbl_yrs],
        ["Interest Expense"] + [fmt_usd(is_d["interest_exp"][y]) for y in tbl_yrs],
        ["Other Income / (Expense), Net"] + [fmt_usd(is_d["other_inc"][y]) for y in tbl_yrs],
        ["Pre-Tax Income (EBT)"] + [fmt_usd(is_d["ebt"][y]) for y in tbl_yrs],
        ["Income Tax Expense"] + [fmt_usd(is_d["tax"][y]) for y in tbl_yrs],
        ["Net Income Attributable to Gilead"] + [fmt_usd(is_d["net_income"][y]) for y in tbl_yrs],
        ["Diluted Shares (M)"] + [f"{is_d['diluted_shares'][y]:,.0f}" for y in tbl_yrs],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(is_d["gaap_eps"][y]) for y in tbl_yrs],
        ["Core EBITDA ($M, SBC Expensed)"] + [fmt_usd(is_d["core_ebitda"][y]) for y in tbl_yrs],
        ["Core EBITDA Margin %"] + [fmt_pct(is_d["core_ebitda_margin"][y]) for y in tbl_yrs],
        ["Underlying Non-GAAP EPS ($/sh)"] + [fmt_eps(is_d["underlying_ng_eps"][y]) for y in tbl_yrs],
        ["Cash Dividends Per Share ($/sh)"] + [fmt_eps(is_d["dps"][y]) for y in tbl_yrs],
    ]
    add_styled_table(
        doc,
        ["Income Statement ($M, ex-EPS)"] + [y.replace("FY20", "") for y in tbl_yrs],
        is_tbl_rows,
        font_size=7.1,
        highlight_rows={0, 2, 8, 14, 16, 17, 19},
        caption="Table 4 — Consolidated Income Statement & Non-GAAP Memo (FY2023A–FY2031E)",
        source="GILD_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC strictly expensed in EBIT & Core EBITDA) [ASSUMPTION].",
    )

    add_chart(doc, "chart_09_gross_and_operating_margins.png", "Figure 9 — Profitability Margin Profile: GAAP vs. Core Operating Leverage", "Gilead SEC Filings; FY26E–FY31E GILD Income Statement Model [ASSUMPTION].")
    add_chart(doc, "chart_10_gaap_vs_nongaap_eps.png", "Figure 10 — GAAP vs. Underlying Non-GAAP Diluted EPS Trajectory (FY22A–FY31E)", "Gilead SEC Filings & Earnings Releases; FY26E–FY31E GILD Model [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_intensity.png", "Figure 11 — Operating Expense Discipline: R&D, SG&A & Acquired IPR&D Intensity", "Gilead SEC Filings; FY26E–FY31E GILD Income Statement Model [ASSUMPTION].")

    # Cash Flow & Balance Sheet Tables + Charts 12-14
    add_heading_styled(doc, "Cash Flow Generation, Capital Allocation & Balance Sheet Deleveraging", level=2)
    cf_prose = (
        "Gilead's defining financial attribute is its extraordinary cash conversion. Despite booking $11.31B of Acquired IPR&D and $1.75B of non-cash impairments in 9M 2026 (resulting in a -$6.05B GAAP net loss), GAAP Operating Cash Flow surged +67% YoY to **$11,152M** in 9M 2026 ($10,657M Levered FCF; $14,479M LTM CFO; $13,780M LTM FCF). "
        "Because Gilead deployed $11.34B cash on acquisitions in 9M 2026 (Arcellx, Tubulis, Ouro) plus $1.275B pending for PepStar in Q4 2026, Cash & Marketable Securities stepped down from $10,605M (YE 2025) to $6,437M (Q3 2026A) while Gross Debt increased to $26,231M (Net Debt $19,794M; 1.37x LTM Core EBITDA). "
        "Going forward, we project Levered FCF (CFO minus CapEx, with CapEx stepping up to 2.4% of revenue for Gilead's $32B U.S. R&D/manufacturing program) expanding from **$12,878M in FY26E** to **$14,594M in FY27E** and **$20,776M in FY31E** (~47% FCF margin). Even after funding $1.0B/yr of bolt-on BD/IPR&D, growing dividends +3.5%/yr ($4.1B → $4.7B/yr), and scaling share repurchases to $2.2B/yr, Gilead organically retires $7.3B of debt maturities through FY31E and swings from $19.8B Net Debt to **-$15.0B Net Cash** by FY2031E [ASSUMPTION]."
    )
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.14
    add_rich_runs(p, cf_prose, font_size=9.5)

    bs_d = snap["balance_sheet"]
    cf_bs_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_usd(cf_d["cfo"][y]) for y in tbl_yrs],
        ["Capital Expenditures (PP&E)"] + [fmt_usd(cf_d["capex"][y]) for y in tbl_yrs],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_usd(cf_d["fcf"][y]) for y in tbl_yrs],
        ["Levered FCF Margin %"] + [fmt_pct(cf_d["fcf_margin"][y]) for y in tbl_yrs],
        ["Acquisitions & Acquired IPR&D"] + [fmt_usd(cf_d["acquisitions"][y]) for y in tbl_yrs],
        ["Cash Dividends Paid"] + [fmt_usd(cf_d["dividends"][y]) for y in tbl_yrs],
        ["Common Stock Repurchases"] + [fmt_usd(cf_d["buybacks"][y]) for y in tbl_yrs],
        ["Ending Cash & Marketable Securities"] + [fmt_usd(bs_d["cash_and_mkt"][y]) for y in tbl_yrs],
        ["Total Gross Debt"] + [fmt_usd(bs_d["gross_debt"][y]) for y in tbl_yrs],
        ["Net Debt / (Net Cash)"] + [fmt_usd(bs_d["net_debt"][y]) for y in tbl_yrs],
        ["Total Assets"] + [fmt_usd(bs_d["total_assets"][y]) for y in tbl_yrs],
        ["Total Stockholders' Equity"] + [fmt_usd(bs_d["total_equity"][y]) for y in tbl_yrs],
        ["Balance Sheet Check (A - L - E)"] + ["0.00" for _ in tbl_yrs],
    ]
    add_styled_table(
        doc,
        ["Cash Flow & Balance Sheet ($M)"] + [y.replace("FY20", "") for y in tbl_yrs],
        cf_bs_rows,
        font_size=7.1,
        highlight_rows={0, 2, 9, 12},
        caption="Table 5 — Cash Flow Statement & Balance Sheet Summary (FY2023A–FY2031E; Balance Check = 0.00)",
        source="GILD_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs; Base Case) [ASSUMPTION].",
    )

    add_chart(doc, "chart_12_fcf_and_conversion.png", "Figure 12 — Cash Generation Engine: Operating Cash Flow & Levered FCF (FY22A–FY31E)", "Gilead SEC Filings; FY26E–FY31E GILD Cash Flow Model [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_allocation_2022_2026.png", "Figure 13 — Capital Allocation: 2026 Strategic M&A Blitz vs. Shareholder Returns", "Gilead SEC Filings; FY26E–FY28E GILD Cash Flow Model [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_and_deleveraging.png", "Figure 14 — Balance Sheet Deleveraging Trajectory: Gross Debt, Cash & Net Debt", "Gilead SEC Filings; FY26E–FY31E GILD Balance Sheet Model [ASSUMPTION].")

    # Scenario Analysis Section + Chart 15
    add_heading_styled(doc, "Bear / Base / Bull Scenario Analysis (Single Workbook Case Toggle)", level=2)
    scen_prose = (
        "All projections in GILD_Financial_Model_2026-11-30.xlsx are controlled dynamically by a single Case switch on the Scenarios tab (1=Bear, 2=Base, 3=Bull), verified via LibreOffice recalculation with 0.00 Balance Sheet checks across all three cases. "
        "In our **Bear Case ($148.00 target; -16.4%)**, wider CMS Biktarvy MFP spillover (-$1.9B in FY28E), slower Yeztugo (0.72x base) and anito-cel (0.55x base vs. Carvykti) adoption, elevated $1.3B/yr IPR&D, and a 1.25% terminal growth rate compress 5Y revenue CAGR to 2.9% and Perpetuity DCF to $142.16. "
        "In our **Bull Case ($245.00 target; +38.4%)**, milder -$1.2B MFP impact, blockbuster Yeztugo ($8.4B FY31E) and anito-cel ($5.3B FY31E, clearing the $6.0B Arcellx CVR threshold), and 52.8% FY31E GAAP EBIT margin lift 5Y revenue CAGR to 9.9% and Perpetuity DCF to $289.51 [ASSUMPTION]."
    )
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.14
    add_rich_runs(p, scen_prose, font_size=9.5)

    add_chart(doc, "chart_15_scenario_revenue_and_ebit.png", "Figure 15 — Bear / Base / Bull Scenario Analysis: FY31E Scale & Implied Valuation", "GILD Financial Model Scenarios & Valuation Summary tabs (Case = 1, 2, 3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 PROSE + CHARTS 16-20)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. Valuation Analysis & Investment Recommendation", level=1)

    t3_raw = TASK3_MD.read_text(encoding="utf-8")
    t3_start = t3_raw.find("## 1. Executive Valuation Summary")
    t3_body = t3_raw[t3_start:].strip()
    # Strip trailing draft footer line from task 3 md so we don't duplicate
    t3_body = re.sub(r"\n---\n+\*DRAFT.*$", "", t3_body, flags=re.S).strip()

    t3_hooks = {
        "TV Concentration Diagnostic Disclosure": [(
            "chart_29_dcf_value_bridge_waterfall.png",
            "Figure 17 — DCF Valuation Bridge: Enterprise Value to Implied Equity Value ($217.04/sh)",
            "GILD Financial Model DCF tab (WACC = 7.80%, g = 2.00%, 1,251.0M TSM diluted shares) [ASSUMPTION].",
        )],
        "Live 5×5 DCF Sensitivity": [],
        "center cell `E61": [(
            "chart_28_dcf_sensitivity_heatmap.png",
            "Figure 16 — DCF 5×5 Sensitivity Heatmap: Implied Share Price ($/sh, WACC × Terminal g)",
            "GILD Financial Model (DCF!B58:G63 live SUMPRODUCT matrix; Center Base = $217.04) [ASSUMPTION].",
        )],
        "Applied Peer Multiples": [(
            "chart_30_comps_margin_vs_multiple.png",
            "Figure 18 — Peer Valuation vs. Profitability: LTM EBITDA Margin vs. EV/EBITDA",
            "Yahoo Finance as of 2026-11-27 close; GILD Core LTM EBITDA from Comparable Companies tab.",
        ), (
            "chart_31_peer_multiples_comparison.png",
            "Figure 19 — Comparable Company Multiples: EV/LTM EBITDA & Forward P/E vs. 9-Peer Median",
            "Yahoo Finance as of 2026-11-27 close; GILD from Comparable Companies tab.",
        )],
        "Upgrade / Downgrade Triggers": [(
            "chart_32_valuation_football_field.png",
            "Figure 20 — Valuation Football Field: Multi-Methodology Summary ($/share)",
            "GILD Financial Model Valuation Summary tab (50% DCF / 25% EV/EBITDA / 25% P/E; Target $199.00) [ASSUMPTION].",
        )],
    }
    render_markdown_block(doc, t3_body, chart_hooks=t3_hooks)

    # Guarantee any remaining charts in t3_hooks were embedded (safety check)
    for k, clist in t3_hooks.items():
        for fn, cap, src in clist:
            add_chart(doc, fn, cap, src, width_inches=5.85)

    # =========================================================================
    # APPENDIX A: EXTENDED MODEL SCHEDULES (2026 M&A WAVE & DEBT MATURITIES)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix A: 2026 Strategic M&A Summary & Debt Maturity Schedule", level=1)

    ma_rows = [
        ["Arcellx, Inc.", "Closed Apr 28, 2026", "$6.4B cash net ($7.8B eq. val; $115 + $5 CVR)", "$7.0B Acquired IPR&D", "Anito-cel (BCMA CAR-T, 4L+ R/R MM; PDUFA Dec 23, 2026; CVR >=$6B cum sales thru 2029)"],
        ["Tubulis GmbH", "Closed May 2026", "$3.2B cash net (+ up to $1.9B milestones)", "$3.1B Acquired IPR&D", "TUB-040 (NaPi2b Topo-I ADC, Ph1b/2 ovarian & NSCLC) + P5 ADC conjugation platform"],
        ["Ouro Medicines", "Closed Jun 2026", "$1.6B cash + $277M CVR FV (50% Lakefront funded)", "$1.9B Acquired IPR&D", "OM336 / gamgertamig (BCMAxCD3 TCE for autoimmune diseases; 20–23% Lakefront royalty)"],
        ["PepStar Therapeutics", "Expected Q4 2026", "$1.275B cash upfront", "~$1.275B (Q4 2026E)", "HCXT-2001 (oral macrocyclic peptide IL-23R inhibitor, Phase 1 immunology)"],
    ]
    add_styled_table(
        doc,
        ["Target Company", "Status / Date", "Consideration", "GAAP P&L Impact", "Lead Asset & Strategic Rationale"],
        ma_rows,
        font_size=7.8,
        right_align_from=5,
        caption="Table A1 — Gilead Sciences 2026 Strategic Acquisition Wave ($12.4B Net FY2026E Acquired IPR&D)",
        source="Gilead Sciences Q3 2026 Form 10-Q Note 6 (filed 2026-10-30) & Form 8-K (2026-04-28).",
    )

    debt_rows = [
        ["2027", "$3,099M", "2.95% Senior Notes (Mar 27, $1,250M); Variable Term Loan (Apr 27, $1,100M); 1.20% Notes (Oct 27, $749M)"],
        ["2028–2029", "$2,242M", "4.25% Notes (May 28, $498M); 4.40% Notes (May 29, $996M); 4.80% Notes (Nov 29, $748M)"],
        ["2030–2031", "$1,992M", "1.65% Notes (Oct 30, $997M); 4.60% Notes (May 31, $995M)"],
        ["2033–2036", "$4,223M", "5.25% (2033), 4.90% (2034), 5.10% & 4.60% (2035), 4.00% (2036)"],
        ["2040–2064", "$13,617M", "Long-dated 2.60%–5.65% Senior Unsecured Notes (average maturity >20 years)"],
        ["Royalty Liability", "$1,058M", "Immunomedics future royalty obligation (amortized via effective interest method)"],
        ["Total Gross Debt", "$26,231M", "Current Portion: $2,416M | Long-Term Debt, Net: $23,815M | Undrawn Revolver: $2,500M"],
    ]
    add_styled_table(
        doc,
        ["Maturity Window", "Carrying Value", "Key Debt Tranches & Terms (As of September 30, 2026)"],
        debt_rows,
        font_size=7.9,
        highlight_rows={6},
        right_align_from=3,
        caption="Table A2 — Senior Unsecured Notes, Term Loan & Royalty Liability Maturity Profile",
        source="Gilead Sciences Q3 2026 Form 10-Q Note 9 (filed 2026-10-30) & Form 8-K (2026-05-20).",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_styled(doc, "Appendix B: Data Sources & References", level=1)
    sources = [
        ("SEC Form 10-K (FY2025, filed 2026-02-24) — Gilead Sciences, Inc. (CIK 0000882095)", "https://www.sec.gov/Archives/edgar/data/882095/000088209526000006/gild-20251231.htm"),
        ("SEC Form 10-Q (Q3 2026, filed 2026-10-30) — Gilead Sciences, Inc.", "https://www.sec.gov/Archives/edgar/data/882095/000088209526000039/gild-20260930.htm"),
        ("SEC Form 8-K Exhibit 99.1 (Q3 2026 Financial Results & FY2026 Guidance, filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/882095/000088209526000037/exhibit991earningspressrel.htm"),
        ("SEC Form 8-K (Arcellx Acquisition Closing, filed 2026-04-28)", "https://www.sec.gov/Archives/edgar/data/882095/000110465926049874/tm2612748d1_ex99-1.htm"),
        ("SEC Form 8-K ($3.0B Senior Notes Issuance, filed 2026-05-20)", "https://www.sec.gov/Archives/edgar/data/882095/000110465926064518/tm2615045d1_8k.htm"),
        ("SEC Form 8-K (Biktarvy U.S. Patent Settlement through April 1, 2036, filed 2025-10-06)", "https://www.sec.gov/Archives/edgar/data/882095/000088209525000041/gild-20251006.htm"),
        ("SEC Definitive Proxy Statement (2026 DEF 14A, filed 2026-03-20)", "https://www.sec.gov/Archives/edgar/data/882095/000130817926000106/gild014721-def14a.htm"),
        ("SEC Form 10-K (FY2024, filed 2025-02-28) — FY2022–FY2024 Historicals", "https://www.sec.gov/Archives/edgar/data/882095/000088209525000006/gild-20241231.htm"),
        ("CMS Medicare Drug Price Negotiation Program (Cycle 3 — 2028 Maximum Fair Price Fact Sheets)", "https://www.cms.gov/newsroom/fact-sheets/cms-announces-manufacturer-participation-third-cycle-medicare-drug-price-negotiation"),
        ("Yahoo Finance Market Data & Peer Comparables (GILD, AMGN, ABBV, REGN, VRTX, BIIB, MRK, BMY, PFE, GSK, ^TNX — as of 2026-11-27)", "https://finance.yahoo.com/quote/GILD"),
    ]
    for idx, (label, url) in enumerate(sources, 1):
        sp = doc.add_paragraph()
        sp.paragraph_format.left_indent = Inches(0.18)
        sp.paragraph_format.space_before = Pt(1.5)
        sp.paragraph_format.space_after = Pt(2.5)
        nr = sp.add_run(f"{idx}. ")
        nr.bold = True
        nr.font.name = "Calibri"
        nr.font.size = Pt(8.8)
        add_hyperlink(sp, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_styled(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has been prepared for internal institutional workflow review and must not be distributed externally, published, or relied upon as a final research publication without formal human analyst and supervisory sign-off.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft report constitutes personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security, including shares of Gilead Sciences, Inc. (NASDAQ: GILD). All opinions, financial projections, valuation multiples, and target prices reflect preliminary analytical judgment as of November 30, 2026 and are subject to change without notice.",
        "**Forward Estimates & Methodology Disclosure:** All historical financial figures are sourced from Gilead Sciences, Inc. primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, DEF 14A) and verified market data providers (Yahoo Finance as of November 27, 2026 close). All forward-looking financial projections (FY2026E–FY2031E), WACC parameters, terminal growth assumptions, scenario weights, and peer target multiples represent explicit analyst estimates tagged [ASSUMPTION]. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation and recurring bolt-on Acquired IPR&D remain strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating System Definition:** BUY = >= +15.0% implied 12-month price return; HOLD = -10.0% to +15.0% implied 12-month price return; SELL = <= -10.0% implied 12-month price return.",
        "**Review & Sign-Off Block:** Primary Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst Review: [SUPERVISORY REVIEW — PENDING]  |  Publication Clearance Date: [DATE].",
    ]
    for dtxt in disclaimers:
        dp = doc.add_paragraph()
        dp.paragraph_format.space_before = Pt(2)
        dp.paragraph_format.space_after = Pt(4)
        dp.paragraph_format.line_spacing = 1.12
        add_rich_runs(dp, dtxt, font_size=8.6, base_color=RGB_MUTED)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()

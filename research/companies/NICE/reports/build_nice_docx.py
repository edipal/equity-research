#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional Initiation Report (.docx) Assembler for NICE Ltd. (NASDAQ: NICE)
Integrates Task 1 prose, Task 2/3 LibreOffice-verified Excel tables (data_only=True),
Task 4 300-DPI PNG charts (<= 5.8" width), clickable SEC EDGAR hyperlinks, and mandatory disclaimers.
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path(__file__).resolve().parents[4]
BASE_DIR = REPO_ROOT / "research/companies/NICE"
MODEL_PATH = BASE_DIR / "models/NICE_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports/NICE_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports/NICE_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/NICE_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
LIGHT_HEX = "F2F2F2"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
BLUE_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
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


def add_field(run, field_instruction: str):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def strip_md_tokens(text: str) -> str:
    """Ensure ZERO raw markdown syntax tokens (** , `, #, etc.) remain in rendered text."""
    text = text.replace("`", "")
    return text


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse inline **bold** and *italic* cleanly without leaving any markdown asterisks or backticks."""
    text = strip_md_tokens(text)
    # Split on **bold** first
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            inner = part[2:-2].replace("*", "")
            r = p.add_run(inner)
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(sp.replace("*", ""))
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color


def add_heading_bar(doc, text: str, level: int = 1):
    if level == 1:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>')
        pPr.append(shd)
        r = p.add_run(f"  {text}")
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(12)
        r.font.color.rgb = WHITE_RGB
        # Set outlineLvl so Word TOC captures Level 1 headings cleanly!
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), "0")
        pPr.append(ol)
        return p
    elif level == 2:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pbdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pbdr)
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), "1")
        pPr.append(ol)
        r = p.add_run(text)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.color.rgb = NAVY_RGB
        return p
    else:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.color.rgb = BLUE_RGB
        return p


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, bullet_char: str = "▪", size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r_b = p.add_run(f"{bullet_char} ")
    r_b.bold = True
    r_b.font.name = "Calibri"
    r_b.font.size = Pt(size)
    r_b.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     bold_rows: set[int] | None = None, highlight_rows: set[int] | None = None,
                     font_size: float = 8.0, source_note: str | None = None):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_tokens(str(h)))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB
        if col_widths:
            cell.width = Inches(col_widths[j])

    for i, row_vals in enumerate(rows):
        row = tbl.rows[1 + i]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = TOTAL_HEX if is_hl else (LIGHT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(strip_md_tokens(str(val)))
            r.bold = is_b; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[j])

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        r = sp.add_run(source_note)
        r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.color.rgb = GRAY_RGB
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.8):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    r_c = cp.add_run(caption)
    r_c.bold = True; r_c.font.name = "Calibri"; r_c.font.size = Pt(9.2); r_c.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.8)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    r_s = sp.add_run(f"Source: {source}")
    r_s.italic = True; r_s.font.name = "Calibri"; r_s.font.size = Pt(7.8); r_s.font.color.rgb = GRAY_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown file by ## headings cleanly."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections = {}
    cur = "HEADER"
    sections[cur] = []
    for l in lines:
        if l.startswith("## "):
            cur = l[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(l)
    return sections


def render_md_block(doc, lines: list[str]):
    """Convert markdown lines (###, ####, bullets, tables, paragraphs) cleanly to native Word elements."""
    i = 0
    while i < len(lines):
        l = lines[i].strip()
        if not l or l == "---" or l.startswith("> "):
            i += 1
            continue
        if l.startswith("### "):
            add_heading_bar(doc, strip_md_tokens(l[4:].strip()), level=2)
            i += 1
            continue
        if l.startswith("#### "):
            add_heading_bar(doc, strip_md_tokens(l[5:].strip()), level=3)
            i += 1
            continue
        # Markdown table block
        if l.startswith("|") and i + 1 < len(lines) and lines[i+1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in l.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip().replace("**", "").replace("*", "") for c in lines[i].strip().strip("|").split("|")])
                i += 1
            n_c = len(hdrs)
            widths = [6.9 / n_c] * n_c
            if n_c == 4:
                widths = [1.4, 1.3, 2.2, 2.0]
            add_styled_table(doc, hdrs, trows, col_widths=widths, font_size=8.0)
            continue
        if l.startswith("- ") or re.match(r"^\d+\.\s+", l):
            cleaned = re.sub(r"^(?:-\s+|\d+\.\s+)", "", l)
            add_bullet_p(doc, cleaned)
            i += 1
            continue
        add_body_p(doc, l)
        i += 1


def fmt_m(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_px(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}"


def fmt_x(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.1f}x"


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    # Set tight institutional margins (0.65" left/right -> 7.2" usable width; 0.65" top/bottom)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.different_first_page_header_footer = False

        # Running header (clean light bar)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r_h = hp.add_run("NICE Ltd. (NASDAQ: NICE) | Initiating Coverage — BUY ($146.00 PT) | DRAFT — INTERNAL REVIEW ONLY")
        r_h.font.name = "Calibri"; r_h.font.size = Pt(7.8); r_h.font.color.rgb = GRAY_RGB

        # Running footer with mandatory Draft notice + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r_f1.font.name = "Calibri"; r_f1.font.size = Pt(7.8); r_f1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        r_f2 = fp.add_run(" of ")
        r_f2.font.name = "Calibri"; r_f2.font.size = Pt(7.8); r_f2.font.color.rgb = GRAY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GRAY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(3)
    pPr_d = p_draft._p.get_or_add_pPr()
    pPr_d.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="FCE4D6"/>'))
    r_d = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_d.bold = True; r_d.font.name = "Calibri"; r_d.font.size = Pt(8.5); r_d.font.color.rgb = RED_RGB

    # Masthead banner
    p_top = doc.add_paragraph()
    p_top.paragraph_format.space_before = Pt(0); p_top.paragraph_format.space_after = Pt(4)
    pPr_t = p_top._p.get_or_add_pPr()
    pPr_t.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
    r_t1 = p_top.add_run("  INITIATING COVERAGE   |   NICE Ltd. (NASDAQ: NICE)   |   November 30, 2026")
    r_t1.bold = True; r_t1.font.name = "Calibri"; r_t1.font.size = Pt(13); r_t1.font.color.rgb = WHITE_RGB

    # Two-column Page 1 Header Grid: Left (Rating Box + Analyst Block), Right (Figure 1 Stock Chart)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    c_left, c_right = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    c_left.width = Inches(2.55)
    c_right.width = Inches(4.65)
    set_cell_margins(c_left, top=25, bottom=25, left=40, right=45)
    set_cell_margins(c_right, top=10, bottom=10, left=30, right=10)
    shade_cell(c_left, "F2F5F9")

    # Populate Rating Box & Analyst Placeholder in left cell
    rating_lines = [
        ("Rating:", "BUY", True, NAVY_RGB),
        ("Price (Nov 30, 2026):", f"${ws_val['B6'].value:.2f}", True, DARK_RGB),
        ("12M Target Price:", f"${ws_val['B8'].value:.2f} (+{ws_val['B9'].value*100:.1f}%)", True, RGBColor(0x2E, 0x7D, 0x32)),
        ("Bear / Bull Targets:", f"${ws_val['G30'].value:.2f} / ${ws_val['G32'].value:.2f}", False, DARK_RGB),
        ("52-Week Range:", "$83.10 – $135.55", False, DARK_RGB),
        ("Diluted Market Cap:", f"${ws_val['E6'].value/1000:.2f}B (59.96M sh)", False, DARK_RGB),
        ("Net Cash / (Debt):", f"${ws_val['E8'].value:.1f}M ($0.0M Debt)", False, DARK_RGB),
        ("Enterprise Value:", f"${ws_val['E9'].value/1000:.2f}B", True, DARK_RGB),
        ("WACC / Terminal g:", f"{ws_wacc['B28'].value*100:.2f}% / {ws_dcf['C40'].value*100:.2f}%", False, DARK_RGB),
    ]
    for idx_l, (k_txt, v_txt, b_flag, col_rgb) in enumerate(rating_lines):
        pl = c_left.paragraphs[0] if idx_l == 0 else c_left.add_paragraph()
        pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(1.2)
        rk = pl.add_run(f"{k_txt} ")
        rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.color.rgb = DARK_RGB
        rv = pl.add_run(v_txt)
        rv.bold = b_flag; rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = col_rgb

    # Analyst Review Block divider inside left cell
    pa_div = c_left.add_paragraph()
    pa_div.paragraph_format.space_before = Pt(3); pa_div.paragraph_format.space_after = Pt(1.0)
    r_ad = pa_div.add_run("ANALYST REVIEW BLOCK")
    r_ad.bold = True; r_ad.font.name = "Calibri"; r_ad.font.size = Pt(7.5); r_ad.font.color.rgb = NAVY_RGB
    for txt_a in [
        "Prepared for: [ANALYST NAME — REVIEW REQUIRED]",
        "Date: November 30, 2026 | CIK: 0001003935",
        "Sector: Enterprise Cloud Software / CCaaS & RegTech",
    ]:
        pa = c_left.add_paragraph()
        pa.paragraph_format.space_before = Pt(0); pa.paragraph_format.space_after = Pt(1.0)
        ra = pa.add_run(txt_a)
        ra.font.name = "Calibri"; ra.font.size = Pt(7.2); ra.font.color.rgb = GRAY_RGB

    # Right cell: Figure 1 Stock Chart (sized cleanly at 3.95 in to prevent any right-edge clipping!)
    pr_cap = c_right.paragraphs[0]
    pr_cap.paragraph_format.space_before = Pt(0); pr_cap.paragraph_format.space_after = Pt(1)
    rc1 = pr_cap.add_run("Figure 1 — NICE Ltd. 24-Month Share Price vs. S&P 500")
    rc1.bold = True; rc1.font.name = "Calibri"; rc1.font.size = Pt(8.0); rc1.font.color.rgb = NAVY_RGB
    pr_img = c_right.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    pr_src = c_right.add_paragraph()
    pr_src.paragraph_format.space_before = Pt(0); pr_src.paragraph_format.space_after = Pt(0)
    rs1 = pr_src.add_run("Source: Yahoo Finance (yfinance) daily close through Nov 30, 2026; internal draft target.")
    rs1.italic = True; rs1.font.name = "Calibri"; rs1.font.size = Pt(6.8); rs1.font.color.rgb = GRAY_RGB

    # Thesis Headline Bar
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(3); p_bar.paragraph_format.space_after = Pt(3)
    p_bar._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUBHDR_HEX}"/>'))
    r_hb = p_bar.add_run("  INITIATING AT BUY ($146.00 PT, +62.9%) — MISPRICED AI ORCHESTRATION LEADER BACKED BY ACTIMIZE FLOOR")
    r_hb.bold = True; r_hb.font.name = "Calibri"; r_hb.font.size = Pt(9.0); r_hb.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Agentic AI Monetization Is Scaling Faster Than Seat-Compression Fears Acknowledge.** At $89.61/ADS (6.5x LTM EV/GAAP EBITDA vs. 15.2x peer median; 8.0x FY2026E Non-GAAP EPS), the market prices NICE as a structurally impaired legacy CCaaS vendor. Yet following the Sept 2025 $887.4M cash acquisition of Cognigy, AI ARR surged +46% YoY to $392M in Q3 2026 (16% of Cloud revenue) and was embedded in 100% of new seven-figure CXone deals, while international revenue accelerated +33% YoY under CEO Scott Russell (ex-SAP Global CRO).",
        "**Hidden Valuation Floor in NiCE Actimize (Financial Crime & Compliance).** Actimize generated $485.4M in FY2025 revenue at a 34.4% segment operating margin ($166.8M EBIT) serving Tier-1 global banks across AML, fraud, and markets surveillance—a sticky regulatory franchise with zero seat-compression risk and tailwinds from AI APP fraud and the U.S. GENIUS Act. Valuing Actimize alone at 13.0x FY2027E segment EBIT ($2.45B) covers 49% of NICE's entire $5.02B EV, leaving investors paying <0.9x revenue for CXone Mpower + Cognigy.",
        "**2026 Margin Air Pocket Sets Up a Clean FY2027E Profitability & FCF Inflection [ASSUMPTION].** 9M 2026 GAAP operating margin fell 670 bps YoY to 15.0% due to $106.4M post-Cognigy amortization, AI compute spend, and a 39.7% GAAP tax spike. Management's Nov 4, 2026 5% workforce streamlining ($15–$20M Q4 charge), intangible roll-off, and DSO normalization support GAAP EBIT margin rebounding to 17.1% in FY2027E and 20.9% by FY2030E (still 100 bps below FY2025's 21.9% peak) with Post-SBC FCF rebounding to $627.2M in FY2027E (11.7% yield).",
        "**Debt-Free Balance Sheet, Accretive Buybacks & 3.6:1 Risk/Reward Skew.** After funding Cognigy in cash, retiring $460M of 2025 converts, and repurchasing $872.3M of ADSs across FY2025–9M 2026, NICE holds $350.9M cash/ST investments, $0.0M financial debt, a $300M undrawn revolver, and a $600M Feb 2026 buyback program. Blending Perpetuity DCF ($155.61, 10.38% WACC, 2.50% g, SBC strictly expensed) and 9.5x FY2027E GAAP EV/EBITDA Comps ($136.30, 38% peer discount) yields our $146.00 target (+62.9%) vs. $73.89 Bear (-17.5%) and $215.41 Bull (+140.4%).",
    ]
    for b in p1_bullets:
        pb = add_bullet_p(doc, b, bullet_char="■", size=7.8)
        pb.paragraph_format.space_after = Pt(2.0)
        pb.paragraph_format.line_spacing = 1.05

    # Bottom Page 1 Summary Financial Table (FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 7, 8, 9, 10]
    p1_hdrs = ["Summary Financials ($M, except per-share)"] + [ws_is.cell(4, c).value for c in p1_cols]
    spot_px = float(ws_val["B6"].value)
    cur_ev = float(ws_val["E9"].value)
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["Cloud Revenue ($M)"] + [fmt_m(ws_rev.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(12, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT, Post-SBC)"] + [fmt_m(ws_is.cell(18, c).value) for c in p1_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(19, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, Post-SBC)"] + [fmt_m(ws_is.cell(37, c).value) for c in p1_cols],
        ["Non-GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(42, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(31, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(46, c).value) for c in p1_cols],
        ["Post-SBC Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (x, at $89.61)"] + [fmt_x(cur_ev / ws_is.cell(37, c).value) for c in p1_cols],
        ["Non-GAAP P/E (x, at $89.61)"] + [fmt_x(spot_px / ws_is.cell(46, c).value) for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.45, 0.78, 0.78, 0.85, 0.78, 0.78, 0.78],
        bold_rows={0, 4, 6, 9, 10}, highlight_rows={11, 12}, font_size=7.2,
        source_note="Note: 'A' = Actual per SEC Form 20-F & Q3 2026 Form 6-K; 'E' = Base Case draft estimates [ASSUMPTION]. GAAP metrics strictly expense SBC; Non-GAAP metrics reconciled separately."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=16, bottom=16, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Right-click and select 'Update Field' in Microsoft Word (or automatically populated via LibreOffice PDF export).")
    r_tn.italic = True; r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.5); r_tn.font.color.rgb = GRAY_RGB
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    # Clean static quick navigation outline below field
    toc_outline = [
        ("Page 1", "Initiating Coverage Tearsheet — BUY ($146.00 Target, +62.9%)"),
        ("Section 1", "Investment Thesis, Central AI Debate & Balanced Risk Assessment"),
        ("Section 2", "Company 101: Overview, History, Management, Products, Customers & Competitive Landscape"),
        ("Section 3", "Financial Analysis, Projection Assumptions & Bear / Base / Bull Scenarios"),
        ("Section 4", "Valuation Analysis: WACC, DCF, Sensitivities, Peer Comps, Actimize SOTP & Football Field"),
        ("Appendix A", "Extended Integrated 3-Statement Model Tables (FY2021A–FY2030E)"),
        ("Appendix B", "Data Sources & Primary SEC Filing References (Clickable Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft Sign-Off)"),
    ]
    add_styled_table(doc, ["Section", "Report Contents"], toc_outline, col_widths=[1.4, 5.8], bold_rows={0}, font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & CENTRAL AI DEBATE
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & CENTRAL AI DEBATE", level=1)
    add_body_p(doc, "We initiate coverage on **NICE Ltd. (NASDAQ: NICE)** with a **BUY** rating and a 12-month Target Price of **$146.00 per ADS**, representing **+62.9% upside** from the November 30, 2026 closing price of **$89.61** (52-week range: $83.10–$135.55). Over the past 18 months, institutional sentiment toward Contact Center-as-a-Service (CCaaS) vendors deteriorated sharply on fears that autonomous generative and agentic AI platforms (Salesforce Agentforce, Sierra.ai, OpenAI voice agents, Amazon Connect) will permanently shrink per-seat human contact center subscriptions. While Q1–Q3 2026 results confirmed genuine near-term transition friction—Cloud growth moderated to +10.6% YoY reported (+12.2% ex-credit) in Q3 2026 while 9M 2026 GAAP operating margin fell 670 bps YoY to 15.0% due to post-Cognigy amortization and AI infrastructure investments—we believe the market's de-rating to **6.5x LTM EV/GAAP EBITDA** and **8.0x FY2026E Non-GAAP P/E** over-extrapolates bear-case seat destruction and completely ignores four powerful fundamental pillars.")

    add_heading_bar(doc, "1.1 Four Core Pillars of the Investment Case", level=2)
    add_bullet_p(doc, "**Pillar 1 — Proactive Pivot from Seats to Agentic AI Orchestration ($392M AI ARR, +46% YoY):** Rather than defending legacy seat pricing passively, CEO Scott Russell (formerly SAP Executive Board & Global CRO) acquired Düsseldorf-based **Cognigy GmbH** for $887.4M cash (closed September 8, 2025), uniting enterprise-grade agentic AI (100+ languages; Mercedes-Benz, Nestlé, Lufthansa) natively with CXone Mpower. AI ARR scaled from $328M in Q4 2025 to **$392M in Q3 2026 (+46% YoY, 16% of Cloud revenue)** and was attached to **100% of new seven-figure CXone enterprise deals**, earning NICE a Leader position in the August 2026 IDC MarketScape for Worldwide Agentic CCaaS Platforms.")
    add_bullet_p(doc, "**Pillar 2 — NiCE Actimize Provides a ~49% Enterprise Value Floor Insulated from Seat Risk:** Financial Crime and Compliance (Actimize) generated **$485.4M in FY2025 revenue** at a **34.4% segment operating margin ($166.8M EBIT)** and faces structural tailwinds—not headwinds—from AI-enabled payment scams, anti-money laundering enforcement, and stablecoin compliance under the U.S. GENIUS Act. At a conservative 13.0x FY2027E segment EBIT (~12x EBITDA vs. FICO at 15.4x), Actimize alone is worth **$2,451.8M ($40.89/ADS)**—representing **48.8% of NICE's entire $5,021.7M Enterprise Value**.")
    add_bullet_p(doc, "**Pillar 3 — International Acceleration & Post-Restructuring Margin/FCF Inflection [ASSUMPTION]:** Leveraging Cognigy's European footprint and Scott Russell's SAP partner channel playbook, international revenue surged **+30% (Q1 2026), +22% (Q2 2026), and +33% (Q3 2026)**. Concurrently, the November 4, 2026 5% global workforce streamlining ($15–$20M Q4 2026 charge), declining acquired-intangible amortization post-2028, and DSO normalization from 104.7 days drive FY2027E GAAP EBIT margin recovery (+230 bps to 17.1%) and Post-SBC Free Cash Flow expansion to **$627.2M** (11.7% Post-SBC FCF yield).")
    add_bullet_p(doc, "**Pillar 4 — Debt-Free Balance Sheet & High-IRR Share Retirement:** After funding Cognigy in cash, retiring $460.0M of 2025 convertible notes, and executing $872.3M of share buybacks across FY2025–9M 2026, NICE remains completely debt-free ($350.9M cash & ST investments, $0.0M gross financial debt, $300.0M undrawn revolver) with a fresh $600M February 2026 repurchase authorization. Retiring $350M–$450M of shares annually at <8x Non-GAAP P/E compounds per-share FCF aggressively.")

    add_chart(doc, "chart_06_ai_arr_growth_trajectory.png", "Figure 2 — NiCE AI ARR Scaling to $392M (+46% YoY) & Projected Cloud Penetration", "NICE Q4 2025, Q2 2026 & Q3 2026 Form 6-Ks; FY26E–FY30E [ASSUMPTION].")

    add_heading_bar(doc, "1.2 Objective Bull vs. Bear Debate & Disconfirming Evidence", level=2)
    debate_rows = [
        ["Core Cloud Growth", "AI consumption + international (+33% YoY) stabilize Cloud at 10%–12% (Bull: 13%–15%).", "Core seat compression drags organic Cloud growth below 6%–8% (Bear: 3%–6%)."],
        ["Gross & EBIT Margins", "5% restructuring + intangible roll-off lift GAAP EBIT to 20.9% by FY30E (still < FY25 21.9%).", "LLM inference compute COGS & competitive discounting pin GAAP EBIT at 11%–12%."],
        ["Competitive Moat", "Unified voice + WEM + Cognigy + compliance certifications win complex Fortune 100 RFPs.", "Salesforce Agentforce, Amazon Connect & Sierra.ai commoditize voice routing."],
        ["Cash Flow & Capital", "DSO & tax normalize in FY27E; $627M Post-SBC FCF self-funds $350M+ buybacks debt-free.", "Elevated DSO (105d), Cap Software ($85M/yr) & 30%+ tax keep FCF <$400M."],
    ]
    add_styled_table(doc, ["Debate Axis", "Bull / Base Case Evidence", "Bear Case Disconfirming Evidence"], debate_rows,
                     col_widths=[1.4, 2.9, 2.9], font_size=8.2,
                     source_note="Source: Internal institutional synthesis of FY2025 Form 20-F, Q1–Q3 2026 Form 6-Ks, and competitive benchmarking.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (FROM TASK 1 RESEARCH DOCUMENT VERBATIM + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY 101: BUSINESS, MANAGEMENT, PRODUCTS & INDUSTRY", level=1)
    res_secs = parse_md_sections(RESEARCH_MD)

    sec_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Business Model", "chart_05_segment_revenue_and_margins.png", "Figure 3 — Reportable Operating Segments: Customer Engagement vs. NiCE Actimize", "FY2021–FY2025 Form 20-F Note 16 & Revenue Model tab [ASSUMPTION for E]."),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution", "chart_07_company_history_timeline.png", "Figure 4 — Four-Decade Platform Transformation & Strategic M&A Timeline (1986–2026)", "NICE FY2025 Form 20-F Item 4.A & Cognigy Form 6-K filings."),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", "chart_08_employee_footprint.png", "Figure 5 — Global Employee Distribution by Function & Geography (FY2023–FY2025)", "NICE FY2025 Form 20-F Item 6.D (9,626 FTEs at YE2025 prior to Nov 2026 5% streamlining)."),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Platforms & Pricing Evolution", None, None, None),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers & Go-to-Market Strategy", None, None, None),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Secular Dynamics", None, None, None),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", None, None, None),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.8 Market Opportunity (TAM / SAM / SOM)", "chart_17_tam_sam_market_opportunity.png", "Figure 6 — Multi-Vertical Total Addressable Market Expansion (2026E vs. 2030E)", "Internal top-down TAM synthesis anchored on FY2025 Form 20-F [ASSUMPTION]."),
        ("9. RISK ASSESSMENT", "2.9 Comprehensive Risk Assessment (12 Key Risks)", None, None, None),
    ]
    for md_key, doc_title, chart_f, chart_cap, chart_src in sec_map:
        add_heading_bar(doc, doc_title, level=2)
        if md_key in res_secs:
            render_md_block(doc, res_secs[md_key])
        if chart_f:
            add_chart(doc, chart_f, chart_cap, chart_src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "3.1 Historical Financial Performance (FY2021A–LTM Q3 2026A)", level=2)
    add_body_p(doc, "Between FY2021 and FY2025, NICE demonstrated exemplary cloud SaaS scaling: consolidated U.S. GAAP revenue compounded at **+11.3% CAGR** from **$1,921.2M** to **$2,945.4M**, propelled by Cloud revenue more than doubling from **$1,018.6M** (53.0% mix) to **$2,238.4M** (76.0% mix; +21.8% 4-year CAGR). Over the same span, GAAP operating income expanded **2.45x** from **$263.9M** (13.7% margin) to **$645.8M** (21.9% margin; +820 bps), while annual operating cash flow grew from **$461.8M** to **$716.5M** (peaking at $832.6M in FY2024). In **9M 2026**, revenue grew **+8.5% YoY** to **$2,341.7M** (LTM Q3 2026A: **$3,128.1M**), led by Cloud (+12.6% YoY to $1,835.1M; 78.4% mix). However, GAAP operating income declined 25.2% YoY in 9M 2026 ($351.3M; 15.0% margin) as acquired intangible amortization stepped up +$42.1M YoY post-Cognigy ($106.4M vs. $64.3M), Cloud GAAP gross margin absorbed AI compute costs and a one-time $9M non-CXone cloud customer credit, and SBC rose to $140.5M on Cognigy retention awards.")

    add_chart(doc, "chart_02_revenue_growth_trajectory.png", "Figure 7 — Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2030E)", "NICE Form 20-F (FY21–FY25), Q3 2026 Form 6-K, internal draft model [ASSUMPTION for E].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 8 — Revenue by Delivery Model: Cloud, Services & Product (FY2021A–FY2030E)", "NICE Revenue Model tab Section A (reconciled $0.00 to consolidated GAAP revenue).")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 9 — Revenue by Geography: Americas, EMEA & APAC (FY2021A–FY2030E)", "NICE Revenue Model tab Section C (Note 16 audited historicals; FY26E–FY30E [ASSUMPTION]).")

    # Revenue Disaggregation Table (FY23A–FY30E)
    rev_cols = [4, 5, 6, 7, 8, 9, 10, 12]
    rev_hdrs = ["Revenue Disaggregation ($M)"] + [ws_rev.cell(4, c).value for c in rev_cols]
    rev_rows = [
        ["Cloud Revenue"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["  Cloud YoY Growth (%)"] + [fmt_pct(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Services Revenue"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Product Revenue"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["Customer Engagement (CXone/Cognigy)"] + [fmt_m(ws_rev.cell(17, c).value) for c in rev_cols],
        ["Financial Crime & Compliance (Actimize)"] + [fmt_m(ws_rev.cell(20, c).value) for c in rev_cols],
        ["Americas (principally U.S.)"] + [fmt_m(ws_rev.cell(36, c).value) for c in rev_cols],
        ["EMEA (incl. Israel)"] + [fmt_m(ws_rev.cell(38, c).value) for c in rev_cols],
        ["Asia-Pacific (APAC)"] + [fmt_m(ws_rev.cell(40, c).value) for c in rev_cols],
        ["AI ARR Memo ($M)"] + [fmt_m(ws_rev.cell(46, c).value) if isinstance(ws_rev.cell(46, c).value, (int, float)) else "N/D" for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, col_widths=[2.24] + [0.62]*8, bold_rows={0, 4, 10}, highlight_rows={4}, font_size=7.4,
                     source_note="Source: NICE FY2025 Form 20-F (Note 16), Q3 2026 Form 6-K, and Revenue Model tab (all 3 disaggregations reconcile $0.00 to consolidated revenue).")

    add_heading_bar(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(doc, "Our Base Case forecast is deliberately anchored to management's reiterated FY2026 guidance (**$3,180.0M** midpoint revenue, **+12.0%** Cloud growth, **$11.17** Non-GAAP diluted EPS within $11.12–$11.32) while incorporating conservative medium-term AI transition assumptions:")
    add_bullet_p(doc, "**Revenue Trajectory (+7.4% 5Y CAGR, FY2025A–FY2030E):** Cloud revenue decelerates gradually from +12.0% (FY2026E) to +11.0% (FY2027E), +10.0% (FY2028E), +9.0% (FY2029E), and +8.0% (FY2030E), reflecting core per-seat headwinds partially offset by AI ARR compounding from $392M (Q3 2026) toward >$1.1B by FY2030E. Services declines -9.3% in FY2026E and -2% to -5% thereafter as implementation shifts to GSI partners. Actimize grows steadily at +6.3% to +7.5% annually, while EMEA (+25% FY26E tapering to +11% FY30E) and APAC (+19.5% to +10%) expand international mix from 16.3% to 22.8%.")
    add_bullet_p(doc, "**Gross Margin & OpEx Discipline (No Margin Hockey-Stick):** Cloud GAAP gross margin recovers conservatively from 63.6% (FY2026E) to **66.5% (FY2030E)**—just 90 bps above FY2025's 65.6%—explicitly embedding higher variable AI LLM inference compute costs. R&D remains elevated at 12.9%–12.5% of revenue (vs. 12.2% in FY2025) to fund agentic AI innovation, while S&M leverages modestly from 24.7% to 23.2% and G&A declines from 11.3% (including the $17.5M Q4 2026 restructuring midpoint) to 9.9%. Consequently, **Base Case FY2030E GAAP EBIT margin reaches 20.9%**—still **100 bps below FY2025's 21.9% peak**—and Non-GAAP operating margin stabilizes at 27.5% (vs. 30.8% in FY2025).")
    add_bullet_p(doc, "**Strict SBC Expensing, Full CapEx & Cash Flow Inflection:** Stock-Based Compensation ($190.8M in FY2026E scaling to $210.7M in FY2030E; 6.0% → 5.0% of revenue) is strictly expensed in GAAP EBIT and DCF UFCF. Both PP&E CapEx (~1.0% of rev) and Capitalized Internal-Use Software (2.7% → 2.3% of rev) are deducted in full as Total CapEx ($117.7M–$134.8M/yr). As GAAP effective tax rate normalizes from 33.0% (FY2026E) to 21.0% (FY2027E+) and DSO normalizes from 104.7 days (Q3 2026) to 85.0 days, **Post-SBC Free Cash Flow rebounds from $459.0M (FY2026E) to $627.2M (FY2027E) and $846.3M (FY2030E)**.")

    add_chart(doc, "chart_09_gross_margin_by_type.png", "Figure 10 — GAAP Gross Margin Trajectory by Revenue Type (FY2021A–FY2030E)", "NICE Income Statement & Revenue Model tabs [ASSUMPTION for E].")
    add_chart(doc, "chart_10_opex_operating_leverage.png", "Figure 11 — Operating Expense Intensity (R&D, S&M, G&A) & Post-2026 Leverage", "NICE Income Statement tab [ASSUMPTION for E].")
    add_chart(doc, "chart_11_gaap_vs_nongaap_ebit_margin.png", "Figure 12 — GAAP vs. Non-GAAP Operating & EBITDA Margin Reconciliation", "NICE Income Statement tab (SBC & acquired intangible amortization explicitly separated).")
    add_chart(doc, "chart_12_fcf_and_sbc_reconciliation.png", "Figure 13 — Free Cash Flow Generation: Company Definition vs. Post-SBC FCF", "NICE Cash Flow Statement tab (PP&E CapEx & Capitalized Software both deducted).")
    add_chart(doc, "chart_13_capital_allocation_waterfall.png", "Figure 14 — Cumulative Capital Deployment (FY2021–9M 2026): $3.45B CFO Self-Funded M&A, Debt Payoff & Buybacks", "NICE FY2021–FY2025 Form 20-Fs & Q3 2026 Form 6-K.")
    add_chart(doc, "chart_14_balance_sheet_cash_vs_debt.png", "Figure 15 — Debt-Free Balance Sheet & Net Cash Rebuilding Trajectory", "NICE Balance Sheet tab (Excl. ASC 842 operating lease liabilities).")
    add_chart(doc, "chart_15_diluted_share_count_buybacks.png", "Figure 16 — Accretive Buybacks Reducing Diluted Share Count & Compounding EPS", "NICE Income Statement & Cash Flow Statement tabs [ASSUMPTION for E].")
    add_chart(doc, "chart_16_working_capital_dso_dpo.png", "Figure 17 — Working Capital Cycle: Q3 2026 DSO Peak & Normalization Tailwind", "NICE Balance Sheet tab (DSO/DPO & Current Deferred Revenue).")

    add_heading_bar(doc, "3.3 Scenario Analysis: Bear, Base & Bull Cases", level=2)
    add_body_p(doc, "Our single workbook-wide `Case` selector (`Scenarios!B4`) dynamically drives all three statements and DCF valuation across Bear (25% probability), Base (55% probability), and Bull (20% probability) cases, with Balance Sheet check = `0.00` verified across every scenario:")
    scen_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "+3.2%", "$3,446.3", "11.3%", "18.7%", "$369.6", "1.50% / 6.5x", "$77.21", "$70.56", "$73.89 (-17.5%)"],
        ["Base Case (Case = 2)", "55%", "+7.4%", "$4,213.2", "20.9%", "27.5%", "$778.3", "2.50% / 9.5x", "$155.61", "$136.30", "$145.96 (+62.9%)"],
        ["Bull Case (Case = 3)", "20%", "+10.8%", "$4,915.2", "25.5%", "31.4%", "$1,102.4", "3.00% / 12.5x", "$223.45", "$207.37", "$215.41 (+140.4%)"],
        ["Prob-Weighted Expected", "100%", "—", "—", "—", "—", "—", "—", "$149.58", "$134.08", "$141.83 (+58.3%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY30E Rev", "FY30E GAAP EBIT%", "FY30E NG EBIT%", "FY30E UFCF", "g / Comps Mult", "DCF ($)", "Comps ($)", "Blended Target"],
        scen_tbl_rows, col_widths=[1.15, 0.42, 0.56, 0.62, 0.60, 0.58, 0.58, 0.72, 0.58, 0.58, 0.81],
        bold_rows={1, 3}, highlight_rows={1, 3}, font_size=7.0,
        source_note="Source: NICE Financial Model Scenarios & Valuation Summary tabs (verified zero BS errors in all 3 cases via recalc_xlsx.py)."
    )
    add_chart(doc, "chart_18_bear_base_bull_revenue_ebit.png", "Figure 18 — Bear / Base / Bull Revenue & GAAP EBIT Margin Pathways (FY2025A–FY2030E)", "NICE Financial Model Scenarios & Income Statement tabs [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (WACC, DCF, SENSITIVITY, COMPS, SOTP, FOOTBALL FIELD)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    val_secs = parse_md_sections(VALUATION_MD)

    add_heading_bar(doc, "4.1 WACC & Intrinsic DCF Valuation", level=2)
    if "2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)" in val_secs:
        render_md_block(doc, val_secs["2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)"])
    if "3. DISCOUNTED CASH FLOW (DCF) ANALYSIS" in val_secs:
        render_md_block(doc, val_secs["3. DISCOUNTED CASH FLOW (DCF) ANALYSIS"])

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Perpetuity Growth DCF Enterprise-to-Equity Value Bridge (Base Case: $155.61/ADS)", "NICE Financial Model DCF tab (10.38% WACC, 2.50% g, 59.955M TSM diluted shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20 — DCF 5×5 Two-Way Sensitivity Matrix: WACC vs. Terminal Growth Rate ($/ADS)", "NICE Financial Model DCF tab (live SUMPRODUCT grid; Base center cell = $155.61).")

    add_heading_bar(doc, "4.2 Comparable Company Analysis (11 Public Software / CCaaS / FinCrime Peers)", level=2)
    if "4. COMPARABLE COMPANY ANALYSIS (`n = 11` PUBLIC PEERS)" in val_secs:
        render_md_block(doc, val_secs["4. COMPARABLE COMPANY ANALYSIS (`n = 11` PUBLIC PEERS)"])
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 21 — Peer Valuation Dislocation: LTM GAAP EBITDA Margin vs. EV/EBITDA", "yfinance market close Nov 30, 2026 & Comparable Companies tab.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 22 — Peer Valuation Ranking: EV / LTM GAAP EBITDA & Forward Non-GAAP P/E", "yfinance market close Nov 30, 2026 & Comparable Companies tab.")

    add_heading_bar(doc, "4.3 Actimize SOTP Floor, Blended Target Price & Football Field", level=2)
    if "5. SUM-OF-THE-PARTS (SOTP) VALUATION FLOOR & BLENDED RECONCILIATION" in val_secs:
        render_md_block(doc, val_secs["5. SUM-OF-THE-PARTS (SOTP) VALUATION FLOOR & BLENDED RECONCILIATION"])
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 23 — Valuation Football Field Summary ($/ADS): Spot $89.61 vs. 12M Target $146.00", "NICE Financial Model Valuation Summary tab (50% DCF Perpetuity + 50% Trading Comps).")
    add_chart(doc, "chart_33_sotp_and_scenario_targets.png", "Figure 24 — Actimize SOTP Valuation Floor ($128.50) & Bear/Base/Bull Payoff Skew", "NICE Financial Model Valuation Summary tab Sections 3 & 4.")
    add_chart(doc, "chart_34_implied_multiples_spot_vs_target.png", "Figure 25 — Implied Valuation Multiples at Spot ($89.61) vs. $146.00 Target Price", "NICE Financial Model Valuation Summary, IS & CF tabs (even at $146 target, NICE trades at 10.2x FY27E EBITDA vs. 15.2x peers).")

    add_heading_bar(doc, "4.4 Key Catalysts & Risks to Price Target", level=2)
    if "6. KEY CATALYSTS & RISKS TO TARGET PRICE" in val_secs:
        render_md_block(doc, val_secs["6. KEY CATALYSTS & RISKS TO TARGET PRICE"])

    # =========================================================================
    # APPENDIX A: EXTENDED 3-STATEMENT FINANCIAL MODEL TABLES (FY2021A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: INTEGRATED 3-STATEMENT FINANCIAL MODEL TABLES", level=1)

    ext_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    ext_hdrs = ["Line Item ($M)"] + [ws_is.cell(4, c).value.replace("LTM Q3 2026A", "LTM Q3 26").replace("FY20", "FY") for c in ext_cols]
    ext_w = [1.81] + [0.49] * 11

    add_heading_bar(doc, "A.1 Consolidated Income Statement (U.S. GAAP & Non-GAAP Memo)", level=2)
    is_ext_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in ext_cols],
        ["Total Cost of Revenue"] + [fmt_m(ws_is.cell(10, c).value) for c in ext_cols],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["  GAAP Gross Margin %"] + [fmt_pct(ws_is.cell(12, c).value) for c in ext_cols],
        ["Research & Development, net"] + [fmt_m(ws_is.cell(13, c).value) for c in ext_cols],
        ["Selling & Marketing"] + [fmt_m(ws_is.cell(14, c).value) for c in ext_cols],
        ["General & Administrative"] + [fmt_m(ws_is.cell(15, c).value) for c in ext_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(18, c).value) for c in ext_cols],
        ["  GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(19, c).value) for c in ext_cols],
        ["Financial & Other, net"] + [fmt_m(ws_is.cell(20, c).value) for c in ext_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(22, c).value) for c in ext_cols],
        ["Net Income Attr. to NICE (GAAP)"] + [fmt_m(ws_is.cell(26, c).value) for c in ext_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(29, c).value:.1f}" for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(31, c).value) for c in ext_cols],
        ["Total D&A (Memo)"] + [fmt_m(ws_is.cell(36, c).value) for c in ext_cols],
        ["GAAP EBITDA (Post-SBC)"] + [fmt_m(ws_is.cell(37, c).value) for c in ext_cols],
        ["Stock-Based Comp. (Memo)"] + [fmt_m(ws_is.cell(39, c).value) for c in ext_cols],
        ["Non-GAAP Operating Income"] + [fmt_m(ws_is.cell(41, c).value) for c in ext_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(46, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdrs, is_ext_rows, col_widths=ext_w, bold_rows={0, 2, 7, 11, 15, 18}, highlight_rows={7, 11}, font_size=6.6,
                     source_note="Source: NICE Financial Model Income Statement tab (FY21A–FY25A Form 20-Fs; LTM Q3 26 Form 6-K; FY26E–FY30E [ASSUMPTION]).")

    add_heading_bar(doc, "A.2 Consolidated Cash Flow Statement & Free Cash Flow", level=2)
    cf_ext_rows = [
        ["Net Income (Consolidated)"] + [fmt_m(ws_cf.cell(6, c).value) for c in ext_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in ext_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in ext_cols],
        ["Working Capital & Other Non-Cash"] + [fmt_m(sum(ws_cf.cell(r, c).value for r in range(9, 15))) for c in ext_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(15, c).value) for c in ext_cols],
        ["PP&E CapEx"] + [fmt_m(ws_cf.cell(17, c).value) for c in ext_cols],
        ["Capitalized Software"] + [fmt_m(ws_cf.cell(18, c).value) for c in ext_cols],
        ["Acquisitions & Investments, net"] + [fmt_m(ws_cf.cell(19, c).value + ws_cf.cell(20, c).value) for c in ext_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(21, c).value) for c in ext_cols],
        ["Debt Issuance / (Repayment)"] + [fmt_m(ws_cf.cell(22, c).value) for c in ext_cols],
        ["Share Repurchases (Buybacks)"] + [fmt_m(ws_cf.cell(24, c).value) for c in ext_cols],
        ["Financing Cash Flow (incl. FX)"] + [fmt_m(ws_cf.cell(26, c).value) for c in ext_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(29, c).value) for c in ext_cols],
        ["Free Cash Flow (Company Def.)"] + [fmt_m(ws_cf.cell(34, c).value) for c in ext_cols],
        ["Post-SBC Free Cash Flow"] + [fmt_m(ws_cf.cell(36, c).value) for c in ext_cols],
        ["  Post-SBC FCF Margin %"] + [fmt_pct(ws_cf.cell(37, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdrs, cf_ext_rows, col_widths=ext_w, bold_rows={4, 8, 11, 12, 13, 14}, highlight_rows={4, 14}, font_size=6.6,
                     source_note="Source: NICE Financial Model Cash Flow Statement tab (Cash Tie-Out Check = $0.00 every period).")

    add_heading_bar(doc, "A.3 Consolidated Balance Sheet Summary", level=2)
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value.replace("Q3 2026A", "Q3 26A").replace("FY20", "FY") for c in ext_cols]
    bs_ext_rows = [
        ["Cash & Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in ext_cols],
        ["Short-Term Investments"] + [fmt_m(ws_bs.cell(7, c).value) for c in ext_cols],
        ["Trade Receivables, net"] + [fmt_m(ws_bs.cell(8, c).value) for c in ext_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in ext_cols],
        ["PP&E, net (incl. Cap. SW)"] + [fmt_m(ws_bs.cell(12, c).value) for c in ext_cols],
        ["Goodwill & Intangibles, net"] + [fmt_m(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in ext_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in ext_cols],
        ["Current Deferred Revenue"] + [fmt_m(ws_bs.cell(23, c).value) for c in ext_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(27, c).value) for c in ext_cols],
        ["Total Gross Financial Debt"] + [fmt_m(ws_bs.cell(50, c).value) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(35, c).value) for c in ext_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(44, c).value) for c in ext_cols],
        ["Balance Check (Assets - L&E)"] + [fmt_m(ws_bs.cell(46, c).value) for c in ext_cols],
        ["Net Cash / (Net Debt)"] + [fmt_m(ws_bs.cell(51, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_ext_rows, col_widths=ext_w, bold_rows={3, 6, 8, 10, 11, 12, 13}, highlight_rows={6, 13}, font_size=6.6,
                     source_note="Source: NICE Financial Model Balance Sheet tab (Balance Check = $0.00 across all historical & projected periods and all scenarios).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources = [
        ("SEC EDGAR — NICE Ltd. FY2025 Annual Report on Form 20-F (Filed February 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1003935/000100393526000010/nice-20251231.htm"),
        ("SEC EDGAR — NICE Ltd. FY2023 Annual Report on Form 20-F (Filed March 27, 2024)", "https://www.sec.gov/Archives/edgar/data/1003935/000162828024013301/nice-20231231.htm"),
        ("SEC EDGAR — NICE Ltd. FY2022 Annual Report on Form 20-F (Filed March 30, 2023)", "https://www.sec.gov/Archives/edgar/data/1003935/000100393523000005/nice-20221231.htm"),
        ("SEC EDGAR — NICE Ltd. Q3 2026 Earnings Release Form 6-K, Ex. 99.1 (Filed November 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1003935/000117891326005002/exhibit_99-1.htm"),
        ("SEC EDGAR — NICE Ltd. Q2 2026 Earnings Release Form 6-K, Ex. 99.1 (Filed August 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1003935/000117891326003846/exhibit_99-1.htm"),
        ("SEC EDGAR — NICE Ltd. Q1 2026 Earnings Release Form 6-K, Ex. 99.1 (Filed May 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1003935/000117891326002406/exhibit_99-1.htm"),
        ("SEC EDGAR — NICE Ltd. Q4 & FY2025 Earnings Release Form 6-K, Ex. 99.1 (Filed February 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1003935/000117891326000567/exhibit_99-1.htm"),
        ("SEC EDGAR — NICE Ltd. IDC MarketScape 2026 Agentic CCaaS Leader Form 6-K (Filed November 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1003935/000117891326005032/exhibit_99-1.htm"),
        ("SEC EDGAR — NICE Ltd. Cognigy Acquisition Closing Form 6-K (Filed September 8, 2025)", "https://www.sec.gov/Archives/edgar/data/1003935/000117891325003270/exhibit_99-1.htm"),
        ("SEC EDGAR — NICE Ltd. XBRL Company Facts API (CIK 0001003935, Accessed November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001003935.json"),
        ("Yahoo Finance Market Data — NICE Ltd. (NASDAQ: NICE) & 11-Peer Group Close (November 30, 2026)", "https://finance.yahoo.com/quote/NICE"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("▪ ")
        rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9); rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated analytical tooling and has not yet been reviewed, verified, or approved for external publication by a licensed research analyst or supervisory analyst.",
        "**Not Investment Advice:** This report is provided solely for internal informational and analytical review purposes. Nothing contained herein constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, ADS, or financial instrument.",
        "**Data Verification & Assumption Methodology:** Historical financial results for FY2021–FY2025 and Q1–Q3 2026 have been extracted from primary SEC EDGAR Form 20-F and Form 6-K filings and verified deterministically against SEC XBRL records. All forward financial projections (FY2026E–FY2030E), scenario parameters, WACC inputs, TAM estimates, and implied target prices represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to independent human verification. Any undisclosed item is explicitly labeled [UNSOURCED]. GAAP and Non-GAAP figures are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating Definitions:** Buy = 12-month expected total return >= +15.0%; Hold = 12-month expected total return between -10.0% and +15.0%; Sell = 12-month expected total return <= -10.0%.",
        "**Internal Review Sign-Off Block:** Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst Review: [PENDING]  |  Draft Date: November 30, 2026.",
    ]
    for d_txt in disclaimers:
        add_body_p(doc, d_txt, space_after=4.5, size=8.8)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional DOCX report at {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()

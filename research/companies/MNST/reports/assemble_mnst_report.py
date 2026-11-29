#!/usr/bin/env python3
"""
Monster Beverage Corporation (NASDAQ: MNST) — Task 5 Initiation Report Assembler
Programmatically builds research/companies/MNST/reports/MNST_Initiation_Report_2026-11-28.docx
from Task 1 prose, audited Task 2/3 Excel cached values (data_only=True), and Task 4 300-DPI PNGs.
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

BASE_DIR = Path("research/companies/MNST")
MODEL_PATH = BASE_DIR / "models/MNST_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE_DIR / "reports/MNST_Research_Document_2026-11-28.md"
TASK3_PATH = BASE_DIR / "reports/MNST_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/MNST_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
HI_HEX = "BDD7EE"
ALT_HEX = "F7F9FC"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1A, 0x1A, 0x1A)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    hl.append(r)
    paragraph._p.append(hl)


def add_field(run, instruction: str):
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK):
    """Parse inline **bold** and *italic* cleanly without leaving any raw markdown syntax."""
    tokens = re.split(r'(\*\*.*?\*\*|\*[^\*]+?\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok.replace("`", ""))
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
        pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
        r = p.add_run(f"  {text}")
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(12)
        r.font.color.rgb = RGB_WHITE
        # Also set outlineLvl=0 so Word TOC picks it up
        outline = OxmlElement("w:outlineLvl")
        outline.set(qn("w:val"), "0")
        pPr.append(outline)
        return p
    elif level == 2:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pPr.append(parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>'
        ))
        outline = OxmlElement("w:outlineLvl")
        outline.set(qn("w:val"), "1")
        pPr.append(outline)
        r = p.add_run(text)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.color.rgb = RGB_NAVY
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
        r.font.color.rgb = RGB_NAVY
        return p


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, bullet_char: str = "■", size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.16)
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(4.0)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet_char} ")
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart_block(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(1)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = RGB_GREY


def add_styled_table(
    doc, headers: list[str], rows: list[list[str]], title: str | None = None,
    source: str | None = None, bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None, font_size: float = 8.2
):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.bold = True
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.color.rgb = RGB_NAVY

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
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        row_obj._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hi = i in highlight_rows
        is_b = i in bold_rows or is_hi
        bg = HI_HEX if is_hi else (ALT_HEX if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.font.color.rgb = RGB_GREY
    return tbl


def parse_md_sections(md_text: str) -> dict[str, str]:
    """Split Task 1 markdown by ## N. headings into an ordered dict."""
    parts = re.split(r'^##\s+', md_text, flags=re.M)
    sections = {}
    for p in parts[1:]:
        lines = p.splitlines()
        title = lines[0].strip()
        body = "\n".join(lines[1:]).strip()
        sections[title] = body
    return sections


def render_md_block(doc, md_body: str):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_heading_bar(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            add_heading_bar(doc, line[4:].strip(), level=2)
            i += 1
            continue
        # Markdown table block
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            rows = []
            for tl in tbl_lines[2:]:
                rows.append([c.strip().replace("**", "").replace("*", "") for c in tl.strip("|").split("|")])
            add_styled_table(doc, headers, rows, font_size=7.8)
            continue
        # Bullets
        if line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip(), bullet_char="•", size=9.2)
            i += 1
            continue
        if re.match(r'^\d+\.\s+', line):
            txt = re.sub(r'^\d+\.\s+', '', line)
            add_bullet_p(doc, txt, bullet_char="■", size=9.2)
            i += 1
            continue
        # Regular paragraph (merge consecutive non-blank plain lines)
        para_lines = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "- ", "* ", "|", "---")) or re.match(r'^\d+\.\s+', nxt):
                break
            para_lines.append(nxt)
            i += 1
        merged = " ".join(para_lines)
        if merged.startswith("*") and merged.endswith("*") and "Source" in merged:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(merged.strip("*"))
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.color.rgb = RGB_GREY
        else:
            add_body_p(doc, merged)


def fmt_m(v): return f"${v:,.1f}" if isinstance(v, (int, float)) else str(v or "—")
def fmt_m0(v): return f"${v:,.0f}" if isinstance(v, (int, float)) else str(v or "—")
def fmt_px(v): return f"${v:,.2f}" if isinstance(v, (int, float)) else str(v or "—")
def fmt_pct(v): return f"{v*100:.1f}%" if isinstance(v, (int, float)) else str(v or "—")
def fmt_x(v): return f"{v:.1f}x" if isinstance(v, (int, float)) else str(v or "—")


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    t1_sections = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))

    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["B16"].value)
    blended_unr = float(ws_val["F12"].value)
    impl_ret = float(ws_val["B19"].value)
    rating = str(ws_val["B20"].value)
    mcap_b = float(ws_dcf["C14"].value) / 1000
    ev_b = (float(ws_dcf["C14"].value) - float(ws_dcf["C20"].value)) / 1000
    wacc_v = float(ws_wacc["B27"].value)
    g_v = float(ws_dcf["C22"].value)
    perp_px = float(ws_dcf["C47"].value)
    exit_px = float(ws_dcf["C57"].value)
    prob_px = float(ws_val["C27"].value)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True

    # Running Header & Footer (Pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Monster Beverage Corp. (NASDAQ: MNST) | Initiating Coverage")
    rh.font.name = "Calibri"; rh.font.size = Pt(8); rh.font.color.rgb = RGB_GREY

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 28, 2026   |   Page ")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(8); rf1.font.color.rgb = RGB_GREY
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = RGB_GREY
    add_field(r_pg, "PAGE")
    rf2 = ftr.add_run(" of "); rf2.font.name = "Calibri"; rf2.font.size = Pt(8); rf2.font.color.rgb = RGB_GREY
    r_num = ftr.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(8); r_num.font.color.rgb = RGB_GREY
    add_field(r_num, "NUMPAGES")

    # First-page footer
    fftr = sec.first_page_footer.paragraphs[0]
    rff = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | Page 1")
    rff.font.name = "Calibri"; rff.font.size = Pt(7.8); rff.font.color.rgb = RGB_GREY

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    p_draft = doc.add_paragraph()
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(2)
    p_draft._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{RED_HEX}"/>'))
    rd = p_draft.add_run("  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.bold = True; rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.font.color.rgb = RGB_WHITE

    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.space_before = Pt(0); p_hdr.paragraph_format.space_after = Pt(4)
    p_hdr._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
    r1 = p_hdr.add_run("  INITIATING COVERAGE  |  MONSTER BEVERAGE CORPORATION (NASDAQ: MNST)\n")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(13); r1.font.color.rgb = RGB_WHITE
    r2 = p_hdr.add_run("  Consumer Staples — Global Energy Drinks  |  November 28, 2026  |  Currency: USD (Post-Aug 2026 2-for-1 Split)")
    r2.font.name = "Calibri"; r2.font.size = Pt(9); r2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top 2-column grid: Left = Rating & Analyst Box; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.columns[0].width = Inches(2.65)
    top_tbl.columns[1].width = Inches(4.35)
    c_left, c_right = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    shade_cell(c_left, ALT_HEX)
    set_cell_margins(c_left, top=60, bottom=60, left=80, right=80)
    set_cell_margins(c_right, top=20, bottom=20, left=60, right=20)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(3)
    rl_rat = pl.add_run(f"RATING: {rating}\n")
    rl_rat.bold = True; rl_rat.font.name = "Calibri"; rl_rat.font.size = Pt(13); rl_rat.font.color.rgb = RGB_RED

    kv_items = [
        ("Price (Nov 27, 2026):", f"${curr_px:.2f}"),
        ("12M Target Price:", f"${tgt_px:.2f} ({impl_ret*100:+.1f}%)"),
        ("52-Week Range:", "$35.43 – $50.17"),
        ("Diluted Market Cap:", f"${mcap_b:.1f}B"),
        ("Enterprise Value:", f"${ev_b:.1f}B"),
        ("Net Cash & Mkt. Sec.:", f"${float(ws_dcf['C20'].value)/1000:.2f}B"),
        ("Dividend Yield:", "0.0%"),
        ("FY2026E / FY2027E EPS:", f"${ws_is['H29'].value:.2f} / ${ws_is['I29'].value:.2f}"),
        ("FY2027E P/E / EV/EBITDA:", f"{curr_px/ws_is['I29'].value:.1f}x / {(ev_b*1000)/ws_is['I16'].value:.1f}x"),
        ("Review Analyst:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status:", "DRAFT — INTERNAL REVIEW"),
    ]
    for k, v in kv_items:
        pk = c_left.add_paragraph()
        pk.paragraph_format.space_before = Pt(0.5); pk.paragraph_format.space_after = Pt(1.5)
        rk = pk.add_run(f"{k} ")
        rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.color.rgb = RGB_NAVY
        rv = pk.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = RGB_DARK

    pr_cap = c_right.paragraphs[0]
    pr_cap.paragraph_format.space_after = Pt(2)
    rcap = pr_cap.add_run("Figure 1 - MNST 24M Split-Adjusted Stock Price vs. 12M Target")
    rcap.bold = True; rcap.font.name = "Calibri"; rcap.font.size = Pt(8.5); rcap.font.color.rgb = RGB_NAVY
    pr_img = c_right.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.15))
    pr_src = c_right.add_paragraph()
    rsrc = pr_src.add_run("Source: Digrin, Barchart/Investing.com (Nov 27, 2026), internal draft model.")
    rsrc.italic = True; rsrc.font.name = "Calibri"; rsrc.font.size = Pt(7.2); rsrc.font.color.rgb = RGB_GREY

    # Section bar & 4 quantified thesis bullets
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(5); p_bar.paragraph_format.space_after = Pt(3)
    p_bar._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUB_HEX}"/>'))
    rbar = p_bar.add_run(f"  INITIATING COVERAGE — {rating} ($37.50 PT) | ELITE GLOBAL COMPOUNDER PRICED FOR PERFECTION IN A 5% RATE WORLD")
    rbar.bold = True; rbar.font.name = "Calibri"; rbar.font.size = Pt(9.2); rbar.font.color.rgb = RGB_NAVY

    add_bullet_p(doc,
        "**Initiating Coverage at SELL with a $37.50 12M Target Price (-12.0% downside).** Monster Beverage is an exceptional global franchise, yet at $42.59 (27.9x LTM EV/EBITDA; 31.3x FY27E P/E) with 10-year U.S. Treasury yields at 4.94%, shares leave no margin of safety. Blending DCF (50% wt: Perpetuity $32.04 / Exit Multiple $41.25) and quality-adjusted Comps (50% wt: EV/EBITDA $39.65 / P/E $39.43) yields $37.63 (rounded $37.50); probability-weighted expected value is $37.06 (-13.0%). We favor entry only on pullbacks into the $32.00–$34.50 zone.", size=8.6)
    add_bullet_p(doc,
        "**International breakout drives 20.9% 9M 2026 revenue surge, powered by the Coca-Cola bottling moat.** Q3 2026 net sales jumped 16.7% YoY to a record $2.56B (9M 2026: $7.45B), led by international revenue surging 28.1% YoY to $1.20B (47% of total vs. 43% a year ago). Distributed across 158 countries via Coca-Cola bottlers (TCCC owns 20.9% of MNST), our above-consensus Base Case projects FY26E revenue of $9.86B (+18.9%) and FY27E of $10.98B (+11.3%), scaling to $15.15B by FY31E (8.9% 5Y CAGR [ASSUMPTION]).", size=8.6)
    add_bullet_p(doc,
        "**Near-term gross margin headwinds and heightened U.S. competition test Nov 1, 2026 pricing elasticity.** Q3 2026 gross margin contracted 100 bps YoY to 54.7% due to international mix dilution, Midwest aluminum tariffs (~100 bps impact), and freight-in inflation. Concurrently, Celsius Holdings expanded to 20.1% U.S. RTD energy dollar share (Q2 2026 Circana) after acquiring Alani Nu and Rockstar in 2025, making MNST's Nov 1, 2026 U.S. price increase and FLRT™ launch critical H1 2027 execution checkpoints.", size=8.6)
    add_bullet_p(doc,
        "**Fortress debt-free balance sheet ($4.63B net cash) cushions downside, but cannot offset multiple compression.** Following full term-loan repayment in April 2025, MNST carries $0 bank debt, generates >23% FCF margins ($2.31B FY26E rising to $4.03B by FY31E), and holds $800M in active buyback authorizations. However, with co-founder Rodney Sacks retiring Dec 31, 2026 and valuation at a 71% EV/EBITDA premium to peers, risk/reward skews negatively over the next 12 months.", size=8.6)

    # Bottom Page 1 Financial Summary Table (FY24A, FY25A, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 8, 9, 10]
    p1_hdrs = ["Summary Metrics (GAAP, $M)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["Gross Profit Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT, $M)"] + [fmt_m(ws_is.cell(13, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M; SBC Expensed)"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(17, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($, split-adj.)"] + [fmt_px(ws_is.cell(29, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(29, c).value) for c in p1_cols],
        ["Implied P/E @ $42.59 (x)"] + [fmt_x(curr_px / ws_is.cell(29, c).value) for c in p1_cols],
        ["Implied EV / EBITDA @ $42.59 (x)"] + [fmt_x((ev_b * 1000) / ws_is.cell(16, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 4, 6}, highlight_rows={6},
                     source="MNST FY2025 10-K, Q3 2026 10-Q, internal draft model (all shares/EPS split-adjusted post-Aug 2026 2:1 split; 'E' = [ASSUMPTION]).", font_size=7.8)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    toc_guide = [
        ("1. Investment Thesis & Key Investment Risks", "Four core pillars balancing global moat against 4.94% Rf valuation reality, plus 11 categorized risks"),
        ("2. Company Overview & Business Model (Company 101)", "Asset-light concentrate/co-packer engine, 47% international mix, $4.63B net cash fortress"),
        ("3. Company History & Strategic Milestones", "From Hansen Natural (1935/1992) to Monster Energy (2002), TCCC Alliance (2015), 2:1 Split (2026)"),
        ("4. Management Team, Succession & Governance", "DEF 14A bios (Schlosberg, Sacks, Kelly, Gehring, Carling), 70% independent board, 20.9% TCCC stake"),
        ("5. Products, Segment Economics & Pricing", "Monster Energy Drinks, Strategic Brands (68.7% GM), Alcohol Brands impairments, Nov 2026 pricing"),
        ("6. Customers & Go-to-Market", "Coca-Cola bottling network moat, CCEP (17%) & COKE (9%) concentration, sponsorship flywheel"),
        ("7. Industry Overview, Competitive Landscape & TAM", "$90B+ global energy market, Red Bull (34.4%), MNST (32.2%), Celsius/Alani Nu/Rockstar (20.1%), KDP"),
        ("8. Financial Analysis, Projections & Scenarios", "FY21A–FY31E 3-statement model, ASU 2023-07 margins, FCF conversion, Bear/Base/Bull scenarios"),
        ("9. Valuation Analysis & Price Target Reconciliation", "Gross-debt WACC (8.30%), 5Y DCF (Perp & Exit), 5x5 Sensitivity, 7-Peer Comps, Football Field"),
        ("10. Appendices: Model Summary, Data Sources & Disclosures", "11-year summary table, hyperlinked SEC EDGAR references, mandatory internal draft disclaimers"),
    ]
    add_styled_table(doc, ["Report Section", "Key Analytical Scope"], [[a, b] for a, b in toc_guide],
                     title="Report Navigation & Coverage Roadmap", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY INVESTMENT RISKS", level=1)
    add_heading_bar(doc, "Core Investment Thesis — Great Business, Unforgiving Multiple", level=2)
    add_body_p(doc,
        "We initiate coverage on Monster Beverage Corporation (NASDAQ: MNST) with a **SELL** rating and a 12-month target price of **$37.50** (unrounded blended fair value $37.63), representing **-12.0% downside** from the November 27, 2026 closing price of $42.59. Our negative stance is strictly **valuation-driven, not a critique of business quality**. Monster possesses one of the widest economic moats in global consumer staples (asset-light flavor concentrate and co-packer architecture paired with The Coca-Cola Company's 158-country distribution network) and is currently delivering its strongest top-line acceleration since 2021 (9M 2026 net sales +20.9% YoY to $7,453.8M). However, with the 10-year U.S. Treasury yield standing at **4.94%** (Nov 27, 2026) and MNST trading at **27.9x LTM EV/EBITDA** and **31.3x FY2027E P/E**—a 71% EV/EBITDA premium to beverage peers—investors are paying upfront for nearly a decade of unblemished double-digit compounding while absorbing active gross margin headwinds (54.7% in Q3 2026, -100 bps YoY) and intensified U.S. wellness competition from Celsius/Alani Nu and Keurig Dr Pepper (Ghost/C4).")

    add_bullet_p(doc,
        "**Pillar 1 — Coca-Cola Global Distribution Moat & International Compounding (Structural Tailwind):** International net sales surged 28.1% YoY in Q3 2026 to $1.20B (47% of consolidated sales vs. 43% in Q3 2025), led by EMEA (+33.0% in 9M 2026), Latin America (+46.7%), and Asia Pacific (+28.5%). Through Coca-Cola system anchor bottlers—most notably CCEP (17% of Q3 2026 sales)—and high-margin affordable energy concentrate brands Predator® and Fury® (Strategic Brands 68.7% FY25A gross margin), international sales are positioned to surpass 50% of total revenue by FY2029E [ASSUMPTION].")
    add_bullet_p(doc,
        "**Pillar 2 — Asset-Light Cash Generation & Debt-Free Balance Sheet (Downside Cushion):** Minimal CapEx intensity (1.5%–1.6% of net sales) enables >100% GAAP net income-to-FCF conversion ($1,965.9M FY25A FCF; $2,308.0M FY26E rising to $4,028.3M by FY31E). After fully retiring its $750M term loan in April 2025, MNST closed Q3 2026 with $4,631.3M in cash and marketable debt securities against $0 bank debt ($4.1M finance leases) and $800.0M in remaining buyback authorizations, supporting $1.2B/year of modeled repurchases [ASSUMPTION].")
    add_bullet_p(doc,
        "**Pillar 3 — Gross Margin Compression & U.S. Competitive Intensity (Near-Term Overhang):** Despite strong top-line velocity, Q3 2026 gross margin slipped 100 bps YoY to 54.7% as lower-margin international mix, elevated Midwest aluminum tariffs (~100 bps headwind), and freight-in inflation weighed on unit profitability. Simultaneously, Celsius Holdings' 2025 acquisitions of Alani Nu and Rockstar consolidated a 20.1% U.S. RTD energy dollar share rival (Q2 2026 Circana), raising execution stakes around Monster's November 1, 2026 U.S. frontline price increase.")
    add_bullet_p(doc,
        "**Pillar 4 — Asymmetric Valuation Risk at 27.9x EV/EBITDA & 8.30% WACC (Decisive Catalyst for SELL):** Even modeling above-consensus revenue ($10.98B FY27E vs. $10.81B Street) and EPS ($1.36 vs. $1.30 Street), our Perpetuity Growth DCF (8.30% WACC, 3.00% terminal growth) implies **$32.04/sh (-24.8%)**, our Exit Multiple DCF (19.5x FY31E EBITDA) implies **$41.25/sh (-3.2%)**, and Quality-Adjusted Trading Comps (21.5x FY27E EV/EBITDA / 29.0x P/E) imply **$39.65 / $39.43**. Our disciplined buy-zone entry target is **$32.00–$34.50**.")

    add_heading_bar(doc, "Key Investment Risks (Summary Matrix — Detailed Analysis in Section 7)", level=2)
    if "9. RISK ASSESSMENT" in t1_sections:
        render_md_block(doc, t1_sections["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTIONS 2–7: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW & BUSINESS MODEL (COMPANY 101)", level=1)
    if "1. COMPANY OVERVIEW" in t1_sections:
        render_md_block(doc, t1_sections["1. COMPANY OVERVIEW"])
    add_chart_block(doc, "chart_05_international_mix_evolution.png",
                    "Figure 5 - Monster Beverage Geographic Mix Shift Evolution (FY2021A–FY2031E)",
                    "MNST FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q, internal Base Case projections [ASSUMPTION].")

    add_heading_bar(doc, "3. COMPANY HISTORY & STRATEGIC MILESTONES", level=1)
    if "2. COMPANY HISTORY" in t1_sections:
        render_md_block(doc, t1_sections["2. COMPANY HISTORY"])

    add_heading_bar(doc, "4. MANAGEMENT TEAM, SUCCESSION & CORPORATE GOVERNANCE", level=1)
    if "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE" in t1_sections:
        render_md_block(doc, t1_sections["3. MANAGEMENT TEAM & CORPORATE GOVERNANCE"])
    add_chart_block(doc, "chart_27_ownership_structure.png",
                    "Figure 27 - Monster Beverage Beneficial Ownership Structure (March 2026)",
                    "MNST 2026 Definitive Proxy Statement (Form DEF 14A, filed March 27, 2026).", width_in=5.4)

    add_heading_bar(doc, "5. PRODUCTS, SEGMENT ECONOMICS & PRICING", level=1)
    if "4. PRODUCTS & SERVICES" in t1_sections:
        render_md_block(doc, t1_sections["4. PRODUCTS & SERVICES"])
    add_chart_block(doc, "chart_06_segment_profitability_margins.png",
                    "Figure 6 - FY2025A Segment Profitability Profile (ASU 2023-07 Disaggregation)",
                    "MNST FY2025 Form 10-K Note 17 (Alcohol Brands includes $38.4M intangibles impairment).")

    add_heading_bar(doc, "6. CUSTOMERS & GO-TO-MARKET", level=1)
    if "5. CUSTOMERS & GO-TO-MARKET" in t1_sections:
        render_md_block(doc, t1_sections["5. CUSTOMERS & GO-TO-MARKET"])

    add_heading_bar(doc, "7. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)
    if "6. INDUSTRY OVERVIEW" in t1_sections:
        render_md_block(doc, t1_sections["6. INDUSTRY OVERVIEW"])
    add_chart_block(doc, "chart_17_us_energy_market_share.png",
                    "Figure 17 - U.S. RTD Energy Drink Dollar Market Share by Portfolio (Q2 2026 Circana)",
                    "Celsius Holdings Q2 2026 Investor Presentation citing Circana 13-week U.S. RTD energy data through June 28, 2026.", width_in=5.6)
    if "7. COMPETITIVE LANDSCAPE" in t1_sections:
        render_md_block(doc, t1_sections["7. COMPETITIVE LANDSCAPE"])
    if "8. MARKET OPPORTUNITY (TAM)" in t1_sections:
        render_md_block(doc, t1_sections["8. MARKET OPPORTUNITY (TAM)"])

    # =========================================================================
    # SECTION 8: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL!)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "8. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "8.1 Historical Financial Performance & Quarterly Momentum (FY2021A–Q3 2026A)", level=2)
    add_body_p(doc,
        "Between FY2021A and FY2025A, Monster compounded consolidated net sales at a **10.6% CAGR** from $5,541.4M to $8,294.3M, navigating the 2022 global aluminum/freight spike (when gross margin trough reached 50.3%) and the 2024 U.S. convenience-store slowdown (+4.9% sales growth) before re-accelerating sharply in FY2025 (+10.7% sales, +180 bps gross margin to 55.8%, +25.3% GAAP EBIT to $2,419.4M). Through the first nine months of FY2026, revenue growth surged to **+20.9% YoY** ($7,453.8M vs. $6,163.3M), lifting LTM Q3 2026A revenue to **$9,584.9M**, LTM GAAP EBITDA to **$2,854.1M** (29.8% margin), and LTM split-adjusted diluted EPS to **$1.10** (Q3 2026 Form 10-Q).")

    add_chart_block(doc, "chart_07_quarterly_momentum_2025_2026.png",
                    "Figure 7 - Quarterly Net Sales Acceleration vs. Gross Margin Trajectory (Q1'25–Q3'26)",
                    "MNST FY2025 Form 10-K, Q1–Q3 2026 Form 10-Qs (SEC EDGAR XBRL).")

    add_heading_bar(doc, "8.2 Revenue Model & Forward Projection Assumptions (FY2026E–FY2031E)", level=2)
    add_body_p(doc,
        "Our 5-year forward Base Case model (`MNST_Financial_Model_2026-11-28.xlsx`) anchors FY2026E tightly to 9M 2026 actuals ($7,453.8M) plus a seasonally conservative Q4 2026E ($2,410.7M, +13.1% YoY), yielding **FY2026E revenue of $9,864.5M (+18.9% YoY)**—virtually identical to Street consensus ($9.86B). From FY2026E through FY2031E, we project consolidated net sales to compound at an **8.9% 5-year CAGR** to **$15,148.3M** `[ASSUMPTION]`, driven by: (i) Monster Energy® Drinks growing at a 9.0% CAGR ($9,176.0M FY26E → $14,090.3M FY31E) as Nov 2026 U.S. pricing and Ultra/FLRT™ innovation offset domestic maturity; (ii) Strategic Brands growing at an 11.0% CAGR ($550.7M → $927.7M) propelled by Predator®/Fury® affordable energy expansion across emerging markets; and (iii) International (ex-U.S./Canada) rising from 38.8% of sales in FY2025A (42.3% LTM; 46% 9M26A) to **53.5% of consolidated sales by FY2031E** ($8,104.3M) `[ASSUMPTION]`.")

    add_chart_block(doc, "chart_02_revenue_and_growth.png",
                    "Figure 2 - Consolidated Net Sales ($M) & YoY Growth Trajectory (FY2021A–FY2031E)",
                    "MNST SEC filings (FY21A–FY25A), internal Base Case model [ASSUMPTION].")
    add_chart_block(doc, "chart_03_revenue_by_product_stacked_area.png",
                    "Figure 3 - Revenue by Reportable Segment (FY2021A–FY2031E)",
                    "MNST FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    add_chart_block(doc, "chart_04_revenue_by_geography_stacked_bar.png",
                    "Figure 4 - Revenue by Geographic Region & International Mix Shift (FY2021A–FY2031E)",
                    "MNST FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")

    # Segment & Geographic Revenue Table (FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY29E, FY31E)
    rev_cols = [4, 5, 6, 7, 8, 9, 11, 13]
    rev_hdrs = ["Revenue Disaggregation ($M)"] + [ws_rev.cell(5, c).value for c in rev_cols]
    rev_rows = [
        ["Monster Energy® Drinks"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Strategic Brands"] + [fmt_m(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Alcohol Brands"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Other (AFF 3P)"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["U.S. and Canada"] + [fmt_m(ws_rev.cell(24, c).value) for c in rev_cols],
        ["EMEA"] + [fmt_m(ws_rev.cell(25, c).value) for c in rev_cols],
        ["Asia Pacific (incl. Oceania)"] + [fmt_m(ws_rev.cell(26, c).value) for c in rev_cols],
        ["Latin America & Caribbean"] + [fmt_m(ws_rev.cell(27, c).value) for c in rev_cols],
        ["International (ex-U.S./CA) % of Total"] + [fmt_pct(ws_rev.cell(31, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, title="Table 1 - Segment & Geographic Revenue Model ($M)",
                     bold_rows={4, 9}, highlight_rows={4},
                     source="MNST FY2025 10-K, Q3 2026 10-Q, MNST_Financial_Model_2026-11-28.xlsx (Revenue Model tab; Seg vs. Geo Diff = $0.0).", font_size=7.4)

    add_chart_block(doc, "chart_08_case_volume_and_asp.png",
                    "Figure 8 - Energy Drink Case Volume (M 192-oz Cases) & Realized Net Sales per Case ($)",
                    "MNST FY2025 10-K, Q3 2026 10-Q, internal Base Case estimates [ASSUMPTION].")

    add_heading_bar(doc, "8.3 Margin Pathway, Operating Leverage, Cash Flow & Balance Sheet", level=2)
    add_body_p(doc,
        "In our Base Case `[ASSUMPTION]`, consolidated gross margin bottoms near **55.1% in FY2026E** (reflecting Q1–Q3 actuals of 55.2% and Midwest aluminum tariff headwinds) before recovering gradually to **56.0% by FY2030E–FY2031E** as the November 1, 2026 U.S. price increase, targeted international pricing, and higher-margin Strategic Brands concentrate growth offset structural international mix dilution. Disciplined SG&A scaling reduces Operating Expenses from 26.7% of net sales in FY2025A (25.8% FY2026E) to **24.4% by FY2031E**, expanding GAAP Operating (EBIT) margin from **29.2% (FY2025A)** to **31.6% (FY2031E)** and GAAP EBITDA margin from **30.5%** to **32.9%**. Effective cash tax rate is modeled at **24.0%** (matching FY24A 24.1% and 9M26A 24.2%), CapEx remains asset-light at **1.5%–1.6% of sales**, working capital stays tightly controlled (66 DSO / 78 DIO / 56 DPO), and Stock-Based Compensation (~1.3% of sales) is treated strictly as a real economic expense. We model **$400M** of share repurchases in FY2026E ($234.4M executed in 9M26) stepping up to **$1,200M/year** in FY2027E–FY2031E, shrinking diluted shares from 1,968.5M (FY26E) to 1,875.4M (FY31E) while net cash still compounds from $4.63B (Q3'26A) to $16.4B by FY31E.")

    add_chart_block(doc, "chart_10_gross_and_operating_margins.png",
                    "Figure 10 - Gross Profit Margin, OpEx % & GAAP Operating Margin Pathway (FY2021A–FY2031E)",
                    "MNST SEC filings, internal Base Case model [ASSUMPTION].")
    add_chart_block(doc, "chart_11_ebitda_and_eps_trajectory.png",
                    "Figure 11 - GAAP EBITDA ($M) & Split-Adjusted Diluted EPS ($) Trajectory (FY2021A–FY2031E)",
                    "MNST SEC filings (adjusted for Aug 2026 2:1 split), internal Base Case model [ASSUMPTION].")

    # Income Statement & Cash Flow / BS Highlights Table
    fin_cols = [4, 5, 6, 8, 9, 10, 11, 13]
    fin_hdrs = ["Financial Summary ($M, except EPS)"] + [ws_is.cell(5, c).value for c in fin_cols]
    fin_rows = [
        ["Net Sales"] + [fmt_m(ws_is.cell(6, c).value) for c in fin_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in fin_cols],
        ["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in fin_cols],
        ["Operating Expenses"] + [fmt_m(ws_is.cell(11, c).value) for c in fin_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(13, c).value) for c in fin_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(14, c).value) for c in fin_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(16, c).value) for c in fin_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(23, c).value) for c in fin_cols],
        ["Split-Adjusted Diluted EPS ($)"] + [fmt_px(ws_is.cell(29, c).value) for c in fin_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(13, c).value) for c in fin_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(15, c).value) for c in fin_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(29, c).value) for c in fin_cols],
        ["  FCF Margin (%)"] + [fmt_pct(ws_cf.cell(30, c).value) for c in fin_cols],
        ["Cash & Marketable Securities"] + [fmt_m(ws_bs.cell(39, c).value) for c in fin_cols],
        ["Long-Term Bank Debt"] + [fmt_m(ws_bs.cell(26, c).value) for c in fin_cols],
        ["Stockholders' Equity"] + [fmt_m(ws_bs.cell(34, c).value) for c in fin_cols],
        ["Balance Sheet Check (= $0.0)"] + [fmt_m(ws_bs.cell(37, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdrs, fin_rows, title="Table 2 - Integrated 3-Statement Summary (FY2023A–FY2031E)",
                     bold_rows={0, 4, 6, 7, 8, 11, 16}, highlight_rows={8, 11},
                     source="MNST_Financial_Model_2026-11-28.xlsx (Income Statement, Cash Flow Statement & Balance Sheet tabs).", font_size=7.2)

    add_chart_block(doc, "chart_12_free_cash_flow_and_conversion.png",
                    "Figure 12 - Asset-Light Cash Generation: Levered FCF, CapEx & FCF Margin (FY2021A–FY2031E)",
                    "MNST SEC filings, internal Base Case model [ASSUMPTION].")
    add_chart_block(doc, "chart_13_balance_sheet_cash_and_buybacks.png",
                    "Figure 13 - Capital Return & Net Cash Accumulation (FY2021A–FY2031E)",
                    "MNST SEC filings, internal Base Case model [ASSUMPTION].")

    add_heading_bar(doc, "8.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc,
        "Our workbook features a single workbook-wide `Case` selector (`Scenarios!B5`, 1=Bear, 2=Base, 3=Bull) driving all operating and valuation tabs simultaneously. In our **Bear Case (25% probability)**, U.S. competitive share loss to Celsius/Alani Nu and KDP/Ghost, aluminum tariffs, and slower international expansion compress FY26E–31E revenue CAGR to +5.3%, gross margin to 53.0%, and FY31E EBITDA to $3,466.4M (blended target **$28.67**, -32.7%). In our **Bull Case (20% probability)**, EMEA/APAC/LatAm hypergrowth and successful FLRT™/Ultra U.S. share gains drive +11.6% 5Y revenue CAGR, 57.8% terminal gross margin, and $6,268.3M FY31E EBITDA (blended target **$45.99**, +8.0%). Notably, even our Bull Case implies only +8.0% upside from $42.59—reinforcing the asymmetric risk/reward profile at current levels.")

    sc_tbl_rows = [
        ["Probability Weight", "25%", "55%", "20%"],
        ["FY2026E–FY2031E Revenue CAGR", "+5.3%", "+8.9%", "+11.6%"],
        ["FY2031E Revenue ($M)", fmt_m(ws_sc["B51"].value), fmt_m(ws_sc["C51"].value), fmt_m(ws_sc["D51"].value)],
        ["FY2031E Gross Margin (%)", fmt_pct(ws_sc["G29"].value), fmt_pct(ws_sc["G30"].value), fmt_pct(ws_sc["G31"].value)],
        ["FY2031E GAAP EBITDA ($M)", fmt_m(ws_sc["B52"].value), fmt_m(ws_sc["C52"].value), fmt_m(ws_sc["D52"].value)],
        ["FY2031E Split-Adjusted Diluted EPS ($)", fmt_px(ws_sc["B53"].value), fmt_px(ws_sc["C53"].value), fmt_px(ws_sc["D53"].value)],
        ["FY2031E Levered FCF ($M)", fmt_m(ws_sc["B54"].value), fmt_m(ws_sc["C54"].value), fmt_m(ws_sc["D54"].value)],
        ["Terminal Growth Rate (g)", fmt_pct(ws_sc["B46"].value), fmt_pct(ws_sc["C46"].value), fmt_pct(ws_sc["D46"].value)],
        ["Terminal Exit EV/EBITDA Multiple", fmt_x(ws_sc["B47"].value), fmt_x(ws_sc["C47"].value), fmt_x(ws_sc["D47"].value)],
        ["DCF Implied Price — Perpetuity ($)", fmt_px(ws_sc["B55"].value), fmt_px(ws_sc["C55"].value), fmt_px(ws_sc["D55"].value)],
        ["DCF Implied Price — Exit Multiple ($)", fmt_px(ws_sc["B56"].value), fmt_px(ws_sc["C56"].value), fmt_px(ws_sc["D56"].value)],
        ["Blended 12M Target Price ($)", fmt_px(ws_sc["B57"].value), fmt_px(ws_sc["C57"].value), fmt_px(ws_sc["D57"].value)],
        ["Implied Return vs. $42.59", fmt_pct(ws_sc["B57"].value/curr_px - 1), fmt_pct(ws_sc["C57"].value/curr_px - 1), fmt_pct(ws_sc["D57"].value/curr_px - 1)],
    ]
    add_styled_table(doc, ["Scenario Metric", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"],
                     sc_tbl_rows, title="Table 3 - Bear / Base / Bull Scenario Comparison (LibreOffice Verified)",
                     bold_rows={2, 4, 5, 11, 12}, highlight_rows={11},
                     source="MNST_Financial_Model_2026-11-28.xlsx (Scenarios tab; all forward figures [ASSUMPTION]).", font_size=8.0)

    add_chart_block(doc, "chart_14_scenario_revenue_and_ebitda.png",
                    "Figure 14 - Bear / Base / Bull FY2031E Revenue, EBITDA & FCF Comparison",
                    "MNST_Financial_Model_2026-11-28.xlsx (Scenarios tab) [ASSUMPTION].")

    # =========================================================================
    # SECTION 9: VALUATION ANALYSIS (WACC, DCF, SENSITIVITY, COMPS, SUMMARY)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "9. VALUATION ANALYSIS & 12-MONTH TARGET PRICE", level=1)

    add_heading_bar(doc, "9.1 Weighted Average Cost of Capital (Gross-Capitalization Basis)", level=2)
    add_body_p(doc,
        f"We compute MNST's WACC on a strict gross-capitalization basis (`E + D + P`) using a 10-year U.S. Treasury yield of **4.94%** (Nov 27, 2026), MNST's 5-year monthly raw beta of **0.51** Blume-adjusted to **0.67**, and a **5.00%** equity risk premium, producing a Cost of Equity of **{wacc_v*100:.2f}%** and a consolidated **WACC of {wacc_v*100:.2f}%** (99.995% equity weight vs. $4.1M finance lease gross debt weight of 0.005%; $0 preferred stock).")

    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury, Nov 27, 2026)", f"{ws_wacc['B6'].value*100:.2f}%", "U.S. Treasury / Trading Economics / FRED DGS10"],
        ["Raw 5Y Monthly Beta / Blume-Adjusted Beta", f"{ws_wacc['B7'].value:.2f} / {ws_wacc['B8'].value:.2f}", "StockAnalysis / MarketBeat; Blume 0.67β + 0.33 [ASSUMPTION]"],
        ["Equity Risk Premium (ERP)", f"{ws_wacc['B9'].value*100:.2f}%", "Damodaran / institutional benchmark [ASSUMPTION]"],
        ["Cost of Equity (Ke)", f"{ws_wacc['B10'].value*100:.2f}%", "Rf + Adj. Beta × ERP"],
        ["Pre-Tax / After-Tax Cost of Debt (24.0% Tax)", f"{ws_wacc['B13'].value*100:.2f}% / {ws_wacc['B15'].value*100:.2f}%", "Rf + 126 bps IG spread; tax-shielded"],
        ["Diluted Market Cap (E) / Gross Debt (D)", f"${ws_wacc['B19'].value:,.1f}M / ${ws_wacc['B20'].value:.1f}M", "99.995% Equity / 0.005% Debt (0.0% Preferred)"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_v*100:.2f}%", "Gross-capitalization basis (named range DCF_WACC)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
                     title="Table 4 - Weighted Average Cost of Capital (WACC) Build",
                     bold_rows={3, 6}, highlight_rows={6},
                     source="MNST_Financial_Model_2026-11-28.xlsx (WACC tab; Nov 27, 2026 market data).", font_size=8.0)

    add_heading_bar(doc, "9.2 Discounted Cash Flow (DCF) Analysis & Sensitivity", level=2)
    add_body_p(doc,
        f"Discounting 5-year explicit Base Case UFCFs (FY2027E–FY2031E: $2,311.5M rising to $3,462.3M; SBC expensed) via the mid-year convention (`t - 0.5`) at **{wacc_v*100:.2f}% WACC** produces PV of Explicit UFCFs of **$11,786.5M**. Under our primary **Perpetuity Growth Method (`g = {g_v*100:.2f}%`, mid-year TV at `t = 4.5`)**, PV of Terminal Value equals **$47,018.0M** (80.0% of Implied EV of $58,804.5M—disclosed transparently as normal for a high-growth international compounder without artificially tuning WACC or `g`). Adding MNST's **$4,627.2M net cash & marketable debt securities** ($2,148.4M cash + $1,555.9M ST investments + $927.0M LT marketable Treasuries/bonds less $4.1M finance leases; ASC 842 operating leases not deducted as rent is expensed in EBIT) yields Implied Equity Value of **$63,431.7M**, or **${perp_px:.2f} per diluted share (-24.8%)** across 1,979.5M TSM diluted shares. Cross-checking via our **Exit Multiple Method (`19.5x` FY2031E GAAP EBITDA of $4,983.8M, strictly discounted end-of-year at `(1+WACC)^5`)** yields PV of TV of $65,235.8M, Implied EV of $77,022.3M, Equity Value of $81,649.5M, and **${exit_px:.2f}/share (-3.2%)**.")

    dcf_hdrs = ["DCF UFCF Schedule ($M)", "FY2027E (Y1)", "FY2028E (Y2)", "FY2029E (Y3)", "FY2030E (Y4)", "FY2031E (Y5)", "5Y Sum / CAGR"]
    dcf_rows = [
        ["Net Sales"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(3, 8)] + [fmt_pct(ws_dcf["H27"].value)],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(28, c).value) for c in range(3, 8)] + [fmt_pct(ws_dcf["H28"].value)],
        ["NOPAT (@ 24.0% Cash Tax)"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H31"].value)],
        ["Plus: D&A"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H32"].value)],
        ["Less: CapEx"] + [fmt_m(ws_dcf.cell(33, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H33"].value)],
        ["Less: Δ Net Working Capital"] + [fmt_m(ws_dcf.cell(34, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H34"].value)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(35, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H35"].value)],
        ["Mid-Year Discount Factor"] + [f"{ws_dcf.cell(38, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["PV of Explicit UFCF ($M)"] + [fmt_m(ws_dcf.cell(39, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H39"].value)],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, title="Table 5 - 5-Year Explicit Unlevered Free Cash Flow Schedule (Base Case)",
                     bold_rows={2, 6, 8}, highlight_rows={6, 8},
                     source="MNST_Financial_Model_2026-11-28.xlsx (DCF tab; all forward figures [ASSUMPTION]).", font_size=7.6)

    add_chart_block(doc, "chart_29_dcf_value_bridge.png",
                    "Figure 29 - DCF Enterprise-to-Equity Value Bridge Waterfall ($B, Base Case Perpetuity)",
                    "MNST_Financial_Model_2026-11-28.xlsx (DCF tab; Q3 2026 actual balance sheet bridge).")
    add_chart_block(doc, "chart_28_dcf_sensitivity_heatmap.png",
                    "Figure 28 - DCF Two-Way Sensitivity Heatmap ($/Share, WACC vs. Terminal Growth Rate)",
                    "MNST_Financial_Model_2026-11-28.xlsx (DCF tab; live SUMPRODUCT 5×5 grid centered at $32.04).", width_in=5.5)

    add_heading_bar(doc, "9.3 Comparable Companies Analysis", level=2)
    add_body_p(doc,
        "We benchmark MNST against seven global beverage and high-margin consumer staples peers (`KO`, `PEP`, `KDP`, `CELH`, `CCEP`, `MDLZ`, `PG`) using November 27, 2026 market pricing. At **27.9x LTM EV/EBITDA** and **31.3x FY2027E P/E**, MNST commands a **+71% EV/EBITDA premium** and **+55% NTM P/E premium** to peer medians (16.3x EV/EBITDA; 20.2x NTM P/E). Applying quality-adjusted FY2027E multiples of **21.5x EV/EBITDA** (+23% above peer 75th percentile of 17.5x; 21% below KO's 27.4x LTM) and **29.0x NTM P/E** (modest premium to KO's 28.0x for faster EPS growth) yields implied values of **$39.65/sh** and **$39.43/sh**, respectively `[ASSUMPTION]`.")

    comp_hdrs = ["Company (Ticker)", "Price", "MCap ($B)", "EV ($B)", "LTM Rev", "GM %", "OpM %", "EV/Rev", "EV/EBITDA", "NTM P/E"]
    comp_rows = []
    for r in list(range(6, 13)) + [14, 15, 16, 17, 18, 20]:
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            fmt_px(ws_comp.cell(r, 2).value) if isinstance(ws_comp.cell(r, 2).value, (int, float)) else "—",
            f"${ws_comp.cell(r, 3).value:.1f}",
            f"${ws_comp.cell(r, 4).value:.1f}",
            f"${ws_comp.cell(r, 5).value:.1f}",
            fmt_pct(ws_comp.cell(r, 7).value),
            fmt_pct(ws_comp.cell(r, 8).value),
            fmt_x(ws_comp.cell(r, 9).value),
            fmt_x(ws_comp.cell(r, 10).value),
            fmt_x(ws_comp.cell(r, 11).value),
        ])
    add_styled_table(doc, comp_hdrs, comp_rows, title="Table 6 - Global Beverage & Consumer Staples Comparable Companies (Nov 27, 2026)",
                     bold_rows={7, 8, 9, 10, 11, 12}, highlight_rows={9, 12},
                     source="MNST_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Nov 27, 2026 market data & SEC filings).", font_size=7.3)

    add_chart_block(doc, "chart_31_peer_multiples_comparison.png",
                    "Figure 31 - Beverage Peer Trading Multiples Comparison (EV/LTM EBITDA & NTM P/E)",
                    "MNST_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Nov 27, 2026).")
    add_chart_block(doc, "chart_34_peer_margin_vs_multiple_scatter.png",
                    "Figure 34 - Beverage Peers: Operating Margin vs. EV/EBITDA Valuation Scatter",
                    "MNST_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Nov 27, 2026).", width_in=5.6)

    add_heading_bar(doc, "9.4 Valuation Reconciliation, Football Field, Catalysts & Upside Risks", level=2)
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd. Base ($)"]
    val_rows_t = []
    for r in range(6, 13):
        val_rows_t.append([
            str(ws_val.cell(r, 1).value),
            fmt_px(ws_val.cell(r, 2).value),
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_px(ws_val.cell(r, 6).value),
        ])
    add_styled_table(doc, val_hdrs, val_rows_t, title="Table 7 - Blended 12-Month Target Price Reconciliation (Rounded Target: $37.50 | SELL)",
                     bold_rows={6}, highlight_rows={6},
                     source="MNST_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; Precedent M&A 0% weight cross-check only).", font_size=7.9)

    add_chart_block(doc, "chart_32_valuation_football_field.png",
                    "Figure 32 - Monster Beverage (MNST) Valuation Football Field",
                    "MNST_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; Current $42.59 vs. 12M Target $37.50).")
    add_chart_block(doc, "chart_33_scenario_implied_prices.png",
                    "Figure 33 - Scenario Implied Valuation Spectrum & Probability-Weighted Expected Value ($37.06)",
                    "MNST_Financial_Model_2026-11-28.xlsx (Valuation Summary & Scenarios tabs).", width_in=5.6)

    add_body_p(doc,
        "**Key Catalysts (Next 12 Months):** (1) Q4 2026 earnings (~Feb 25, 2027) providing the first volume/margin read on the Nov 1, 2026 U.S. price increase; (2) co-founder Rodney Sacks' scheduled employee retirement on Dec 31, 2026; (3) H1 2027 Circana scanner velocity for FLRT™ female wellness and Monster Ultra extensions vs. Alani Nu and Ghost; and (4) capital deployment cadence across MNST's $800M buyback authorization and $4.63B net cash pile.")
    add_body_p(doc,
        "**Primary Upside Risks to Our SELL Rating:** (1) Sustained >15% international compounding mirroring our Bull Case ($45.99 target, +8.0%); (2) a 100 bps decline in 10-year Treasury yields from 4.94% toward 3.94%, lifting Perpetuity DCF by +$6.90/share to $38.96; or (3) aluminum tariff rollback combined with a large debt-free tender offer ($3B–$4B) driving 4%–5% immediate EPS accretion.")

    # =========================================================================
    # SECTION 10: APPENDICES (MODEL SUMMARY, HYPERLINKED SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "10. APPENDICES: MODEL TABLES, DATA SOURCES & DISCLOSURES", level=1)

    add_heading_bar(doc, "Appendix A: Extended 11-Year Consolidated Financial Summary (FY2021A–FY2031E)", level=2)
    ext_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ext_hdrs = ["Metric ($M, ex. EPS)"] + [ws_is.cell(5, c).value.replace("FY20", "'") for c in ext_cols]
    ext_rows = [
        ["Net Sales"] + [f"{ws_is.cell(6, c).value:,.0f}" for c in ext_cols],
        ["Gross Profit"] + [f"{ws_is.cell(9, c).value:,.0f}" for c in ext_cols],
        ["Gross Margin %"] + [fmt_pct(ws_is.cell(10, c).value) for c in ext_cols],
        ["GAAP EBIT"] + [f"{ws_is.cell(13, c).value:,.0f}" for c in ext_cols],
        ["GAAP EBITDA"] + [f"{ws_is.cell(16, c).value:,.0f}" for c in ext_cols],
        ["GAAP Net Income"] + [f"{ws_is.cell(23, c).value:,.0f}" for c in ext_cols],
        ["Diluted EPS ($)"] + [f"{ws_is.cell(29, c).value:.2f}" for c in ext_cols],
        ["Levered FCF"] + [f"{ws_cf.cell(29, c).value:,.0f}" for c in ext_cols],
        ["Net Cash ($M)"] + [f"{ws_bs.cell(41, c).value:,.0f}" for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdrs, ext_rows, bold_rows={0, 4, 6, 7}, highlight_rows={6},
                     source="MNST_Financial_Model_2026-11-28.xlsx (all 11 annual periods; Balance Sheet check = 0 every year).", font_size=6.8)

    add_heading_bar(doc, "Appendix B: Data Sources & References (Primary Filings & Market Feeds)", level=2)
    sources = [
        ("MNST Q3 2026 Form 10-Q (period ended Sep 30, 2026; filed Nov 6, 2026)", "https://www.sec.gov/Archives/edgar/data/865752/000110465926123503/mnst-20260930x10q.htm"),
        ("MNST FY2025 Form 10-K (year ended Dec 31, 2025; filed Feb 27, 2026)", "https://www.sec.gov/Archives/edgar/data/865752/000110465926020831/mnst-20251231x10k.htm"),
        ("MNST 2026 Definitive Proxy Statement (Form DEF 14A; filed Mar 27, 2026)", "https://www.sec.gov/Archives/edgar/data/865752/000110465926035990/tm261427d1_def14a.htm"),
        ("MNST FY2023 Form 10-K (FY2021–FY2023 historical segment & BS verification; filed Feb 29, 2024)", "https://www.sec.gov/Archives/edgar/data/865752/000110465924029425/mnst-20231231x10k.htm"),
        ("MNST Form 8-K (Two-for-One Stock Split Announcement; filed Jul 8, 2026)", "https://www.sec.gov/Archives/edgar/data/865752/000110465926081842/tm2619964d1_8k.htm"),
        ("MNST Form 8-K (Q3 2026 Financial Results Release; filed Nov 5, 2026)", "https://www.sec.gov/Archives/edgar/data/865752/000110465926123387/tm2629095d1_8k.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000865752; accessed Nov 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000865752.json"),
        ("U.S. 10-Year Treasury Yield (4.94% as of Nov 27, 2026) — FRED DGS10", "https://fred.stlouisfed.org/series/dgs10"),
        ("Split-Adjusted Monthly Historical Price Series — Digrin (accessed Nov 28, 2026)", "https://www.digrin.com/stocks/detail/MNST/price"),
        ("MNST Market Quote, 52W Range & 5Y Beta (Nov 27, 2026) — StockAnalysis", "https://stockanalysis.com/stocks/mnst/"),
    ]
    for label, url in sources:
        ps = doc.add_paragraph()
        ps.paragraph_format.left_indent = Inches(0.2); ps.paragraph_format.space_after = Pt(2)
        rb = ps.add_run("• "); rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.font.color.rgb = RGB_NAVY
        add_hyperlink(ps, label, url)

    add_heading_bar(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=2)
    add_body_p(doc,
        "**DRAFT STATUS NOTICE:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions without independent human review.", size=8.5)
    add_body_p(doc,
        "**NOT INVESTMENT ADVICE:** This research draft is provided solely for internal informational and analytical review purposes. Nothing herein constitutes personalized investment advice, a recommendation, or a solicitation or offer to buy, sell, or hold any security. Past performance is not indicative of future results.", size=8.5)
    add_body_p(doc,
        "**DATA INTEGRITY & ASSUMPTION DISCLOSURE:** All historical financial statements, segment disclosures, share counts, and governance facts are sourced from primary SEC EDGAR filings cited in Appendix B (adjusted consistently for MNST's August 11, 2026 2-for-1 stock split). All forward financial projections, scenario parameters, WACC inputs, and target multiples represent illustrative analyst estimates tagged `[ASSUMPTION]` subject to verification. Any unavailable or unverified external metric is explicitly disclosed as `[UNSOURCED]`.", size=8.5)

    signoff_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Pending"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Draft Generation Date", "November 28, 2026", "Internal Draft v1.0"],
    ]
    add_styled_table(doc, ["Review Stage", "Assigned Reviewer", "Status"], signoff_rows, font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:,.1f} KB)")


if __name__ == "__main__":
    main()

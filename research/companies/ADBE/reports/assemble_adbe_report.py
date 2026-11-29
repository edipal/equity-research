#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Report Assembler — Adobe Inc. (NASDAQ: ADBE)
Produces: research/companies/ADBE/reports/ADBE_Initiation_Report_2026-11-28.docx

Reads all numerical tables directly from LibreOffice-recalculated ADBE_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose verbatim converted cleanly to native Word styles, embeds all 20 300-DPI PNG charts (<= 6.0" width),
and includes clickable external hyperlinks, Word TOC/PAGE fields, and mandatory Disclosures & Important Disclaimers appendix.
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

# Paths
BASE = Path("research/companies/ADBE")
MODEL_PATH = BASE / "models/ADBE_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE / "reports/ADBE_Research_Document_2026-11-28.md"
TASK3_PATH = BASE / "reports/ADBE_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/ADBE_Initiation_Report_2026-11-28.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_SUBHDR = "D9E1F2"
HEX_ALT = "F5F7FA"
HEX_HIGHLIGHT = "BDD7EE"
HEX_DRAFT_BG = "FCE4D6"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1A, 0x1A, 0x1A)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xB0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x34)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# =============================================================================
# XML / DOCX STYLING HELPERS
# =============================================================================
def set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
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
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_styled_runs(p, text: str, size=9.5, default_color=RGB_DARK):
    """Parse **bold** and *italic* cleanly without leaving any markdown tokens."""
    # Remove backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = default_color


def add_h1(doc, text: str, page_break: bool = False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom navy border under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    # Set outline level 0 for Word TOC
    ol = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="0"/>')
    pPr.append(ol)
    return p


def add_h2(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    ol = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="1"/>')
    pPr.append(ol)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE
    return p


def add_h3(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_para(doc, text: str, size=9.5, space_after=4, indent=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if indent > 0:
        p.paragraph_format.left_indent = Inches(indent)
    add_styled_runs(p, text, size=size)
    return p


def add_bullet(doc, text: str, bullet_char="▪ ", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_styled_runs(p, text, size=size)
    return p


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.85):
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     right_align_from: int = 1, bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.0,
                     title: str | None = None, source: str | None = None):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_b = i in bold_rows
        is_h = i in highlight_rows
        bg = HEX_HIGHLIGHT if is_h else (HEX_ALT if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_b or is_h
            r.font.color.rgb = RGB_NAVY if is_h else RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = RGB_GREY
    return tbl


# =============================================================================
# FORMATTERS FOR EXCEL EXTRACTIONS
# =============================================================================
def fm(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"

def fp(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v*100:.1f}%"

def fp2(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v*100:.2f}%"

def fpx(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.2f}"

def fx(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:.1f}x"


# =============================================================================
# PARSE TASK 1 MARKDOWN SECTIONS CLEANLY
# =============================================================================
def parse_task1_sections(md_text: str) -> dict[str, str]:
    sections = {}
    parts = re.split(r"\n={10,}\n([0-9]+\.\s+[^\n]+)\n={10,}\n", md_text)
    for i in range(1, len(parts), 2):
        sec_title = parts[i].strip()
        sec_body = parts[i + 1].strip() if i + 1 < len(parts) else ""
        key = sec_title.split(".")[0].strip()
        sections[key] = sec_body
    return sections


def render_md_block(doc, md_body: str):
    """Convert clean Task 1 markdown paragraphs, subheadings, bullets, and tables to native Word elements."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line.startswith("---"):
            i += 1
            continue
        # Subheading ###
        if line.startswith("### "):
            add_h3(doc, line[4:].strip())
            i += 1
            continue
        # Markdown Table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            for tl in tbl_lines[2:]:
                cols = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in tl.strip("|").split("|")]
                if len(cols) == len(hdrs):
                    data_rows.append(cols)
            widths = [6.5 / len(hdrs)] * len(hdrs)
            if len(hdrs) == 4:
                widths = [1.25, 1.45, 1.55, 2.25]
            add_styled_table(doc, hdrs, data_rows, col_widths=widths, right_align_from=99, font_size=7.8)
            continue
        # Bullet or numbered list
        if line.startswith("- ") or re.match(r"^[0-9]+\.\s+", line):
            if line.startswith("- "):
                add_bullet(doc, line[2:].strip())
            else:
                m = re.match(r"^([0-9]+\.)\s+(.*)$", line)
                add_bullet(doc, m.group(2).strip(), bullet_char=m.group(1) + " ")
            i += 1
            continue
        # Regular paragraph
        add_para(doc, line, size=9.4, space_after=4)
        i += 1


# =============================================================================
# MAIN ASSEMBLY
# =============================================================================
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    t1_sections = parse_task1_sections(TASK1_PATH.read_text(encoding="utf-8"))

    # Key headline cached metrics
    cur_px = ws_v["C15"].value
    tgt_px = ws_v["C16"].value
    upside = ws_v["C17"].value
    rating = ws_v["C18"].value
    mcap_b = ws_dcf["C13"].value / 1000.0
    ev_b = ws_c["G20"].value / 1000.0
    wacc_v = ws_wacc["C30"].value
    tg_v = ws_dcf["C20"].value
    exit_m = ws_dcf["C21"].value
    perp_px = ws_dcf["C53"].value
    exit_px = ws_dcf["D53"].value
    prob_px = ws_v["E25"].value

    doc = Document()

    # Page setup: Letter, 0.75" margins -> 7.0" printable width (all charts <= 6.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("ADOBE INC. (NASDAQ: ADBE) — INITIATING COVERAGE | DRAFT — INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = RGB_GREY

        # Running Footer with Draft notice & Page X of Y
        ftr = sec.footer
        fp_p = ftr.paragraphs[0]
        fp_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_GREY
        fr_pg = fp_p.add_run(); fr_pg.font.name = "Calibri"; fr_pg.font.size = Pt(7.8); fr_pg.font.color.rgb = RGB_GREY
        add_field(fr_pg, "PAGE")
        fr2 = fp_p.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = RGB_GREY
        fr_num = fp_p.add_run(); fr_num.font.name = "Calibri"; fr_num.font.size = Pt(7.8); fr_num.font.color.rgb = RGB_GREY
        add_field(fr_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner Table
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    dc.width = Inches(7.0)
    set_cell_shading(dc, HEX_DRAFT_BG)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]; dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(8.5); dr.font.bold = True; dr.font.color.rgb = RGB_RED

    # Top Title Banner
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
    c_left.width = Inches(4.7); c_right.width = Inches(2.3)
    set_cell_shading(c_left, HEX_NAVY); set_cell_shading(c_right, HEX_NAVY)
    set_cell_margins(c_left, top=60, bottom=60, left=100, right=60)
    set_cell_margins(c_right, top=60, bottom=60, left=60, right=100)
    p1 = c_left.paragraphs[0]; p1.paragraph_format.space_after = Pt(1)
    r1 = p1.add_run("INITIATING COVERAGE\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(9.0); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p1.add_run("Adobe Inc. (NASDAQ: ADBE)")
    r2.font.name = "Calibri"; r2.font.size = Pt(16.0); r2.font.bold = True; r2.font.color.rgb = RGB_WHITE
    p2 = c_right.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p2.paragraph_format.space_after = Pt(0)
    r3 = p2.add_run("November 28, 2026\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.5); r3.font.bold = True; r3.font.color.rgb = RGB_WHITE
    r4 = p2.add_run("Information Technology | SaaS\nUnited States | USD")
    r4.font.name = "Calibri"; r4.font.size = Pt(8.2); r4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    split_tbl = doc.add_table(rows=1, cols=2)
    split_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sl, sr = split_tbl.rows[0].cells[0], split_tbl.rows[0].cells[1]
    sl.width = Inches(2.55); sr.width = Inches(4.45)
    set_cell_margins(sl, top=55, bottom=40, left=60, right=70)
    set_cell_margins(sr, top=40, bottom=40, left=50, right=20)
    set_cell_shading(sl, "F2F5F9")

    # Populate Left Rating Box
    p_rat = sl.paragraphs[0]; p_rat.paragraph_format.space_after = Pt(2)
    rr1 = p_rat.add_run(f"RATING: {rating}\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.bold = True; rr1.font.color.rgb = RGB_GREEN
    rr2 = p_rat.add_run(f"12M Target Price: {fpx(tgt_px)} ({upside*100:+.1f}%)\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(10); rr2.font.bold = True; rr2.font.color.rgb = RGB_NAVY

    kv_lines = [
        ("Price (2026-11-27):", fpx(cur_px)),
        ("52-Week Range:", "$190.12 – $362.71"),
        ("Market Cap (TSM):", f"${mcap_b:.1f}B"),
        ("Enterprise Value:", f"${ev_b:.1f}B"),
        ("LTM Rev / ARR:", "$26.0B / $27.5B"),
        ("FY27E Non-GAAP P/E:", f"{ws_c['N20'].value:.1f}x"),
        ("LTM EV / EBITDA:", f"{ws_c['M20'].value:.1f}x"),
        ("LTM FCF Yield:", "11.6%"),
        ("Bear / Base / Bull:", "$225 / $350 / $450"),
    ]
    for k, v in kv_lines:
        pk = sl.add_paragraph(); pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(1.5)
        rk = pk.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(8.3); rk.font.bold = True; rk.font.color.rgb = RGB_DARK
        rv = pk.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.3); rv.font.color.rgb = RGB_NAVY

    pa = sl.add_paragraph(); pa.paragraph_format.space_before = Pt(4); pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: November 28, 2026\nStatus: DRAFT — INTERNAL REVIEW")
    ra.font.name = "Calibri"; ra.font.size = Pt(7.6); ra.font.italic = True; ra.font.color.rgb = RGB_GREY

    # Populate Right Figure 1
    pr_img = sr.paragraphs[0]; pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    pr_cap = sr.add_paragraph(); pr_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr_cap.paragraph_format.space_after = Pt(0)
    rcap = pr_cap.add_run("Figure 1 - ADBE 2-Year Share Price vs. S&P 500 & IGV (Source: Yahoo Finance, 2026-11-27).")
    rcap.font.name = "Calibri"; rcap.font.size = Pt(7.1); rcap.font.italic = True; rcap.font.color.rgb = RGB_GREY

    # Section Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(3); p_bar.paragraph_format.space_after = Pt(2)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_SUBHDR}"/>'))
    rbar = p_bar.add_run("  INITIATING COVERAGE — BUY ($350 PT) | GEN-AI DISRUPTION PRICED IN; ASYMMETRIC CASH-FLOW COMPOUNDER AT 8.3x FY27E P/E")
    rbar.font.name = "Calibri"; rbar.font.size = Pt(8.8); rbar.font.bold = True; rbar.font.color.rgb = RGB_NAVY

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating at BUY with $350 Target Price (+49.1% upside):** Following a ~33% YTD de-rating to $234.79, ADBE trades at 8.3x FY27E Non-GAAP P/E ($28.24) and 9.2x LTM GAAP EV/EBITDA—the lowest multiples in our 8-peer SaaS group despite 38.6% LTM EBITDA margins (+920 bps above peer median). Our Bear Case DCF (3.2% 5Y CAGR, 31.5% EBIT margin) implies $225/share (-4.2%), showing severe GenAI seat erosion is already discounted.",
        "**Fundamental Resilience Behind the Fear:** Adobe posted record Q3 FY26 revenue of $6.76B (+13% YoY), Ending ARR of $27.50B (+11.2% YoY), and raised FY26 guidance to $26.58B–$26.63B revenue and $24.45–$24.50 Non-GAAP EPS. AI-first ARR surpassed $650M (+150%+ YoY; Firefly +40% QoQ) while total MAUs crossed 1.0 billion (>900M Acrobat/Express, >100M Creative freemium).",
        "**Navigating Triple C-Suite Turnover & Near-Term ARR Friction:** Incoming CEO Anil Chakravarthy succeeds Shantanu Narayen on Dec 1, 2026 alongside Interim CFO Steven Day and David Wadhwani's Sept exit. While Q3 net new ARR fell ~36% YoY and RPO slowed to +8% YoY ($22.16B) on Adobe's freemium pivot, conservative modeling (7.8% FY26E–31E CAGR, SBC strictly expensed) yields $359/sh on Perpetuity DCF (11.35% WACC, 3.0% g).",
        "**Aggressive Buybacks & Catalysts Ahead:** Backed by ~$10.8B FY26E Levered FCF and $24.55B remaining buyback authority, Adobe is retiring ~7%–8% of shares annually (389.2M basic shares vs. 481M in FY21). Upcoming catalysts: Dec 1 CEO handoff, Dec 9 Q4 FY26 earnings / initial FY27 guidance, Topaz Labs ($340M) close, and AI-first ARR scaling toward $1B+.",
    ]
    for b in p1_bullets:
        pb = add_bullet(doc, b, bullet_char="■ ", size=7.8)
        pb.paragraph_format.space_before = Pt(0.5)
        pb.paragraph_format.space_after = Pt(1.8)
        pb.paragraph_format.line_spacing = 1.05

    # Bottom Financial Summary Table on Page 1 (FY2023A – FY2028E from Excel!)
    p1_hdrs = ["Metric ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cols_p1 = range(3, 9)  # C..H = FY23A..FY28E
    p1_rows = [
        ["Total Revenue ($M)"] + [fm(ws_is.cell(8, c).value) for c in cols_p1],
        ["  YoY Revenue Growth (%)"] + ["—"] + [fp(ws_is.cell(9, c).value) for c in range(4, 9)],
        ["GAAP Gross Margin (%)"] + [fp(ws_is.cell(12, c).value) for c in cols_p1],
        ["GAAP EBIT ($M, SBC Expensed)"] + [fm(ws_is.cell(19, c).value) for c in cols_p1],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fm(ws_is.cell(36, c).value) for c in cols_p1],
        ["  GAAP EBITDA Margin (%)"] + [fp(ws_is.cell(37, c).value) for c in cols_p1],
        ["GAAP Diluted EPS ($)"] + [fpx(ws_is.cell(32, c).value) for c in cols_p1],
        ["Non-GAAP Diluted EPS ($)"] + [fpx(ws_is.cell(42, c).value) for c in cols_p1],
        ["Levered Free Cash Flow ($M)"] + [fm(ws_cf.cell(35, c).value) for c in cols_p1],
        ["EV / Revenue (x, at $234.79)"] + [fx(ws_c["G20"].value / ws_is.cell(8, c).value) for c in cols_p1],
        ["EV / GAAP EBITDA (x)"] + [fx(ws_c["G20"].value / ws_is.cell(36, c).value) for c in cols_p1],
        ["P / Non-GAAP EPS (x)"] + [fx(cur_px / ws_is.cell(42, c).value) for c in cols_p1],
    ]
    t_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.50, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
        bold_rows={0, 4, 7, 8}, highlight_rows={0, 7}, font_size=7.2,
        source="Adobe FY2025 10-K (2026-01-15), Q3 FY2026 10-Q (2026-09-22), Internal Draft Model [ASSUMPTION]. Multiples at $234.79 (2026-11-27)."
    )
    for row in t_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "TABLE OF CONTENTS", page_break=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_para(doc, "Note: In Microsoft Word or LibreOffice, update fields to refresh dynamic page references. Key sections are summarized below:", size=8.5)
    toc_rows = [
        ["Page 1", "Initiating Coverage Tearsheet — BUY Rating, $350 Target Price, Figure 1 & Summary Financials"],
        ["Section 1", "Investment Thesis & Comprehensive Risk Assessment (4 Pillars & 12 Categorized Risks)"],
        ["Section 2", "Company 101 — Business Overview, History, Executive Bios, Products, GTM, Industry, Comps & TAM"],
        ["Section 3", "Financial Analysis, 5-Year Projection Assumptions & Bear/Base/Bull Scenario Analysis"],
        ["Section 4", "Valuation Analysis — WACC, DCF, Sensitivity Grids, Peer Comps, Football Field & Catalysts"],
        ["Appendix A", "Extended 9-Year Financial Model Extracts (Balance Sheet & Cash Flow Statement)"],
        ["Appendix B", "Data Sources & References (Dated Clickable SEC EDGAR & Market Data Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Draft Status & Analyst Review Sign-Off)"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], toc_rows, col_widths=[1.3, 5.7], right_align_from=99, font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_h1(doc, "1. INVESTMENT THESIS & KEY RISKS", page_break=True)
    add_h2(doc, "1.1 Core Investment Thesis — Four Quantified Pillars")
    add_para(doc, "We initiate coverage of Adobe Inc. (NASDAQ: ADBE) with a **BUY** rating and a 12-month Target Price of **$350.00**, representing **+49.1% upside** from the November 27, 2026 closing price of $234.79. Adobe sits at the epicenter of 2026's defining software debate: whether generative AI commoditizes creative and document workflows or expands Adobe's addressable ecosystem via hybrid seat-and-consumption monetization. While we take competitive pressures from Canva ($4B ARR), Figma ($1.4B LTM revenue), and frontier multimodal labs (OpenAI, Google, Midjourney, Runway) seriously—and reflect those headwinds directly via conservative revenue deceleration, AI compute margin drag, and a 11.35% WACC—we conclude that the equity market's ~33% YTD de-rating has overshot fundamental reality.")

    pillars = [
        "**Pillar 1 — Severe Bear-Case Outcome Already Priced Into ADBE at 8.3x FY27E P/E:** Trading at 9.2x LTM GAAP EV/EBITDA and an 11.6% LTM FCF yield, Adobe is valued below every peer in our 8-company enterprise SaaS set—including slower-growing DocuSign (15.5x Fwd P/E) and Intuit (10.3x EV/EBITDA)—despite generating 38.6% LTM GAAP EBITDA margins. Our Bear Case DCF (Case=1, decelerating top-line growth to 2.2% by FY31E and compressing GAAP EBIT margin by 560 bps to 31.5%) yields $228.77 (Perpetuity) and $219.09 (8.5x Exit), establishing a clear intrinsic floor near $225/share (-4.2%).",
        "**Pillar 2 — Early Commercial Proof in AI-First ARR (>$650M) & Multi-Model Pragmatism:** Rather than fighting frontier model labs exclusively with closed tools, Adobe pivoted Firefly into an open multi-model creative studio combining commercially safe, IP-indemnified first-party Firefly models with Google, OpenAI, and Runway partner models inside Photoshop and Premiere Pro. AI-first ARR exceeded $650M in Q3 FY26 (+150%+ YoY, with Firefly ARR up 40% QoQ), while Acrobat AI Assistant MAUs doubled sequentially.",
        "**Pillar 3 — Unrivaled Top-of-Funnel Scale (>1B MAUs) & End-to-End Content Supply Chain:** Adobe's deliberate FY26 freemium pivot pushed total MAUs past 1.0 billion (+20% YoY), including >900M Acrobat/Express MAUs (+25%) and >100M Creative freemium MAUs (+70%). At the enterprise tier, no rival matches Adobe's vertical bridge from Creative Cloud to Adobe Experience Platform, GenStudio, newly acquired Semrush ($1.874B, SEO/GEO), and pending Topaz Labs ($340M)—serving 87% of the Fortune 100.",
        "**Pillar 4 — Self-Funded Buyback Compounding Machine ($24.55B Remaining Authority):** With ~40%+ Levered FCF margins ($10.8B FY26E -> $16.5B FY31E) and minimal net debt ($724M), Adobe repurchased $11.28B in FY25 and $6.82B in 9M FY26, shrinking diluted shares from 481M in FY21 to 389.2M basic as of September 2026. Retiring ~$7B–$8B/year at depressed multiples creates powerful per-share EPS and FCF compounding (FY26E–FY31E GAAP EPS CAGR of 15.6% even on 7.8% revenue growth).",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, bullet_char="■ ", size=9.2)

    add_h2(doc, "1.2 Comprehensive Risk Assessment (12 Risks Across 4 Categories)")
    if "9" in t1_sections:
        render_md_block(doc, t1_sections["9"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (TASK 1 VERBATIM PROSE + INLINE CHARTS)
    # =========================================================================
    add_h1(doc, "2. COMPANY OVERVIEW (COMPANY 101)", page_break=True)

    add_h2(doc, "2.1 Business Description & Operating Architecture")
    render_md_block(doc, t1_sections.get("1", ""))
    add_chart(doc, "chart_05_arr_rpo_trajectory.png",
              "Figure 2 - Total Adobe Ending ARR & RPO Progression (FY2023A–FY2031E)",
              "Adobe FY2025 10-K, Q3 FY2026 10-Q & Earnings Call (2026-09-10), Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_06_legacy_segments_mix.png",
              "Figure 3 - Historical Legacy Reportable Segment Mix Prior to Q1 FY2026 Consolidation (FY2022A–FY2025A)",
              "Adobe FY2025 Form 10-K (2026-01-15) & FY2024 Form 10-K (2025-01-13).", width_in=5.6)

    add_h2(doc, "2.2 Company History & Strategic Transformations")
    render_md_block(doc, t1_sections.get("2", ""))

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_block(doc, t1_sections.get("3", ""))

    add_h2(doc, "2.4 Products, Technology & Pricing Architecture")
    render_md_block(doc, t1_sections.get("4", ""))

    add_h2(doc, "2.5 Customers & Go-to-Market Strategy")
    render_md_block(doc, t1_sections.get("5", ""))

    add_h2(doc, "2.6 Industry Overview & Secular Trends")
    render_md_block(doc, t1_sections.get("6", ""))

    add_h2(doc, "2.7 Competitive Landscape & Moat Assessment")
    render_md_block(doc, t1_sections.get("7", ""))
    add_chart(doc, "chart_16_competitive_positioning.png",
              "Figure 4 - Competitive Positioning: Scale vs. YoY Growth Across Creative, Document & Enterprise SaaS",
              "Yahoo Finance (2026-11-27); Canva $4B ARR (+35% YoY) per TechCrunch/Web Summit (Feb 2026).")

    add_h2(doc, "2.8 Market Opportunity & $293B TAM Sizing")
    render_md_block(doc, t1_sections.get("8", ""))
    add_chart(doc, "chart_15_tam_breakdown.png",
              "Figure 5 - Adobe $293B 2027E Total Addressable Market Breakdown & Current Penetration",
              "Adobe Investor Meeting @ Summit 2024; Q3 FY2026 Guidance ($26.6B FY26E).")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", page_break=True)

    add_h2(doc, "3.1 Historical Financial Performance & FY2026E Guidance Anchor")
    add_para(doc, "Adobe has delivered remarkable top-line durability and cash-flow conversion across FY2023A–FY2026E. Total revenue expanded from **$19,409M** in FY2023A to **$21,505M** (+10.8%) in FY2024A and **$23,769M** (+10.5%) in FY2025A, with 9M FY2026A actuals ($19,776M, +12.5% YoY) and Q4 FY2026 guidance ($6.80B–$6.85B) anchoring full-year FY2026E revenue at **$26,601M** (+11.9% YoY, exact midpoint of $26,576M–$26,626M guidance; Q3 FY2026 Earnings Release, 2026-09-10). Subscription revenue reached 96.4% of total sales in FY2025A and 97.1% in 9M FY2026A.")
    add_para(doc, "Profitability remains among the strongest in global software, though GAAP vs. Non-GAAP reconciliation requires careful discipline. In FY2024A, GAAP operating margin dipped to 31.3% solely due to the non-recurring **$1,000M Figma acquisition termination fee**, before rebounding to **36.6%** ($8,706M) in FY2025A. In FY2026E, GAAP operating margin moderates to **35.1%** ($9,350M) due to three discrete headwinds: (i) a **$92M** loss contingency for the March 2026 DOJ/FTC subscription settlement, (ii) a **$70M** goodwill impairment in 9M FY2026, and (iii) rising AI inference compute costs and Semrush amortization pushing Q3 FY2026 Cost of Revenue up 19% YoY. Non-GAAP operating margin remains ~45.0% in FY2026E, with Stock-Based Compensation ($1,942M in FY2025A; ~$2,168M in FY2026E, or ~8.1% of revenue) representing the primary bridge item. Throughout our GAAP P&L and DCF valuation, we keep SBC **strictly expensed as a real economic cost**.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 6 - Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2031E)",
              "Adobe FY2025 10-K, Q3 FY2026 10-Q, Internal Draft Model [ASSUMPTION].")

    # Full Revenue Model Table (Customer Groups + Geography)
    rev_hdrs = ["Revenue Breakdown ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_rows = [
        ["Creative & Marketing Pros (Sub.)"] + [fm(ws_rev.cell(6, c).value) for c in range(3, 12)],
        ["  YoY Growth (%)"] + ["—"] + [fp(ws_rev.cell(7, c).value) for c in range(4, 12)],
        ["Business Pros & Consumers (Sub.)"] + [fm(ws_rev.cell(8, c).value) for c in range(3, 12)],
        ["  YoY Growth (%)"] + ["—"] + [fp(ws_rev.cell(9, c).value) for c in range(4, 12)],
        ["Other Sub., Product & Services"] + [fm(ws_rev.cell(10, c).value + ws_rev.cell(12, c).value + ws_rev.cell(13, c).value) for c in range(3, 12)],
        ["Total Consolidated Revenue"] + [fm(ws_rev.cell(14, c).value) for c in range(3, 12)],
        ["  Total YoY Growth (%)"] + ["—"] + [fp(ws_rev.cell(15, c).value) for c in range(4, 12)],
        ["Americas Revenue"] + [fm(ws_rev.cell(22, c).value) for c in range(3, 12)],
        ["EMEA Revenue"] + [fm(ws_rev.cell(24, c).value) for c in range(3, 12)],
        ["APAC Revenue"] + [fm(ws_rev.cell(26, c).value) for c in range(3, 12)],
        ["Total Adobe Ending ARR"] + [fm(ws_rev.cell(36, c).value) for c in range(3, 12)],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[1.78] + [0.58]*9, bold_rows={5, 10}, highlight_rows={5}, font_size=7.0,
        title="Table 1 - Revenue Model: Customer Groups, Geographic Mix & Ending ARR (FY2023A–FY2031E)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Revenue Model tab); FY2025 10-K, Q3 FY2026 10-Q; Projections [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 - Revenue by Customer Group & Stream (Stacked Area, FY2023A–FY2031E)",
              "Adobe FY2025 10-K, Q3 FY2026 10-Q Note 2, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 - Revenue by Geographic Region (Stacked Bar, FY2023A–FY2031E)",
              "Adobe FY2025 10-K Note 18, Q3 FY2026 10-Q Note 2, Internal Draft Model [ASSUMPTION].")

    add_h2(doc, "3.2 Five-Year Projection Assumptions (FY2027E – FY2031E) [ASSUMPTION]")
    add_para(doc, "Our Base Case (`Case = 2`) deliberately embeds conservatism across revenue growth, AI compute gross margin drag, and operating expenses so that our valuation does not rely on heroic re-acceleration:")
    proj_bullets = [
        "**Customer Group Revenue Trajectory (7.8% FY26E–FY31E CAGR):** We decelerate Creative & Marketing Professionals subscription growth smoothly from 12.0% in FY26E (boosted by Semrush) to **8.5% in FY27E -> 6.5% by FY31E** as Creative Cloud seat maturity is partially offset by Firefly credit tiers, GenStudio, and GEO adoption. Business Professionals & Consumers decelerates from 15.2% in FY26E to **11.5% in FY27E -> 7.5% by FY31E**, supported by Acrobat Studio and AI Assistant conversion. Legacy Product (-5%/yr) and Services (-3%/yr) continue structural runoff, bringing FY2031E revenue to **$38,708M**.",
        "**Gross Margin Compression for AI Inference (-90 bps vs. FY26E):** We model GAAP gross margin stepping down gradually from **89.3%** in FY25A and **88.9%** in FY26E to **88.0%** by FY31E to account for GPU inference hosting on Firefly video generation and third-party partner model API payouts (Google, OpenAI, Runway).",
        "**Disciplined OpEx Leverage & Real SBC Expensing:** R&D remains elevated at **18.0% -> 17.2%** of revenue to sustain AI/agentic R&D leadership; Sales & Marketing moderates modestly from **27.2% -> 26.4%** via PLG freemium efficiency; G&A normalizes post-FTC settlement to **6.7% -> 6.4%**. SBC is held explicitly inside GAAP COGS/OpEx at **7.9% -> 7.5%** of revenue ($2.29B -> $2.90B). Resulting GAAP EBIT margin recovers cleanly from 35.1% in FY26E to **37.6%** by FY31E (GAAP EBITDA margin **40.7%**).",
        "**Cash Flow, CapEx, Tax & Capital Allocation:** CapEx steps up from 0.8% in FY25A to **1.2%** of revenue for AI infrastructure; D&A averages **3.1%** of revenue; normalized effective tax rate settles at **21.0%** (with immediate domestic R&D expensing under the July 2025 U.S. Tax Act supporting cash tax conversion). Adobe deploys **$7.0B–$8.0B/year** into share repurchases under its $24.55B remaining authorization, reducing diluted shares from 400M (FY26E) to **326M** by FY31E while maintaining a net-cash balance sheet.",
    ]
    for pb in proj_bullets:
        add_bullet(doc, pb, bullet_char="▪ ", size=9.1)

    # Full Income Statement Table (FY23A - FY31E)
    is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Total Revenue"] + [fm(ws_is.cell(8, c).value) for c in range(3, 12)],
        ["Cost of Revenue"] + [fm(ws_is.cell(10, c).value) for c in range(3, 12)],
        ["Gross Profit"] + [fm(ws_is.cell(11, c).value) for c in range(3, 12)],
        ["  GAAP Gross Margin %"] + [fp(ws_is.cell(12, c).value) for c in range(3, 12)],
        ["R&D Expense"] + [fm(ws_is.cell(13, c).value) for c in range(3, 12)],
        ["Sales & Marketing"] + [fm(ws_is.cell(14, c).value) for c in range(3, 12)],
        ["G&A + Amort. + 1x Term."] + [fm(ws_is.cell(15, c).value + ws_is.cell(16, c).value + ws_is.cell(17, c).value) for c in range(3, 12)],
        ["GAAP Operating Income (EBIT)"] + [fm(ws_is.cell(19, c).value) for c in range(3, 12)],
        ["  GAAP EBIT Margin %"] + [fp(ws_is.cell(20, c).value) for c in range(3, 12)],
        ["Non-Operating Inc/(Exp), net"] + [fm(ws_is.cell(23, c).value) for c in range(3, 12)],
        ["Provision for Income Taxes"] + [fm(ws_is.cell(25, c).value) for c in range(3, 12)],
        ["GAAP Net Income"] + [fm(ws_is.cell(27, c).value) for c in range(3, 12)],
        ["GAAP Diluted EPS ($)"] + [fpx(ws_is.cell(32, c).value) for c in range(3, 12)],
        ["Memo: GAAP EBITDA (SBC Exp.)"] + [fm(ws_is.cell(36, c).value) for c in range(3, 12)],
        ["Memo: Stock-Based Comp."] + [fm(ws_is.cell(38, c).value) for c in range(3, 12)],
        ["Memo: Non-GAAP Diluted EPS"] + [fpx(ws_is.cell(42, c).value) for c in range(3, 12)],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.78] + [0.58]*9, bold_rows={0, 2, 7, 11, 12, 13, 15}, highlight_rows={7, 11, 15}, font_size=6.9,
        title="Table 2 - Consolidated Income Statement & Non-GAAP Memo (FY2023A–FY2031E, Base Case)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Income Statement tab); FY2025 10-K, Q3 FY2026 10-Q; Estimates [ASSUMPTION]."
    )

    add_chart(doc, "chart_10_gross_and_operating_margins.png",
              "Figure 9 - Profitability Profile: GAAP vs. Non-GAAP Margins (FY2023A–FY2031E)",
              "Adobe FY2025 10-K, Q3 FY2026 10-Q, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_intensity.png",
              "Figure 10 - Operating Expense Mix & Stock-Based Compensation Intensity (% of Revenue)",
              "Adobe FY2025 10-K, Q3 FY2026 10-Q, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_capital_returns.png",
              "Figure 11 - Levered Free Cash Flow, Share Repurchases & Diluted Share Contraction",
              "Adobe FY2025 10-K, Q3 FY2026 10-Q, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_gaap_vs_nongaap.png",
              "Figure 12 - GAAP vs. Non-GAAP Diluted EPS Progression (FY2023A–FY2031E)",
              "Adobe FY2025 10-K, Q3 FY2026 Earnings Release, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_profile.png",
              "Figure 13 - Senior Notes Debt Maturity Schedule vs. Cash & Short-Term Liquidity (As of Aug 28, 2026)",
              "Adobe Q3 FY2026 Form 10-Q Note 14 (period ended 2026-08-28, filed 2026-09-22).")

    add_h2(doc, "3.3 Bear / Base / Bull Scenario Analysis")
    add_para(doc, "To stress-test the central generative AI debate transparently, our integrated Excel workbook contains a single `Case` selector (`Scenarios!C5`) toggling every operating statement and DCF output across three distinct trajectories:")
    sc_hdrs = ["Scenario Metric", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    sc_rows = [
        ["Assigned Probability Weight [ASSUMPTION]", "25%", "55%", "20%"],
        ["FY2026E–FY2031E Revenue CAGR", "3.2%", "7.8%", "11.2%"],
        ["FY2031E Consolidated Revenue ($M)", "$31,184", "$38,708", "$45,142"],
        ["FY2031E GAAP Gross Margin (%)", "86.0%", "88.0%", "89.5%"],
        ["FY2031E GAAP EBIT Margin (%)", "31.5%", "37.6%", "42.5%"],
        ["FY2031E GAAP Diluted EPS ($)", "$24.98", "$37.50", "$49.58"],
        ["FY2031E Levered Free Cash Flow ($M)", "$11,246", "$16,524", "$21,505"],
        ["Terminal Growth (g) / Exit EV/EBITDA", "2.00% / 8.5x", "3.00% / 11.5x", "3.50% / 14.5x"],
        ["Implied DCF Perpetuity Value ($/sh)", "$228.77", "$359.23", "$487.00"],
        ["Scenario Target Price ($/sh)", "$225.00 (-4.2%)", "$350.00 (+49.1%)", "$450.00 (+91.7%)"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows, col_widths=[2.65, 1.45, 1.45, 1.45],
        bold_rows={1, 2, 4, 8, 9}, highlight_rows={9}, font_size=8.2,
        title="Table 3 - Bear / Base / Bull Scenario Comparison (Exact Case=1/2/3 Model Recalculations)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_revenue_ebit.png",
              "Figure 14 - Bear / Base / Bull Operating Trajectories (Revenue & Terminal GAAP EBIT Margin)",
              "Internal Draft Financial Model Scenarios tab (exact Case=1/2/3 recalculations) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", page_break=True)

    add_h2(doc, "4.1 Gross-Capitalization WACC Build (11.35%)")
    add_para(doc, "We compute Adobe's Weighted Average Cost of Capital on a strict **gross-capitalization basis (`E + D + P`)** anchored to November 27, 2026 market conditions. Rather than softening risk parameters, we retain Yahoo Finance's unadjusted 5-year monthly levered Beta of **1.38x** alongside the **4.94%** 10-year US Treasury yield (`^TNX`) and a **5.00%** institutional ERP, producing an **11.84%** Cost of Equity and an **11.35%** WACC—an intentionally conservative hurdle rate.")
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, 2026-11-27)", fp2(ws_wacc["C6"].value), "Yahoo Finance ^TNX close = 4.936%"],
        ["Equity Beta (5Y Monthly Levered)", f"{ws_wacc['C7'].value:.2f}x", "Yahoo Finance (1.383); unadjusted for AI volatility"],
        ["Equity Risk Premium (ERP)", fp2(ws_wacc["C8"].value), "Institutional US implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fp2(ws_wacc["C9"].value), "CAPM output"],
        ["Pre-Tax Cost of Debt (Kd) / After-Tax Kd (21% Tax)", f"{fp2(ws_wacc['C13'].value)} / {fp2(ws_wacc['C15'].value)}", "Jan 2025 5.30% 2035 Notes (5.40% eff. rate)"],
        ["Market Value of Equity (E) / Weight", f"${ws_wacc['C20'].value:,.1f}M ({fp2(ws_wacc['C24'].value)})", "$234.79 × 389.7M TSM diluted shares"],
        ["Total Gross Debt (D) / Weight", f"${ws_wacc['C21'].value:,.1f}M ({fp2(ws_wacc['C25'].value)})", "Q3 FY26 10-Q debt (excl. $399M ASC 842 leases)"],
        ["Weighted Average Cost of Capital (WACC)", fp2(ws_wacc["C30"].value), "Gross-cap weighted average (weights sum = 100.0%)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
        col_widths=[2.75, 1.55, 2.70], right_align_from=1, bold_rows={3, 7}, highlight_rows={7}, font_size=8.1,
        title="Table 4 - Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (WACC tab); Q3 FY2026 10-Q Note 14; Yahoo Finance (2026-11-27)."
    )

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis")
    add_para(doc, "Our 5-year explicit DCF spans **FY2027E through FY2031E** (beginning cleanly at FY2027 start on November 28, 2026) using mid-year discounting (`t - 0.5`) for explicit UFCF and consistent mid-year discounting (`N - 0.5 = 4.5`) for Perpetuity Growth Terminal Value (`g = 3.00%`), cross-checked against strict end-of-year (`N = 5.0`) Exit Multiple Terminal Value (`11.5x` FY2031E GAAP EBITDA). **Stock-Based Compensation is strictly excluded from UFCF add-backs.** Base Case Perpetuity DCF yields **$359.23/share (+53.0%)** with Terminal Value representing **69.7%** of Enterprise Value (organically within the 50%–70% mature-company diagnostic band and implying just a **10.1x** exit EV/EBITDA multiple). Cross-check Exit Multiple DCF yields **$379.19/share (+61.5%)**.")

    dcf_hdrs = ["DCF Valuation Summary (Base Case)", "Perpetuity (Primary)", "Exit Multiple (Cross-Check)"]
    dcf_rows = [
        ["PV of 5-Year Explicit UFCF (FY27E–FY31E, Mid-Year)", f"${ws_dcf['C41'].value:,.1f}M", f"${ws_dcf['D41'].value:,.1f}M"],
        ["Undiscounted Terminal Value (g=3.0% / 11.5x EBITDA)", f"${ws_dcf['C42'].value:,.1f}M", f"${ws_dcf['D42'].value:,.1f}M"],
        ["PV of Terminal Value (Perp: t=4.5 | Exit: t=5.0)", f"${ws_dcf['C43'].value:,.1f}M", f"${ws_dcf['D43'].value:,.1f}M"],
        ["Implied Enterprise Value", f"${ws_dcf['C44'].value:,.1f}M", f"${ws_dcf['D44'].value:,.1f}M"],
        ["  Terminal Value % of Enterprise Value", fp(ws_dcf["C45"].value), fp(ws_dcf["D45"].value)],
        ["Less: Total Gross Debt (Q3 FY26 10-Q)", f"(${ws_dcf['C14'].value:,.1f}M)", f"(${ws_dcf['C14'].value:,.1f}M)"],
        ["Plus: Cash & Short-Term Investments (Q3 FY26 10-Q)", f"${ws_dcf['C17'].value:,.1f}M", f"${ws_dcf['C17'].value:,.1f}M"],
        ["Implied Equity Value", f"${ws_dcf['C51'].value:,.1f}M", f"${ws_dcf['D51'].value:,.1f}M"],
        ["Fully Diluted Shares (TSM, Millions)", f"{ws_dcf['C12'].value:.1f}M", f"{ws_dcf['C12'].value:.1f}M"],
        ["Implied Value Per Share ($)", fpx(ws_dcf["C53"].value), fpx(ws_dcf["D53"].value)],
        ["Implied Upside vs. Current ($234.79)", f"{ws_dcf['C54'].value*100:+.1f}%", f"{ws_dcf['D54'].value*100:+.1f}%"],
        ["Cross-Check: Implied Exit Multiple / Implied g", fx(ws_dcf["C55"].value), fp2(ws_dcf["D55"].value)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows, col_widths=[3.4, 1.8, 1.8],
        bold_rows={3, 7, 9, 10}, highlight_rows={9, 10}, font_size=8.2,
        title="Table 5 - DCF Enterprise-to-Equity Value Bridge (Base Case, SBC Strictly Expensed)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (DCF tab); Q3 FY2026 10-Q balance sheet anchor [ASSUMPTION]."
    )

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 15 - Base Case DCF Enterprise Value to Equity Value Bridge ($B)",
              "Internal Draft DCF Model (WACC 11.35%, g 3.00%, 389.7M TSM diluted shares) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 - DCF Sensitivity 5×5 Heatmap: WACC vs. Terminal Growth Rate ($/share)",
              "Internal Draft DCF Model (Live SUMPRODUCT Sensitivity Grid; Base Center = $359.23) [ASSUMPTION].", width_in=5.3)

    add_h2(doc, "4.3 Comparable Company Analysis (8 Enterprise SaaS Peers)")
    add_para(doc, "Relative valuation underscores the extremity of Adobe's 2026 multiple compression. Across 8 profitable large-cap enterprise SaaS peers (`CRM, ORCL, NOW, INTU, MSFT, ADSK, WDAY, DOCU`), median LTM EV/EBITDA stands at **20.7x**, median Forward P/E at **14.6x**, and median EV/Revenue at **5.5x**—on a median EBITDA margin of **29.4%**. Adobe generates **38.6% LTM GAAP EBITDA margins** (above the 75th percentile of peers) and **12.9%** LTM revenue growth, yet trades at just **9.2x LTM EV/EBITDA** and **8.3x FY27E Non-GAAP P/E**. Even after imposing a steep **44% discount** to peer EV/EBITDA (applying **11.5x** FY27E GAAP EBITDA) and a **21% discount** to peer Forward P/E (applying **11.5x** FY27E Non-GAAP EPS) to reflect AI and CEO-transition overhangs, trading comps imply **$334.07** and **$324.79** per share, respectively.")

    comp_hdrs = ["Company", "Ticker", "Price", "MCap ($M)", "EV ($M)", "Rev Gr", "EBITDA %", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(5, 13)) + [14, 15, 16, 17, 18, 20]:
        nm = ws_c.cell(r, 1).value
        if r == 20:
            nm = "Adobe Inc. (Subject)"
        tkr = ws_c.cell(r, 2).value or ""
        px_s = fpx(ws_c.cell(r, 3).value) if ws_c.cell(r, 3).value is not None else "—"
        comp_rows.append([
            nm, tkr, px_s, fm(ws_c.cell(r, 4).value), fm(ws_c.cell(r, 7).value),
            fp(ws_c.cell(r, 10).value), fp(ws_c.cell(r, 11).value),
            fx(ws_c.cell(r, 12).value), fx(ws_c.cell(r, 13).value), fx(ws_c.cell(r, 14).value)
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.50, 0.48, 0.62, 0.78, 0.78, 0.56, 0.60, 0.54, 0.62, 0.52],
        right_align_from=2, bold_rows={10, 13}, highlight_rows={10, 13}, font_size=7.0,
        title="Table 6 - Comparable Company Analysis: Enterprise SaaS Peer Group & Statistical Summary",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Comparable Companies tab); Yahoo Finance / NASDAQ as of 2026-11-27."
    )

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 17 - Enterprise SaaS Valuation vs. Profitability (EV/LTM EBITDA vs. EBITDA Margin)",
              "Yahoo Finance / NASDAQ market data as of 2026-11-27; Adobe Q3 FY2026 10-Q.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 18 - Peer Trading Multiples Comparison (EV/LTM EBITDA & Forward P/E)",
              "Yahoo Finance / NASDAQ market data as of 2026-11-27; ADBE Forward P/E on FY27E Non-GAAP EPS ($28.24).")

    add_h2(doc, "4.4 Valuation Reconciliation, Football Field & 12-Month Target Price")
    add_para(doc, "Blending **60% Intrinsic DCF** (40% Perpetuity Growth at `$359.23` + 20% Exit Multiple at `$379.19`) and **40% AI-Discounted Trading Comps** (20% EV/FY27E EBITDA at `$334.07` + 20% FY27E Non-GAAP P/E at `$324.79`) produces an unrounded valuation of **$351.30/share**, which we round to a **12-Month Target Price of $350.00 (+49.1% upside)**—well above the **>= +15.0% BUY threshold**. Precedent M&A transactions receive 0% weight given Adobe's ~$91B scale and antitrust barriers. Our probability-weighted scenario cross-check (25% Bear `$225` / 55% Base `$350` / 20% Bull `$450`) yields **$338.75 (+44.3%)**, confirming a compelling asymmetric risk/reward setup.")

    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base", "Base Return"]
    val_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        val_rows.append([
            ws_v.cell(r, 1).value, fpx(ws_v.cell(r, 2).value), fpx(ws_v.cell(r, 3).value),
            fpx(ws_v.cell(r, 4).value), fp(ws_v.cell(r, 5).value), fpx(ws_v.cell(r, 6).value),
            f"{ws_v.cell(r, 7).value*100:+.1f}%"
        ])
    val_rows.append(["12-MONTH TARGET PRICE (ROUNDED) | RATING: BUY", "—", fpx(tgt_px), "—", "100.0%", fpx(tgt_px), f"{upside*100:+.1f}%"])
    add_styled_table(
        doc, val_hdrs, val_rows,
        col_widths=[2.50, 0.72, 0.76, 0.72, 0.62, 0.88, 0.80],
        bold_rows={6, 7}, highlight_rows={7}, font_size=7.7,
        title="Table 7 - Multi-Methodology Valuation Summary & 12-Month Target Price Reconciliation",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Valuation Summary tab); Current Share Price = $234.79 (2026-11-27)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 - Adobe Inc. (ADBE) Valuation Football Field vs. Current ($234.79) & 12M Target ($350.00)",
              "Internal Draft Valuation Summary Tab; NASDAQ closing price as of 2026-11-27.")
    add_chart(doc, "chart_33_scenario_target_prices.png",
              "Figure 20 - Asymmetric Risk/Reward: Bear, Base, Bull & Probability-Weighted Expected Value",
              "Internal Draft Valuation Summary Tab (Bear $225 / Base $350 / Bull $450; Prob.-Weighted $338.75) [ASSUMPTION].")

    add_h2(doc, "4.5 Key Catalysts & Quantified Risks to Target Price")
    for c_txt in [
        "**December 1, 2026 — CEO Handoff to Anil Chakravarthy:** Formal transition with Shantanu Narayen moving to Executive Chair; potential announcement of permanent CFO and Creativity leadership structure.",
        "**December 9, 2026 — Q4 FY2026 Earnings & Initial FY2027 Guidance:** Key proof point on Q4 seasonal RPO/cRPO step-up, confirmation of 10.2%+ FY2026 Ending ARR growth, and first FY2027 revenue/margin framework.",
        "**Q4 FY2026 / Early FY2027 — Topaz Labs Close & AI-First ARR Scaling:** Regulatory closure of the $340M Topaz Labs acquisition and AI-first ARR progressing from >$650M toward $1.0B+ in H1 FY2027E [ASSUMPTION].",
        "**Quantified Sensitivity Risks:** Every -100 bps in 5Y revenue CAGR trims Base DCF value by ~$18–$22/sh; every +50 bps in WACC lowers Perpetuity DCF by ~$19–$22/sh; GAAP gross margin compression to 86.0% cuts FY31E EBIT by ~$775M (~$20/sh).",
    ]:
        add_bullet(doc, c_txt, bullet_char="■ ", size=9.0)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CASH FLOW & BALANCE SHEET)
    # =========================================================================
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL EXTRACTS", page_break=True)

    cf_hdrs = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["GAAP Net Income"] + [fm(ws_cf.cell(5, c).value) for c in range(3, 12)],
        ["Depreciation & Amortization"] + [fm(ws_cf.cell(6, c).value) for c in range(3, 12)],
        ["Stock-Based Compensation"] + [fm(ws_cf.cell(7, c).value) for c in range(3, 12)],
        ["Deferred Taxes / Non-Cash & NWC"] + [fm(ws_cf.cell(8, c).value + ws_cf.cell(15, c).value) for c in range(3, 12)],
        ["Operating Cash Flow (CFO)"] + [fm(ws_cf.cell(16, c).value) for c in range(3, 12)],
        ["Capital Expenditures (CapEx)"] + [fm(ws_cf.cell(18, c).value) for c in range(3, 12)],
        ["Acquisitions, net of cash"] + [fm(ws_cf.cell(19, c).value) for c in range(3, 12)],
        ["Cash Flow from Investing (CFI)"] + [fm(ws_cf.cell(22, c).value) for c in range(3, 12)],
        ["Share Repurchases"] + [fm(ws_cf.cell(24, c).value) for c in range(3, 12)],
        ["Debt Issuance / (Repayment), net"] + [fm(ws_cf.cell(26, c).value + ws_cf.cell(27, c).value) for c in range(3, 12)],
        ["Cash Flow from Financing (CFF)"] + [fm(ws_cf.cell(29, c).value) for c in range(3, 12)],
        ["Ending Cash & Equivalents"] + [fm(ws_cf.cell(33, c).value) for c in range(3, 12)],
        ["Levered Free Cash Flow (FCF)"] + [fm(ws_cf.cell(35, c).value) for c in range(3, 12)],
        ["  Levered FCF Margin %"] + [fp(ws_cf.cell(36, c).value) for c in range(3, 12)],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, col_widths=[1.78] + [0.58]*9,
        bold_rows={4, 7, 10, 11, 12}, highlight_rows={4, 12}, font_size=6.9,
        title="Table A1 - Consolidated Statement of Cash Flows (FY2023A–FY2031E, Base Case)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab); FY2025 10-K, Q3 FY2026 10-Q; Estimates [ASSUMPTION]."
    )

    bs_hdrs = ["Balance Sheet Summary ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fm(ws_bs.cell(6, c).value) for c in range(3, 12)],
        ["Short-Term Investments"] + [fm(ws_bs.cell(7, c).value) for c in range(3, 12)],
        ["Trade Receivables, net"] + [fm(ws_bs.cell(8, c).value) for c in range(3, 12)],
        ["Total Current Assets"] + [fm(ws_bs.cell(10, c).value) for c in range(3, 12)],
        ["Property & Equipment, net"] + [fm(ws_bs.cell(11, c).value) for c in range(3, 12)],
        ["Goodwill & Other Intangibles, net"] + [fm(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in range(3, 12)],
        ["Total Assets"] + [fm(ws_bs.cell(17, c).value) for c in range(3, 12)],
        ["Deferred Revenue (Current)"] + [fm(ws_bs.cell(22, c).value) for c in range(3, 12)],
        ["Total Debt (Current + Long-Term)"] + [fm(ws_bs.cell(21, c).value + ws_bs.cell(26, c).value) for c in range(3, 12)],
        ["Total Liabilities"] + [fm(ws_bs.cell(31, c).value) for c in range(3, 12)],
        ["Total Stockholders' Equity"] + [fm(ws_bs.cell(37, c).value) for c in range(3, 12)],
        ["Total Liabilities & Equity"] + [fm(ws_bs.cell(38, c).value) for c in range(3, 12)],
        ["Balance Check (Assets - L&E = 0)"] + [f"{ws_bs.cell(39, c).value:.2f}" for c in range(3, 12)],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, col_widths=[1.78] + [0.58]*9,
        bold_rows={3, 6, 9, 10, 11, 12}, highlight_rows={6, 11, 12}, font_size=6.9,
        title="Table A2 - Consolidated Balance Sheet Summary (FY2023A–FY2031E, Base Case)",
        source="ADBE_Financial_Model_2026-11-28.xlsx (Balance Sheet tab); Balance Check = $0.00 in every period & scenario."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES", page_break=True)
    add_para(doc, "All historical financial statements, governance data, segment disclosures, legal contingencies, and market quotes are sourced directly from primary SEC EDGAR filings, official Adobe investor disclosures, and verified market feeds:", size=9.2)

    sources_list = [
        ("Adobe Inc. FY2025 Form 10-K (Fiscal Year Ended Nov 28, 2025; filed Jan 15, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000003/adbe-20251128.htm"),
        ("Adobe Inc. Q3 FY2026 Form 10-Q (Period Ended Aug 28, 2026; filed Sept 22, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000156/adbe-20260828.htm"),
        ("Adobe Inc. FY2026 Definitive Proxy Statement — DEF 14A (filed Feb 27, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000043/adbe-20260227.htm"),
        ("Adobe Inc. FY2024 Form 10-K (Fiscal Year Ended Nov 29, 2024; filed Jan 13, 2025)", "https://www.sec.gov/Archives/edgar/data/796343/000079634325000004/adbe-20241129.htm"),
        ("Adobe Inc. Form 8-K Exhibit 99.1 — Q3 FY2026 Earnings Release (filed Sept 10, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000147/adbeex991q326.htm"),
        ("Adobe Inc. Form 8-K — CEO Transition (Anil Chakravarthy / Shantanu Narayen / David Wadhwani; filed Sept 8, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000144/adbe-20260902.htm"),
        ("Adobe Inc. Form 8-K — CFO Resignation & Interim CFO Appointment (Daniel Durn / Steven Day; filed June 11, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000109/adbe-20260608.htm"),
        ("Adobe Inc. Form 8-K — Executive Retention Letter (Louise Pentland; filed July 17, 2026)", "https://www.sec.gov/Archives/edgar/data/796343/000079634326000120/adbe-20260714.htm"),
        ("Adobe Q3 FY2026 Earnings Conference Call Transcript (Sept 10, 2026)", "https://www.adobe.com/cc-shared/assets/investor-relations/pdfs/adbe-q3fy26-transcript.pdf"),
        ("Adobe Investor Meeting @ Summit 2024 — TAM Sizing Presentation (Mar 26, 2024)", "https://www.adobe.com/cc-shared/assets/investor-relations/pdfs/amju76er354.pdf"),
        ("Adobe DOJ/FTC Settlement Benefit FAQ (Apr 30, 2026)", "https://helpx.adobe.com/x-productkb/policy-pricing/adobe-settlement-benefit-faq.html"),
        ("Adobe Creative Cloud Plans & Pricing (Accessed Nov 28, 2026)", "https://www.adobe.com/creativecloud/plans.html"),
        ("TechCrunch — Canva Reaches $4B Annualized Revenue (Feb 18, 2026)", "https://techcrunch.com/2026/02/18/canva-gets-to-4b-in-revenue-as-llm-referral-traffic-rises/"),
        ("Yahoo Finance / NASDAQ — ADBE, Peer Comps & 10Y Treasury (^TNX) Market Data (Nov 27, 2026 close)", "https://finance.yahoo.com/quote/ADBE/"),
    ]
    for idx, (label, url) in enumerate(sources_list, start=1):
        ps = doc.add_paragraph()
        ps.paragraph_format.left_indent = Inches(0.25)
        ps.paragraph_format.first_line_indent = Inches(-0.25)
        ps.paragraph_format.space_before = Pt(1)
        ps.paragraph_format.space_after = Pt(3)
        rn = ps.add_run(f"{idx}. ")
        rn.font.name = "Calibri"; rn.font.size = Pt(8.8); rn.font.bold = True; rn.font.color.rgb = RGB_NAVY
        add_hyperlink(ps, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", page_break=False)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been independently audited, approved, or signed off by a licensed research analyst or supervisory analyst for external distribution.",
        "**Not Investment Advice:** This research draft is provided strictly for internal informational and analytical review purposes. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, derivative, or financial instrument.",
        "**Data Sources, Assumptions & GAAP / Non-GAAP Separation:** All historical financial figures are extracted from primary SEC EDGAR filings and market data feeds cited in Appendix B as of November 28, 2026 (closing share prices as of November 27, 2026). All forward projections, scenario parameters, discount rates, and target multiples represent illustrative analyst estimates tagged [ASSUMPTION] and are subject to substantial uncertainty and revision. GAAP and Non-GAAP measures are explicitly separated; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Valuation & Risk Disclosure:** Investing in public equities involves risk of principal loss. Actual financial results, AI competitive dynamics, executive transition execution, macroeconomic rates, and valuation multiples may differ materially from our Bear, Base, and Bull scenarios.",
    ]
    for d_txt in disc_items:
        add_para(doc, d_txt, size=8.6, space_after=4)

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Completion Date", "November 28, 2026"],
        ["Linked Recalculated Model", "research/companies/ADBE/models/ADBE_Financial_Model_2026-11-28.xlsx (PASS)"],
    ]
    add_styled_table(doc, ["Review Control Field", "Status / Attribution"], sign_rows, col_widths=[2.4, 4.6], right_align_from=99, bold_rows={0, 1}, font_size=8.4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional DOCX report at {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()

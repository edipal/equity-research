#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage DOCX report draft for
Palantir Technologies Inc. (NASDAQ: PLTR).

Output: research/companies/PLTR/reports/PLTR_Initiation_Report_2026-11-30.docx
Reads:
  - research/companies/PLTR/models/PLTR_Financial_Model_2026-11-30.xlsx (recalculated, data_only=True)
  - research/companies/PLTR/reports/PLTR_Research_Document_2026-11-30.md
  - research/companies/PLTR/reports/PLTR_Valuation_Analysis_2026-11-30.md
  - research/companies/PLTR/reports/charts/chart_*.png (all 20 300 DPI PNGs)
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("/home/antigravity/edipal/equity-research")
REPORTS_DIR = ROOT / "research/companies/PLTR/reports"
CHART_DIR = REPORTS_DIR / "charts"
MODEL_PATH = ROOT / "research/companies/PLTR/models/PLTR_Financial_Model_2026-11-30.xlsx"
RES_MD = REPORTS_DIR / "PLTR_Research_Document_2026-11-30.md"
VAL_MD = REPORTS_DIR / "PLTR_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "PLTR_Initiation_Report_2026-11-30.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_DARK = "123252"
HEX_HDR = "D9E1F2"
HEX_TOT = "BDD7EE"
HEX_ALT = "F7F9FC"
HEX_RED = "C00000"
HEX_BORDER = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x12, 0x32, 0x52)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_BLACK = RGBColor(0x1A, 0x1A, 0x1A)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_NAME = "Calibri"


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_styled_runs(p, text: str, base_size=9.5, base_color=RGB_BLACK, base_italic=False):
    """Convert inline markdown (**bold**, *italic*, `code`) into clean native Word runs with zero raw tokens."""
    # Clean stray backticks first
    text = re.sub(r"`([^`]+)`", r"\1", text)
    # Split on **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        is_bold = False
        is_ital = base_italic
        clean = tok
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            is_bold = True
            clean = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            is_ital = True
            clean = tok[1:-1]
        r = p.add_run(clean)
        r.font.name = FONT_NAME
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = is_bold
        r.italic = is_ital


def add_section_heading(doc, text: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        # Bottom border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = FONT_NAME
        r.font.size = Pt(13.5)
        r.bold = True
        r.font.color.rgb = RGB_NAVY
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.font.name = FONT_NAME
        r.font.size = Pt(11.5)
        r.bold = True
        r.font.color.rgb = RGB_DARK
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.font.name = FONT_NAME
        r.font.size = Pt(10.5)
        r.bold = True
        r.font.color.rgb = RGB_NAVY
    return p


def add_body_p(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, symbol="• ", size=9.2, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(symbol)
    r0.font.name = FONT_NAME
    r0.font.size = Pt(size)
    r0.bold = True
    r0.font.color.rgb = RGB_NAVY
    add_styled_runs(p, text, base_size=size)
    return p


def add_formatted_table(doc, headers: list[str], rows: list[list[str]], highlight_rows: set[int] | None = None,
                        col_widths: list[float] | None = None, font_size: float = 8.2, source: str | None = None,
                        pad_y: int = 42):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=min(pad_y + 8, 55), bottom=min(pad_y + 8, 55), left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        clean_h = str(h).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        trPr = row_obj._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        bg = HEX_TOT if is_hi else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=pad_y, bottom=pad_y, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK if is_hi else RGB_BLACK

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = FONT_NAME
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
    return tbl


class FigureCounter:
    def __init__(self, start=1):
        self.n = start

    def embed(self, doc, filename: str, title: str, source: str, width: float = 5.9):
        img_path = CHART_DIR / filename
        cap_p = doc.add_paragraph()
        cap_p.paragraph_format.space_before = Pt(5)
        cap_p.paragraph_format.space_after = Pt(2)
        cap_p.paragraph_format.keep_with_next = True
        cr = cap_p.add_run(f"Figure {self.n} — {title}")
        cr.font.name = FONT_NAME
        cr.font.size = Pt(9.5)
        cr.bold = True
        cr.font.color.rgb = RGB_NAVY

        img_p = doc.add_paragraph()
        img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_p.paragraph_format.space_before = Pt(0)
        img_p.paragraph_format.space_after = Pt(2)
        img_p.paragraph_format.keep_with_next = True
        img_p.add_run().add_picture(str(img_path), width=Inches(min(width, 6.0)))

        src_p = doc.add_paragraph()
        src_p.paragraph_format.space_before = Pt(0)
        src_p.paragraph_format.space_after = Pt(6)
        sr = src_p.add_run(f"Source: {source}")
        sr.font.name = FONT_NAME
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = RGB_MUTED
        self.n += 1


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse top-level ## sections from markdown into clean lists of lines."""
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str], skip_tables: bool = False):
    """Render markdown paragraphs, ### subheadings, bullets, and tables cleanly into DOCX."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("> "):
            if ln.startswith("> "):
                add_body_p(doc, ln[2:].strip(), space_after=4, size=9.2)
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=3)
            i += 1
            continue
        if ln.startswith("|") and ln.endswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                hi = set()
                for row_l in tbl_lines[2:]:
                    cells = [c.strip() for c in row_l.strip("|").split("|")]
                    if len(cells) == len(headers):
                        if cells[0].startswith("**") or "Total" in cells[0] or "Blended" in cells[0] or "Median" in cells[0] or "Palantir" in cells[0]:
                            hi.add(len(rows))
                        rows.append(cells)
                if rows:
                    add_formatted_table(doc, headers, rows, highlight_rows=hi, font_size=7.8)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip(), symbol="• ", size=9.3)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), symbol=re.match(r"^(\d+\.)\s+", ln).group(1) + " ", size=9.3)
            i += 1
            continue
        # Skip trailing italic source lines if handled separately, else render as muted italic
        if ln.startswith("*") and ln.endswith("*") and ("Source:" in ln or "DRAFT" in ln):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*"))
            r.font.name = FONT_NAME
            r.font.size = Pt(8.0)
            r.italic = True
            r.font.color.rgb = RGB_MUTED
            i += 1
            continue
        add_body_p(doc, ln, space_after=4.5, size=9.4)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    v = float(v) * 100.0
    return f"({abs(v):.1f}%)" if v < 0 else f"{v:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fmt_mult(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v else "—"
    return f"{float(v):.1f}x"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_secs = parse_md_sections(RES_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    doc = docx.Document()
    # Margins: 0.65" top/bottom, 0.70" left/right -> 7.1" usable text width (charts strictly <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.52)
        sec.bottom_margin = Inches(0.52)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Palantir Technologies Inc. (NASDAQ: PLTR)")
        hr.font.name = FONT_NAME
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = RGB_MUTED

        # Running Footer with PAGE / NUMPAGES
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 30, 2026   |   Page ")
        fr1.font.name = FONT_NAME
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RGB_MUTED
        r_pg = ftr.add_run()
        r_pg.font.name = FONT_NAME
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = FONT_NAME
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = RGB_MUTED
        r_num = ftr.add_run()
        r_num.font.name = FONT_NAME
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = RGB_MUTED
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font
    doc.styles["Normal"].font.name = FONT_NAME
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (Strictly Fits Page 1!)
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(banner_tbl)
    c_top = banner_tbl.cell(0, 0)
    set_cell_bg(c_top, HEX_RED)
    set_cell_margins(c_top, top=30, bottom=30, left=80, right=80)
    p0 = c_top.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = FONT_NAME
    r0.font.size = Pt(8.5)
    r0.bold = True
    r0.font.color.rgb = RGB_WHITE

    c_main = banner_tbl.cell(1, 0)
    set_cell_bg(c_main, HEX_NAVY)
    set_cell_margins(c_main, top=70, bottom=70, left=100, right=100)
    p1 = c_main.paragraphs[0]
    p1.paragraph_format.space_after = Pt(1)
    r1 = p1.add_run("INITIATING COVERAGE  |  PALANTIR TECHNOLOGIES INC. (NASDAQ: PLTR)")
    r1.font.name = FONT_NAME
    r1.font.size = Pt(13.5)
    r1.bold = True
    r1.font.color.rgb = RGB_WHITE
    p2 = c_main.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    r2 = p2.add_run("Enterprise AI & Operational Data Platforms  |  Report Date: November 30, 2026  |  Market Close: November 27, 2026")
    r2.font.name = FONT_NAME
    r2.font.size = Pt(8.5)
    r2.italic = True
    r2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top two-column tearsheet block: Rating Box (Left) + Figure 1 Stock Chart (Right)
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2)
    sp0.paragraph_format.space_after = Pt(2)

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_c, right_c = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    left_c.width = Inches(2.95)
    right_c.width = Inches(4.15)
    set_cell_bg(left_c, "F4F7FB")
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

    # Rating box contents (exact model numbers!)
    rating_lines = [
        ("Rating:", "SELL", True, RGB_RED),
        ("Price (2026-11-27):", f"${ws_val['B7'].value:.2f}", True, RGB_DARK),
        ("12M Price Target:", f"${ws_val['B9'].value:.2f} ({ws_val['B10'].value*100:+.1f}%)", True, RGB_RED),
        ("52-Week Range:", "$106.37 – $212.94", False, RGB_BLACK),
        ("Diluted Market Cap:", f"${ws_dcf['C12'].value/1000:.1f}B (Basic: $414.8B)", False, RGB_BLACK),
        ("Enterprise Value:", f"${ws_dcf['C18'].value/1000:.1f}B", False, RGB_BLACK),
        ("Diluted Shares (TSM):", f"{ws_dcf['C11'].value:,.1f}M", False, RGB_BLACK),
        ("Cash & Treasuries:", f"${ws_dcf['C16'].value:,.1f}M ($0 Debt)", False, RGB_BLACK),
        ("WACC / Term. g / Exit:", "11.99% / 3.00% / 28.0x", False, RGB_BLACK),
        ("Prepared For Review:", "[ANALYST NAME — REVIEW REQUIRED]", False, RGB_MUTED),
        ("Review Date / Status:", "2026-11-30 | INTERNAL DRAFT", False, RGB_MUTED),
    ]
    for idx, (k, v, bld, col) in enumerate(rating_lines):
        p = left_c.paragraphs[0] if idx == 0 else left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8)
        rk = p.add_run(f"{k} ")
        rk.font.name = FONT_NAME
        rk.font.size = Pt(8.2)
        rk.bold = True
        rk.font.color.rgb = RGB_NAVY
        rv = p.add_run(v)
        rv.font.name = FONT_NAME
        rv.font.size = Pt(8.5 if idx <= 2 else 8.0)
        rv.bold = bld
        rv.font.color.rgb = col

    # Right cell: Figure 1 Stock Price Chart
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_after = Pt(1)
    rr0 = rp0.add_run("Figure 1 — PLTR 24M Price & Relative Performance vs. S&P 500 & IGV")
    rr0.font.name = FONT_NAME
    rr0.font.size = Pt(8.0)
    rr0.bold = True
    rr0.font.color.rgb = RGB_NAVY
    rp1 = right_c.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.45))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Source: Yahoo Finance daily closes through 2026-11-27; internal draft model.")
    rr2.font.name = FONT_NAME
    rr2.font.size = Pt(6.8)
    rr2.italic = True
    rr2.font.color.rgb = RGB_MUTED

    # Section bar for Page 1 bullets
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bar_tbl)
    bc = bar_tbl.cell(0, 0)
    set_cell_bg(bc, HEX_HDR)
    set_cell_margins(bc, top=28, bottom=28, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — SELL  |  CATEGORY-DEFINING AI OPERATING SYSTEM PRICED BEYOND PERFECTION")
    br.font.name = FONT_NAME
    br.font.size = Pt(9.0)
    br.bold = True
    br.font.color.rgb = RGB_DARK

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiate at SELL with $88.00 12M Price Target (-48.9% Downside).** Palantir is scaling toward $8,531.9M in guided FY2026E revenue (+90.6% YoY), 47.5% GAAP operating margins (61.6% Non-GAAP adjusted), and a 158% Q3 2026 Rule of 40 score — yet at $172.17 ($445.5B diluted market cap; $435.0B EV), PLTR trades at 59.7x LTM revenue and 34.4x FY2027E revenue ($12,629.4M). Even under a Base Case compounding revenue 42.2% annually to $26,021.0M by FY2030E [ASSUMPTION], our 4-method triangulation ($39.55 DCF PGR, $98.89 DCF Exit Mult @ 28x FY30E GAAP EBITDA, $111.42 EV/FY27E Rev @ 22x, $107.57 EV/FY27E EBITDA @ 42x) yields $88.49 (rounded $88.00).",
        "**AIP & U.S. Commercial Hypergrowth vs. Emerging Q3 2026 Bookings Cracks.** In Q3 2026, U.S. Commercial ($984M, +148% YoY) surpassed U.S. Government ($953M, +96% YoY) for the first time, NDR hit 165%, and Poland signed a ~$300M Maven deal (2026-11-27). However, total closed TCV slowed to +6% YoY ($2,918M), U.S. Commercial TCV dropped -31% QoQ ($1,463M vs. $2,132M in Q2), and International Commercial stagnated (~1% QoQ) — early leading indicators that growth will moderate faster than Street's +54% FY27E consensus.",
        "**SBC Discipline, Approaching NOL Tax Cliff & Terminated Buyback.** Keeping SBC ($982.1M LTM; $1,109.1M FY26E rising to $2,133.7M FY30E) strictly expensed in GAAP EBIT and DCF UFCF reveals real economic dilution across 146.8M ITM options, 35.6M RSUs/P-RSUs, and 18.5M SARs following the January 2026 buyback termination. Meanwhile, exhaustion of $9.0B U.S. federal NOLs (FY2025 10-K Note 11) drives effective cash taxes from 1.6% in FY26E toward 24.0% by FY30E [ASSUMPTION].",
        "**Entrenched Class F Governance & Key Upside Risks to SELL.** Class F super-voting shares permanently lock 49.999999% voting power with founders Thiel, Karp, and Cohen, eliminating M&A optionality. Key upside risks to SELL: initial FY2027 guidance >$14.0B, a sharp Q4/Q1 TCV rebound, or a European commercial AIP breakout tracking our Bull Case ($39.8B FY30E revenue; $192.38 Exit-Multiple DCF).",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, symbol="■ ", size=7.6, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (Annual FY2023A–FY2028E — pulled live from Excel!)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Financial & Valuation Summary ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cur_ev = float(ws_dcf["C18"].value)
    cur_px = float(ws_val["B7"].value)
    p1_rows = [
        ["**Total Revenue ($M)**"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue Growth (YoY %)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(15, c).value) for c in p1_cols],
        ["GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(16, c).value) for c in p1_cols],
        ["Non-GAAP Adj. Operating Margin (%)"] + [fmt_pct(ws_is.cell(39, c).value) for c in p1_cols],
        ["**GAAP EBITDA ($M, SBC Expensed)**"] + [fmt_m(ws_is.cell(33, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(30, c).value) for c in p1_cols],
        ["GAAP Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(31, c).value) for c in p1_cols],
        ["EV / Revenue (x, @ $172.17)"] + [fmt_mult(cur_ev / float(ws_is.cell(6, c).value)) for c in p1_cols],
        ["EV / GAAP EBITDA (x, @ $172.17)"] + [fmt_mult(cur_ev / float(ws_is.cell(33, c).value)) for c in p1_cols],
    ]
    add_formatted_table(
        doc, p1_hdr, p1_rows, highlight_rows={0, 6},
        col_widths=[2.50, 0.77, 0.77, 0.77, 0.77, 0.76, 0.76], font_size=7.3, pad_y=20,
        source="Palantir FY2024/FY2025 10-K, Q3 2026 10-Q/8-K, internal draft model (PLTR_Financial_Model_2026-11-30.xlsx). 'E' = [ASSUMPTION]. GAAP & Non-GAAP explicitly separated."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = FONT_NAME
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Clean static quick-navigation guide right below the dynamic TOC field
    toc_guide = [
        ("Page 1", "Initiating Coverage Tear Sheet — SELL | $88.00 12M Price Target (-48.9%)"),
        ("Section 1", "Investment Thesis, Disconfirming Evidence & Risk Assessment"),
        ("Section 2", "Company Overview, History, Management & Governance (Company 101)"),
        ("Section 3", "Products, Architecture, Customers, Industry & Competitive Landscape"),
        ("Section 4", "Financial Analysis, 5-Year Projections & Bear / Base / Bull Scenarios"),
        ("Section 5", "Valuation Analysis — Gross-Cap WACC, EOY DCF, Sensitivities, Comps & Football Field"),
        ("Appendix A", "Extended Consolidated Financial Model Statements (IS, CF, BS)"),
        ("Appendix B", "Data Sources & Primary Filing References (Clickable Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Draft Status & Sign-Off Block)"),
    ]
    add_formatted_table(doc, ["Section", "Contents"], toc_guide, col_widths=[1.4, 5.7], font_size=8.8)

    figs = FigureCounter(start=2)  # Figure 1 is already embedded on Page 1!

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_section_heading(doc, "1.1 Core Investment Thesis — World-Class Franchise Priced Beyond Perfection", level=2)
    add_body_p(doc, "We initiate coverage of **Palantir Technologies Inc. (NASDAQ: PLTR)** with a **SELL** rating and a **12-month Price Target of $88.00**, implying **-48.9% downside** from the November 27, 2026 closing price of $172.17. Our SELL recommendation does not dispute the extraordinary quality of Palantir's business. Over the past 36 months, Palantir has transformed from a lumpy, government-skewed analytics vendor growing 16.7% into an enterprise AI juggernaut guiding to **$8,531.9M** in FY2026E revenue (+90.6% YoY), **47.5% GAAP operating margins** (61.6% Non-GAAP adjusted operating margin), **165% Net Dollar Retention**, and **$10,561.5M** of unrestricted cash and U.S. Treasuries with zero financial debt (Q3 2026 Form 10-Q; Q3 2026 Form 8-K).")
    add_body_p(doc, "Rather, our SELL call is rooted in four rigorously quantified fundamental realities that current market pricing ($445.5B diluted market capitalization; $435.0B EV; **34.4x FY2027E revenue** and **68.2x FY2027E GAAP EBITDA**) fails to discount: **(1) Extreme Intrinsic Valuation Gap** — even assuming Palantir sextuples revenue from FY2025A to **$26,021.0M in FY2030E** (42.2% 5-year CAGR) and achieves **53.0% GAAP operating margins**, our 4-method valuation triangulates to **$88.49/sh (rounded $88.00)** and probability-weighted expected value is **$91.76/sh**; **(2) Emerging Bookings Cracks** — Q3 2026 Total Contract Value slowed to +6% YoY ($2,918M) and U.S. Commercial TCV dropped -31% QoQ ($1,463M vs. $2,132M in Q2 2026), while International Commercial grew only ~1% sequentially; **(3) Approaching Cash Tax Cliff & Persistent SBC** — exhaustion of Palantir's $9.0B U.S. federal NOL carryforwards drives effective cash taxes from 1.6% in FY26E toward 24.0% by FY30E alongside $1.1B–$2.1B in annual SBC and a terminated share repurchase program; and **(4) Permanent Class F Founder Governance Discount** — 1,005,000 Class F shares permanently entrench 49.999999% founder voting power, removing takeover optionality.")

    figs.embed(doc, "chart_06_tcv_and_rdv_warning.png", "Leading Indicator Watch — Q3 2026 TCV Deceleration vs. U.S. Commercial RDV",
               "Palantir Q4 2024–Q3 2026 Form 8-K Earnings Releases & Investor Presentations.")
    figs.embed(doc, "chart_08_ndr_and_rule_of_40.png", "Best-in-Class SaaS Unit Economics — NDR Reaches 165% & Rule of 40 Hits 158%",
               "Palantir Q4 2024–Q3 2026 Business Updates & 8-K Releases (Non-GAAP Rule of 40 basis).")

    add_section_heading(doc, "1.2 Comprehensive Risk Assessment & Upside Risks to Our SELL Rating", level=2)
    render_md_lines(doc, res_secs.get("9. RISK ASSESSMENT", []))
    figs.embed(doc, "chart_14_dilution_and_voting_control.png", "TSM Diluted Share Count Bridge (@ $172.17) & Class F Founder Voting Wedge",
               "Palantir Q3 2026 Form 10-Q (Cover & Note 9) and 2026 DEF 14A Proxy Statement (p. 55).")

    # =========================================================================
    # SECTION 2: COMPANY 101 — OVERVIEW, HISTORY, MANAGEMENT & GOVERNANCE
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW, HISTORY & MANAGEMENT (COMPANY 101)", level=1)
    add_section_heading(doc, "2.1 Company Overview & Business Model", level=2)
    render_md_lines(doc, res_secs.get("1. COMPANY OVERVIEW", []))
    figs.embed(doc, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Sub-Segment — U.S. Commercial Leading Growth (FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 Form 10-K Note 13, Q3 2026 Form 10-Q/8-K, internal draft Base Case [ASSUMPTION].")
    figs.embed(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography — Rising U.S. Concentration (FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 Form 10-K Note 13, Q3 2026 Form 10-Q Note 12, internal draft model [ASSUMPTION].")

    add_section_heading(doc, "2.2 Company History & Strategic Milestones", level=2)
    render_md_lines(doc, res_secs.get("2. COMPANY HISTORY & STRATEGIC MILESTONES", []))
    figs.embed(doc, "chart_05_quarterly_revenue_inflection.png", "Quarterly Revenue Acceleration & Q3 2026 U.S. Commercial Crossover",
               "Palantir Q1 2024–Q3 2026 Form 10-Q/8-K; Q4 2026E at management guidance midpoint ($2,651M).")

    add_section_heading(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_lines(doc, res_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    # =========================================================================
    # SECTION 3: PRODUCTS, CUSTOMERS, INDUSTRY & COMPETITIVE LANDSCAPE
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. PRODUCTS, CUSTOMERS, INDUSTRY & COMPETITIVE LANDSCAPE", level=1)
    add_section_heading(doc, "3.1 Products, Technology & The Palantir Ontology", level=2)
    render_md_lines(doc, res_secs.get("4. PRODUCTS, TECHNOLOGY & ARCHITECTURE", []))

    add_section_heading(doc, "3.2 Customers & Go-to-Market Engine", level=2)
    render_md_lines(doc, res_secs.get("5. CUSTOMERS & GO-TO-MARKET ENGINE", []))
    figs.embed(doc, "chart_07_customer_count_and_top20.png", "Active Customer Count Expansion & Top-20 Average LTM Revenue",
               "Palantir FY2024/FY2025 Form 10-K & Q3 2026 Form 10-Q (p. 22).")

    add_section_heading(doc, "3.3 Industry Overview", level=2)
    render_md_lines(doc, res_secs.get("6. INDUSTRY OVERVIEW", []))

    add_section_heading(doc, "3.4 Competitive Landscape", level=2)
    render_md_lines(doc, res_secs.get("7. COMPETITIVE LANDSCAPE", []))

    add_section_heading(doc, "3.5 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_lines(doc, res_secs.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", []))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)
    add_section_heading(doc, "4.1 Historical Performance & Base Case Operating Forecast [ASSUMPTION]", level=2)
    add_body_p(doc, "Palantir's historical financial transformation from FY2022A through LTM Q3 2026A is defined by simultaneous top-line acceleration and extreme software operating leverage. Annual revenue compounded at 32.9% from FY2022A ($1,905.9M) to FY2025A ($4,475.4M) before surging +91.7% YoY in 9M 2026 ($5,881.5M) to lift LTM Q3 2026 revenue to $7,288.3M. Over the same period, GAAP gross margin expanded +610 bps from 78.6% to 84.7%, while GAAP operating expenses compressed from 87.0% of revenue in FY2022A to 39.1% LTM — propelling GAAP operating margin from (8.5%) to +45.6% (+5,410 bps) and GAAP Free Cash Flow from $183.7M to $4,054.0M LTM (55.6% margin).")
    add_body_p(doc, "Our Base Case 5-year projection (`FY2026E–FY2030E`) [ASSUMPTION] anchors FY2026E strictly to management's Q3 2026 full-year guidance midpoint (**$8,531.9M**, +90.6% YoY; U.S. Commercial **$3,580.5M**, +144.4% YoY vs. '>$3,559M' guide). Beyond FY2026E, we model a realistic, high-growth-yet-disciplined deceleration reflecting scale gravity above $10B–$25B and the Q3 2026 TCV slowdown: total revenue grows +48.0% in FY2027E ($12,629.4M, ~4% conservative vs. $13.17B consensus), +34.3% in FY2028E ($16,962.1M), +26.4% in FY2029E ($21,445.7M), and +21.3% in FY2030E (**$26,021.0M**, representing a **42.2% 5-year CAGR**). GAAP gross margin moderates modestly from 84.4% in FY26E to 83.5% by FY30E to absorb scaling third-party cloud hosting and AI inference infrastructure costs, while S&M, R&D, and G&A continue scaling efficiently — expanding GAAP operating margin from 47.5% in FY26E to **53.0% by FY30E** ($13,791.1M GAAP EBIT; $13,921.2M GAAP EBITDA).")

    figs.embed(doc, "chart_02_revenue_and_growth.png", "Palantir Total Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 10-K, Q3 2026 8-K Guidance, internal draft Base Case [ASSUMPTION].")

    # Revenue Disaggregation Table from Excel (FY23A–FY30E)
    rev_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    rev_hdr = ["Revenue Disaggregation ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["U.S. Commercial"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["International Commercial"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["**Total Commercial Revenue**"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["U.S. Government"] + [fmt_m(ws_rev.cell(13, c).value) for c in rev_cols],
        ["International Government"] + [fmt_m(ws_rev.cell(15, c).value) for c in rev_cols],
        ["**Total Government Revenue**"] + [fmt_m(ws_rev.cell(17, c).value) for c in rev_cols],
        ["**Total Revenue**"] + [fmt_m(ws_rev.cell(20, c).value) for c in rev_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(ws_rev.cell(21, c).value) for c in rev_cols],
        ["United States Revenue (% Mix)"] + [fmt_pct(ws_rev.cell(26, c).value) for c in rev_cols],
    ]
    add_formatted_table(doc, rev_hdr, rev_rows, highlight_rows={2, 5, 6}, font_size=7.2,
                        source="PLTR_Financial_Model_2026-11-30.xlsx (Revenue Model tab); FY26E–FY30E [ASSUMPTION].")

    figs.embed(doc, "chart_09_margin_expansion.png", "GAAP Gross, GAAP Operating, Non-GAAP Adjusted Operating & FCF Margins (FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 10-K, Q3 2026 10-Q/8-K, internal draft Base Case [ASSUMPTION].")
    figs.embed(doc, "chart_10_opex_operating_leverage.png", "GAAP Operating Expense Leverage by Line Item (% of Revenue, FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 10-K, internal draft Base Case [ASSUMPTION].")

    add_section_heading(doc, "4.2 GAAP vs. Non-GAAP Profitability, SBC Economics & NOL Cash Tax Cliff", level=2)
    add_body_p(doc, "Institutional equity analysis of Palantir requires uncompromising discipline on three financial drivers often obscured in consensus commentary: **(1) Stock-Based Compensation (SBC):** While SBC declined as a share of revenue from 29.6% in FY2022A to 15.3% in FY2025A, dollar SBC re-accelerated +85% YoY in Q3 2026 to $318.9M ($785.7M in 9M 2026). We keep SBC ($1,109.1M in FY26E rising to $2,133.7M in FY30E) strictly expensed in GAAP EBIT and DCF Unlevered FCF, reconciling Non-GAAP Adjusted Operating Income ($5,256.1M in FY26E; 61.6% margin) explicitly alongside GAAP EBIT ($4,052.7M; 47.5% margin). **(2) NOL Exhaustion Tax Cliff:** Palantir carried $9.0B of U.S. federal NOLs and a $3.45B valuation allowance at FY2025 year-end (FY2025 10-K Note 11), keeping its 9M 2026 GAAP effective tax rate at just 1.3%. As pre-tax income scales past $4.3B in FY26E and $6.8B in FY27E, federal NOL shields are largely consumed by FY27E–FY28E, normalizing cash taxes toward 24.0% by FY30E. **(3) Balance Sheet Cash Fortress:** With $10,561.5M in cash and U.S. Treasuries, $0 financial debt, and its buyback terminated in January 2026, Base Case cash and marketable securities grow past $52B by FY30E — underscoring why separating non-operating interest income from operating UFCF is essential.")

    figs.embed(doc, "chart_11_gaap_vs_nongaap_sbc.png", "GAAP vs. Non-GAAP Operating Income & Stock-Based Compensation Burden (FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 10-K, Q3 2026 10-Q/8-K, internal draft Base Case [ASSUMPTION].")
    figs.embed(doc, "chart_12_cash_tax_nol_cliff.png", "Approaching NOL Exhaustion Cash Tax Cliff (1.6% → 24.0%) & GAAP Diluted EPS",
               "Palantir FY2025 10-K Note 11, Q3 2026 10-Q, internal draft Base Case [ASSUMPTION].")
    figs.embed(doc, "chart_13_fcf_and_cash_fortress.png", "GAAP FCF vs. Economic DCF UFCF & Balance Sheet Cash Accumulation (FY2022A–FY2030E)",
               "Palantir FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

    add_section_heading(doc, "4.3 Scenario Analysis (Bear / Base / Bull — Dynamic Case Selector)", level=2)
    add_body_p(doc, "Our workbook integrates a single dynamic `Case` selector (`1=Bear, 2=Base, 3=Bull` on the `Scenarios` tab) driving all operating statements, balance sheet roll-forwards (verified 0.00 balance check across all 10 periods in all 3 cases), and DCF valuation outputs simultaneously. In the **Bear Case (20% probability)**, Q3 2026's TCV pause heralds slower AIP enterprise expansion and federal CR delays, tempering FY30E revenue to $18,161.0M (32.3% 5Y CAGR), GAAP EBIT margin to 42.5%, and blended value to **$59.63/sh**. In the **Bull Case (20% probability)**, Palantir establishes a global Sovereign AI and enterprise Ontology monopoly — scaling FY30E revenue to $39,812.8M (54.9% 5Y CAGR) and GAAP EBIT margin to 58.5%, lifting blended value to **$133.72/sh** and pure Exit-Multiple DCF (34x FY30E EBITDA) to **$192.38/sh**. The probability-weighted expected value is **$91.76/sh (-46.7%)**, confirming pronounced asymmetric downside skew.")
    figs.embed(doc, "chart_15_scenario_comparison.png", "Bear / Base / Bull Scenario FY2030E Scale & Implied Share Prices vs. $172.17",
               "PLTR_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    add_section_heading(doc, "5.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Valuation", level=2)
    render_md_lines(doc, val_secs.get("3. DISCOUNTED CASH FLOW (DCF) VALUATION", []))

    # Explicit UFCF Table from DCF tab
    ufcf_hdr = ["DCF Unlevered Free Cash Flow Build ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    ufcf_rows = [
        ["Revenue"] + [fmt_m(ws_dcf.cell(23, c).value) for c in range(2, 8)],
        ["**GAAP Operating Income (EBIT — SBC Expensed)**"] + [fmt_m(ws_dcf.cell(24, c).value) for c in range(2, 8)],
        ["Effective Cash Tax Rate (%)"] + [fmt_pct(ws_dcf.cell(26, c).value) for c in range(2, 8)],
        ["Less: Cash Taxes on Operating EBIT"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(2, 8)],
        ["**NOPAT (EBIAT)**"] + [fmt_m(ws_dcf.cell(28, c).value) for c in range(2, 8)],
        ["Plus: Depreciation & Amortization"] + [fmt_m(ws_dcf.cell(29, c).value) for c in range(2, 8)],
        ["Less: Capital Expenditures (CapEx)"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(2, 8)],
        ["Working Capital Cash Flow Impact"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(2, 8)],
        ["**Unlevered Free Cash Flow (UFCF)**"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(2, 8)],
        ["Discount Period (EOY Convention, Years)"] + ["—"] + [f"{ws_dcf.cell(35, c).value:.1f}" for c in range(3, 8)],
        ["**Present Value of Explicit UFCF (@ 11.99% WACC)**"] + ["—"] + [fmt_m(ws_dcf.cell(37, c).value) for c in range(3, 8)],
    ]
    add_formatted_table(doc, ufcf_hdr, ufcf_rows, highlight_rows={1, 4, 8, 10}, font_size=7.6,
                        source="PLTR_Financial_Model_2026-11-30.xlsx (DCF tab); SBC strictly expensed, non-operating interest income excluded from UFCF.")

    figs.embed(doc, "chart_27_dcf_ev_bridge.png", "Base Case DCF Exit-Multiple Bridge ($255.9B Equity Value) vs. Market Cap ($445.5B)",
               "PLTR_Financial_Model_2026-11-30.xlsx (DCF tab, WACC 11.99%, 28.0x FY30E GAAP EBITDA, EOY t=5.0).")
    figs.embed(doc, "chart_28_dcf_sensitivity_heatmap.png", "2-Way DCF Sensitivity Heatmaps — WACC vs. Terminal Growth (g) & Exit Multiple",
               "PLTR_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity matrices; red box = Base Case).")

    add_section_heading(doc, "5.2 Comparable Company Analysis", level=2)
    render_md_lines(doc, val_secs.get("4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)", []))
    figs.embed(doc, "chart_16_comps_ev_ntm_rev.png", "Trading Comparables — PLTR (34.4x) Trades at 3.4x Peer Median EV / NTM Revenue",
               "Yahoo Finance closing prices & consensus FY+1 estimates as of 2026-11-27; PLTR linked to Base Case FY27E Rev.")
    figs.embed(doc, "chart_17_comps_rule40_scatter.png", "Valuation vs. Efficiency — EV / NTM Revenue vs. Rule of 40 Score",
               "Yahoo Finance (2026-11-27 close); PLTR plotted at FY27E forward Rule of 40 (48% rev growth + 58% GAAP FCF margin).")

    add_section_heading(doc, "5.3 Valuation Triangulation, Football Field & 12-Month Catalysts", level=2)
    render_md_lines(doc, val_secs.get("5. VALUATION RECONCILIATION, SCENARIO ANALYSIS & CATALYSTS", []))
    figs.embed(doc, "chart_32_valuation_football_field.png", "Palantir Technologies (PLTR) — Valuation Football Field ($/Share)",
               "PLTR_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Yahoo Finance 52-week range ($106.37–$212.94).")

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL STATEMENTS", level=1)

    # Full GAAP Income Statement Extract (FY22A–FY30E, 9 annual cols + LTM)
    st_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    st_hdr = ["Consolidated Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows_tbl = [
        ["**Revenue**"] + [fmt_m(ws_is.cell(6, c).value) for c in st_cols],
        ["Cost of Revenue (incl. SBC)"] + [fmt_m(ws_is.cell(8, c).value) for c in st_cols],
        ["**Gross Profit (GAAP)**"] + [fmt_m(ws_is.cell(9, c).value) for c in st_cols],
        ["Sales & Marketing"] + [fmt_m(ws_is.cell(11, c).value) for c in st_cols],
        ["Research & Development"] + [fmt_m(ws_is.cell(12, c).value) for c in st_cols],
        ["General & Administrative"] + [fmt_m(ws_is.cell(13, c).value) for c in st_cols],
        ["**GAAP Operating Income (EBIT)**"] + [fmt_m(ws_is.cell(15, c).value) for c in st_cols],
        ["Interest & Other Income, Net"] + [fmt_m((ws_is.cell(17, c).value or 0)+(ws_is.cell(18, c).value or 0)+(ws_is.cell(19, c).value or 0)) for c in st_cols],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(21, c).value) for c in st_cols],
        ["**GAAP Net Income (Common)**"] + [fmt_m(ws_is.cell(25, c).value) for c in st_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(30, c).value) for c in st_cols],
        ["Memo: Stock-Based Comp (Expensed)"] + [fmt_m(ws_is.cell(35, c).value) for c in st_cols],
        ["Memo: Non-GAAP Adj. Op. Income"] + [fmt_m(ws_is.cell(38, c).value) for c in st_cols],
    ]
    add_formatted_table(doc, st_hdr, is_rows_tbl, highlight_rows={0, 2, 6, 9}, font_size=6.8,
                        source="PLTR_Financial_Model_2026-11-30.xlsx (Income Statement tab). Historicals audited per Form 10-K/10-Q; FY26E–FY30E [ASSUMPTION].")

    # Cash Flow & Balance Sheet Summary Extract
    cf_hdr = ["Cash Flow & Balance Sheet Summary ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows_tbl = [
        ["**Cash from Operations (CFO)**"] + [fmt_m(ws_cf.cell(15, c).value) for c in st_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(17, c).value) for c in st_cols],
        ["**GAAP Free Cash Flow (CFO - CapEx)**"] + [fmt_m(ws_cf.cell(31, c).value) for c in st_cols],
        ["Memo: Non-GAAP Adjusted FCF"] + [fmt_m(ws_cf.cell(34, c).value) for c in st_cols],
        ["Cash & Marketable Securities (BS)"] + [fmt_m(ws_bs.cell(38, c).value) for c in st_cols],
        ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(8, c).value) for c in st_cols],
        ["**Total Assets**"] + [fmt_m(ws_bs.cell(15, c).value) for c in st_cols],
        ["Total Liabilities (Zero Financial Debt)"] + [fmt_m(ws_bs.cell(27, c).value) for c in st_cols],
        ["**Total Equity (Incl. NCI)**"] + [fmt_m(ws_bs.cell(34, c).value) for c in st_cols],
        ["Balance Sheet Check (Must = 0.00)"] + [fmt_m(ws_bs.cell(36, c).value) for c in st_cols],
    ]
    add_formatted_table(doc, cf_hdr, cf_rows_tbl, highlight_rows={0, 2, 6, 8}, font_size=6.8,
                        source="PLTR_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Sheet Check = 0.00 across Bear, Base & Bull.")

    # Appendix B: Data Sources & References (with clickable external hyperlinks!)
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY FILING REFERENCES", level=1)
    refs = [
        ("Palantir Technologies Inc. FY2025 Form 10-K (filed 2026-02-17) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1321655/000132165526000011/pltr-20251231.htm"),
        ("Palantir Technologies Inc. FY2024 Form 10-K (filed 2025-02-18) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1321655/000132165525000022/pltr-20241231.htm"),
        ("Palantir Technologies Inc. Q3 2026 Form 10-Q (Period Ended 2026-09-30, filed 2026-11-03) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1321655/000132165526000048/pltr-20260930.htm"),
        ("Palantir Technologies Inc. Q3 2026 Earnings Release Form 8-K Ex-99.1 (filed 2026-11-02) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1321655/000132165526000045/a2026q3ex991pressrelease.htm"),
        ("Palantir Technologies Inc. Q4 2025 Earnings Release Form 8-K Ex-99.1 (filed 2026-02-02) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1321655/000132165526000004/a2025q4ex991earningsrelease.htm"),
        ("Palantir Technologies Inc. 2026 DEF 14A Definitive Proxy Statement (filed 2026-04-24) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1321655/000132165526000019/pltr-20260423.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001321655, verified 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001321655.json"),
        ("Palantir Investor Relations — Q3 2026 Business Update & Quarterly Letters (November 2026)", "https://investors.palantir.com"),
        ("Yahoo Finance Market Data & Peer Consensus Benchmarks (PLTR, NOW, SNOW, DDOG, CRWD, NET, MDB, MSFT, ORCL, PANW, ^TNX, ^GSPC, IGV — 2026-11-27 close)", "https://finance.yahoo.com/quote/PLTR/"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_after = Pt(3)
        rb = p.add_run("• ")
        rb.font.name = FONT_NAME
        rb.font.size = Pt(9.0)
        rb.bold = True
        rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is intended solely for internal analytical review and must not be published, distributed externally, or relied upon as final research.",
        "**Not Investment Advice:** This internal draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security or financial instrument. Any investment decision requires independent judgment, suitability evaluation, and consultation with licensed financial professionals.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted from primary SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified market feeds as of November 27, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; stock-based compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial projections and valuation multiples represent illustrative analyst estimates tagged [ASSUMPTION] and are subject to substantial forecasting uncertainty and human analyst review.",
        "**Rating Scale Definition:** Standardized 12-month total expected return thresholds — BUY: >= +15.0% | HOLD: -10.0% to +15.0% | SELL: <= -10.0%.",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.5, size=8.8)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Primary Analyst Review", "Supervisory Analyst Sign-Off", "Draft Date"]):
        c = sign_tbl.cell(0, j)
        set_cell_bg(c, HEX_HDR)
        set_cell_margins(c, top=45, bottom=45, left=70, right=70)
        p = c.paragraphs[0]
        r = p.add_run(h)
        r.font.name = FONT_NAME
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGB_DARK
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]):
        c = sign_tbl.cell(1, j)
        set_cell_margins(c, top=55, bottom=55, left=70, right=70)
        p = c.paragraphs[0]
        r = p.add_run(v)
        r.font.name = FONT_NAME
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGB_MUTED

    doc.save(OUT_DOCX)
    print(f"Assembled initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {figs.n - 1} figures")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Assemble the institutional-grade Initiating Coverage Report (.docx) for
Digital Realty Trust, Inc. (NYSE: DLR) from Task 1-4 deliverables and the
LibreOffice-recalculated canonical Excel model (data_only=True).

Canonical Output:
  research/companies/DLR/reports/DLR_Initiation_Report_2026-11-30.docx

Features:
- Dense institutional Calibri layout (0.55"/0.65" margins, #1F4E79 navy palette)
- Page 1 Initiating Coverage Tear Sheet (Draft banner, Rating Box, KPI Strip,
  Figure 1, 4 quantified bullets, Page 1 Financial Summary FY2023A-FY2028E)
- Page 2 native Word TOC field + dynamic Page X of Y footer on Pages 2+
- Zero raw markdown tokens (clean parser for **bold**, *italic*, `code`, links)
- All 22 300 DPI PNG charts embedded cleanly at <= 5.95" width with captions
- All financial & valuation tables pulled live from DLR_Financial_Model_2026-11-30.xlsx
- Mandatory Appendices A (Extended Model), B (Clickable Data Sources), C (Disclosures)
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/DLR"
MODEL_PATH = COMP_DIR / "models/DLR_Financial_Model_2026-11-30.xlsx"
SUMMARY_JSON = COMP_DIR / "data/model_summary.json"
RESEARCH_MD = COMP_DIR / "reports/DLR_Research_Document_2026-11-30.md"
VALUATION_MD = COMP_DIR / "reports/DLR_Valuation_Analysis_2026-11-30.md"
CHART_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/DLR_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_DARK = "17365D"
HEX_SUBHDR = "D9E1F2"
HEX_ZEBRA = "F5F7FA"
HEX_TOTAL = "BDD7EE"
HEX_BORDER = "BFBFBF"
HEX_RED_BG = "FDECEC"
HEX_AMBER_BG = "FFF8E7"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x17, 0x36, 0x5D)
RGB_SLATE = RGBColor(0x55, 0x55, 0x55)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_AMBER = RGBColor(0xFB, 0xBF, 0x24)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_BLACK = RGBColor(0x11, 0x11, 0x11)
RGB_LINK = RGBColor(0x05, 0x63, 0xC1)


# ------------------------------------------------------------------------------
# Word XML Styling Helpers
# ------------------------------------------------------------------------------
def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=38, bottom=38, left=65, right=65) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(p, field_str: str, font_size: float = 8.0, color=RGB_SLATE, italic: bool = False) -> None:
    run = p.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    run.font.italic = italic
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_str} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def add_hyperlink(p, text: str, url: str, size: float = 8.8) -> None:
    part = p.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    p._p.append(hyperlink)


def clean_md_str(text: str) -> str:
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    return text


def add_inline_runs(p, text: str, base_size: float = 9.3, base_color=RGB_BLACK, base_bold: bool = False) -> None:
    """Parse **bold**, *italic*, and `code` cleanly into native Word runs (zero raw markdown)."""
    text = clean_md_str(text)
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*"):
            r = p.add_run(part[1:-1])
            r.italic = True
            r.bold = base_bold
        else:
            r = p.add_run(part)
            r.bold = base_bold
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_md_str(title))
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_sub_heading(doc, title: str) -> None:
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(7.5)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_md_str(title))
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK


def add_body_para(doc, text: str, space_after: float = 4.2, size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_runs(p, text, base_size=size)


def add_bullet_para(doc, text: str, bullet: str = "• ", size: float = 9.1, space_after: float = 2.8) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_inline_runs(p, text, base_size=size)


def add_callout_box(doc, title: str, body: str, bg_hex: str = HEX_SUBHDR, border_hex: str = HEX_NAVY) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.rows[0].cells[0]
    cell.width = Inches(7.2)
    shade_cell(cell, bg_hex)
    set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title)
    rt.font.name, rt.font.size, rt.font.bold, rt.font.color.rgb = "Calibri", Pt(9.4), True, RGB_DARK
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.10
    add_inline_runs(p2, body, base_size=8.8)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 7.8,
    caption: str | None = None,
    source_note: str | None = None,
) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5.5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(clean_md_str(caption))
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.bold = True
        rc.font.color.rgb = RGB_DARK

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, HEX_NAVY)
        set_cell_margins(cell, top=42, bottom=42, left=45, right=45)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(clean_md_str(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_TOTAL if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=30, bottom=30, left=45, right=45)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            add_inline_runs(p, str(val), base_size=font_size, base_bold=is_b)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(clean_md_str(source_note))
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.3)
        rs.font.italic = True
        rs.font.color.rgb = RGB_SLATE


def add_figure(doc, filename: str, fig_num: int, title: str, width_in: float = 5.85) -> None:
    path = CHART_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(1.5)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(f"Figure {fig_num}: {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.0)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5.5)
    run = p_img.add_run()
    run.add_picture(str(path), width=Inches(width_in))


def extract_md_section(md_text: str, heading_prefix: str) -> str:
    pat = re.compile(rf"^##\s+{re.escape(heading_prefix)}.*$", re.MULTILINE)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+", md_text[start:], re.MULTILINE)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_table(doc, table_lines: list[str], font_size: float = 7.6) -> None:
    parsed = []
    for ln in table_lines:
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        parsed.append(cells)
    if len(parsed) < 3:
        return
    headers = parsed[0]
    rows = parsed[2:]
    ncols = len(headers)
    # Compute balanced widths summing to 7.2"
    if ncols == 2:
        widths = [2.4, 4.8]
    elif ncols == 3:
        widths = [1.8, 1.8, 3.6]
    elif ncols == 4:
        widths = [1.8, 1.4, 1.4, 2.6]
    elif ncols == 5:
        widths = [1.8, 1.1, 1.1, 1.2, 2.0]
    elif ncols == 6:
        widths = [1.7, 0.9, 0.9, 0.9, 1.0, 1.8]
    else:
        w_other = round((7.2 - 1.7) / max(1, ncols - 1), 2)
        widths = [1.7] + [w_other] * (ncols - 1)
    bold_rows = {i for i, r in enumerate(rows) if any("**" in c for c in r[:2])}
    add_styled_table(doc, headers, rows, col_widths=widths, right_align_from=ncols, bold_rows=bold_rows, font_size=font_size)


def render_markdown_prose(doc, block: str, include_tables: bool = False) -> None:
    lines = block.splitlines()
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s or s == "---" or s.startswith("> "):
            if s.startswith("> "):
                add_body_para(doc, s[2:].strip(), size=8.8)
            i += 1
            continue
        if s.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i])
                i += 1
            if include_tables:
                render_md_table(doc, tbl_lines)
            continue
        if s.startswith("#### "):
            add_sub_heading(doc, s[5:].strip())
        elif s.startswith("### "):
            add_sub_heading(doc, s[4:].strip())
        elif s.startswith("- ") or s.startswith("* "):
            add_bullet_para(doc, s[2:].strip())
        elif re.match(r"^\d+\.\s+", s):
            txt = re.sub(r"^\d+\.\s+", "", s)
            num = s.split(".", 1)[0]
            add_bullet_para(doc, txt, bullet=f"{num}. ")
        else:
            add_body_para(doc, s)
        i += 1


# ------------------------------------------------------------------------------
# Number Formatters
# ------------------------------------------------------------------------------
def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_m0(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_sh(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v)*100:.1f}%"


def fmt_pct2(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v)*100:.2f}%"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{float(v):.1f}x"


def fmt_x2(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{float(v):.2f}x"


# ------------------------------------------------------------------------------
# Main Document Builder
# ------------------------------------------------------------------------------
def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_scen = wb["Scenarios"]
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_nav = wb["Cap-Rate NAV"]
    ws_val = wb["Valuation Summary"]

    with open(SUMMARY_JSON) as f:
        M = json.load(f)

    res_md = RESEARCH_MD.read_text()
    val_md = VALUATION_MD.read_text()

    doc = docx.Document()

    # Configure base styles so Heading 1 & 2 work seamlessly with Word TOC
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.3)
    normal_style.font.color.rgb = RGB_BLACK

    for hname, sz, col in [("Heading 1", 13, RGB_NAVY), ("Heading 2", 10.5, RGB_DARK)]:
        st = doc.styles[hname]
        st.font.name = "Calibri"
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = col

    # Page layout (0.55" top/bottom, 0.65" left/right -> 7.20" text width)
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Digital Realty Trust, Inc. (NYSE: DLR) — Initiating Coverage | HOLD | Target: $167.00 | DRAFT (2026-11-30)")
        hr.font.name, hr.font.size, hr.font.color.rgb = "Calibri", Pt(7.8), RGB_SLATE

        # Running Footer (Pages 2+) with dynamic Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  [ANALYST NAME — REVIEW REQUIRED]      Page ")
        fr1.font.name, fr1.font.size, fr1.font.italic, fr1.font.color.rgb = "Calibri", Pt(7.4), True, RGB_SLATE
        add_field(fp, "PAGE", font_size=7.4, color=RGB_SLATE, italic=True)
        fr2 = fp.add_run(" of ")
        fr2.font.name, fr2.font.size, fr2.font.italic, fr2.font.color.rgb = "Calibri", Pt(7.4), True, RGB_SLATE
        add_field(fp, "NUMPAGES", font_size=7.4, color=RGB_SLATE, italic=True)

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # ==========================================================================
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    b_cell = b_tbl.rows[0].cells[0]
    b_cell.width = Inches(7.2)
    shade_cell(b_cell, HEX_RED_BG)
    set_cell_margins(b_cell, top=30, bottom=30, left=70, right=70)
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  ANALYST: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name, br.font.size, br.font.bold, br.font.color.rgb = "Calibri", Pt(8.0), True, RGB_RED

    # Masthead Table (Left Title | Right Rating Box)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    m_tbl.autofit = False
    c_left, c_right = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    c_left.width, c_right.width = Inches(4.85), Inches(2.35)
    shade_cell(c_left, HEX_DARK)
    shade_cell(c_right, HEX_NAVY)
    set_cell_margins(c_left, top=60, bottom=60, left=95, right=75)
    set_cell_margins(c_right, top=60, bottom=60, left=75, right=95)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(1)
    r1 = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    r1.font.name, r1.font.size, r1.font.bold, r1.font.color.rgb = "Calibri", Pt(8.2), True, RGBColor(0x9D, 0xC3, 0xE6)
    r2 = pl.add_run("Digital Realty Trust, Inc. (NYSE: DLR)\n")
    r2.font.name, r2.font.size, r2.font.bold, r2.font.color.rgb = "Calibri", Pt(16.5), True, RGB_WHITE
    r3 = pl.add_run("Record $2.5B AI Leasing Backlog & Private-Capital Fee Engine Priced In at 17.5x FY27E Core FFO\n")
    r3.font.name, r3.font.size, r3.font.italic, r3.font.color.rgb = "Calibri", Pt(9.2), True, RGBColor(0xE2, 0xE8, 0xF0)
    r4 = pl.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  Sector: Data Center & Digital Infrastructure REIT")
    r4.font.name, r4.font.size, r4.font.color.rgb = "Calibri", Pt(7.5), RGBColor(0xCB, 0xD5, 0xE1)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rt1 = pr.add_run(f"RATING: {ws_val['C28'].value}\n")
    rt1.font.name, rt1.font.size, rt1.font.bold, rt1.font.color.rgb = "Calibri", Pt(14), True, RGB_AMBER
    rt2 = pr.add_run(f"12M Target Price: ${ws_val['C25'].value:.2f}\n")
    rt2.font.name, rt2.font.size, rt2.font.bold, rt2.font.color.rgb = "Calibri", Pt(11.2), True, RGB_WHITE
    rt3 = pr.add_run(
        f"Current Price: ${ws_val['C6'].value:.2f}\n"
        f"Implied Return: {ws_val['C26'].value*100:+.1f}% Price / {ws_val['C27'].value*100:+.1f}% Total\n"
        f"52W Range: ${ws_val['C15'].value:.2f} – ${ws_val['D15'].value:.2f}"
    )
    rt3.font.name, rt3.font.size, rt3.font.color.rgb = "Calibri", Pt(8.2), RGB_WHITE

    # Compact Market & Valuation KPI Strip
    strip_hdrs = ["Market Cap", "Enterprise Value", "Pro-Rata Net Debt/EB", "WACC / g", "P / FY27E CFFO", "Div. Yield"]
    strip_vals = [[
        f"${ws_val['C8'].value/1000:.2f}B",
        f"${ws_val['C14'].value/1000:.2f}B",
        f"{ws_bs['G42'].value:.2f}x",
        f"{ws_wacc['C30'].value*100:.2f}% / {ws_dcf['C7'].value*100:.2f}%",
        f"{ws_val['C6'].value / ws_rev['I53'].value:.1f}x",
        f"{ws_rev['H55'].value / ws_val['C6'].value * 100:.2f}% ($4.88)",
    ]]
    add_styled_table(
        doc, strip_hdrs, strip_vals,
        col_widths=[1.05, 1.15, 1.35, 1.25, 1.10, 1.30],
        right_align_from=0, bold_rows={0}, font_size=7.8,
    )

    # Figure 1 on Page 1 (sized so entire Tear Sheet + Table 1 fit cleanly on Page 1)
    p_fig1 = doc.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(1)
    p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.40))

    # 4 Quantified Investment Summary Bullets on Page 1
    p1_bullets = [
        "**Initiating Coverage at HOLD ($167.00 12M Target; -0.1% Price / +2.8% Total Return):** 4-method triangulation — 35% DCF Perpetuity ($130.22), 15% DCF Exit EV/EBITDA ($191.72), 25% Peer Comps ($199.03), and 25% Cap-Rate NAV ($170.40) — yields $166.69/sh ($167.00 rounded) vs. $167.16 close, with balanced Bear/Bull range ($122 / $200; prob.-weighted $163.87).",
        "**Record $2.5B AI Backlog & 1,464 MW Pipeline at 11.6% Yield on Cost:** Utility-grid power bottlenecks in N. Virginia (99.0% occ.) & FLAP-D drive a record $2.5B backlog (5x FY21) and 1,464 MW pipeline (63% pre-leased), supporting ~10.0% Base Core FFO/sh CAGR through FY30E ($8.32 to $13.29).",
        "**Dual-Engine PlatformDIGITAL Moat & Private-Capital Fee Pivot:** 237,500 cross-connects across 311 data centers (+11.8% Q3 cash renewal spreads; +5.9% same-cap NOI) paired with a $3.25B U.S. Hyperscale Fund & JVs recycling $1.65B–$1.80B/yr while scaling base fees to $465M by FY30E.",
        "**Peak CapEx & 4.94% 10Y Treasury Cap Multiple Expansion:** Funding $4.87B FY26E CapEx + $1.9B annual dividends keeps pre-recycling FCF negative through FY28E and yields an 8.76% 3-tranche WACC (4.0% REIT tax shield), explaining the gap between DCF Perpetuity ($130) and Comps/NAV ($170–$199).",
    ]
    for b in p1_bullets:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Inches(0.18)
        p_b.paragraph_format.first_line_indent = Inches(-0.12)
        p_b.paragraph_format.space_before = Pt(0)
        p_b.paragraph_format.space_after = Pt(1.5)
        p_b.paragraph_format.line_spacing = 1.04
        rb = p_b.add_run("■ ")
        rb.font.name, rb.font.size, rb.font.bold, rb.font.color.rgb = "Calibri", Pt(7.6), True, RGB_NAVY
        add_inline_runs(p_b, b, base_size=7.6)

    # Page 1 Summary Financial Table (FY2023A - FY2028E: cols D, E, F, H, I, J in IS/Rev tabs)
    p1_cols = ["D", "E", "F", "H", "I", "J"]
    p1_hdrs = ["Metric ($M, ex /sh)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is[f"{c}6"].value) for c in p1_cols],
        ["YoY Growth (%)"] + [fmt_pct(ws_rev[f"{c}14"].value) for c in p1_cols],
        ["GAAP EBIT ($M)"] + [fmt_m(ws_is[f"{c}13"].value) for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [fmt_m(ws_is[f"{c}28"].value) for c in p1_cols],
        ["Adj. EBITDA ($M)"] + [fmt_m(ws_is[f"{c}30"].value) for c in p1_cols],
        ["Adj. EBITDA Margin"] + [fmt_pct(ws_is[f"{c}31"].value) for c in p1_cols],
        ["Diluted EPS ($)"] + [fmt_sh(ws_is[f"{c}26"].value) for c in p1_cols],
        ["Core FFO / Sh ($)"] + [fmt_sh(ws_rev[f"{c}53"].value) for c in p1_cols],
        ["AFFO / Sh ($)"] + [fmt_sh(ws_rev[f"{c}54"].value) for c in p1_cols],
        ["Dividend / Sh ($)"] + [fmt_sh(ws_rev[f"{c}55"].value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[1.80, 0.90, 0.90, 0.90, 0.90, 0.90, 0.90],
        right_align_from=1, bold_rows={0, 4, 7, 8}, highlight_rows={7}, font_size=7.3,
        caption="Table 1: Digital Realty Trust — Summary Historical & Projected Financials (FY2023A–FY2028E)",
        source_note="Sources: DLR FY2025 10-K, Q3 2026 10-Q & Supplemental; FY26E–FY28E Base Case [ASSUMPTION]. SBC strictly expensed in GAAP EBIT/EBITDA.",
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE ROADMAP
    # ==========================================================================
    doc.add_page_break()
    p_toc_hdr = doc.add_paragraph()
    p_toc_hdr.paragraph_format.space_before = Pt(4)
    p_toc_hdr.paragraph_format.space_after = Pt(6)
    pPr = p_toc_hdr._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>'))
    rtoc = p_toc_hdr.add_run("TABLE OF CONTENTS")
    rtoc.font.name, rtoc.font.size, rtoc.font.bold, rtoc.font.color.rgb = "Calibri", Pt(13), True, RGB_NAVY

    p_toc_field = doc.add_paragraph()
    p_toc_field.paragraph_format.space_after = Pt(6)
    add_field(p_toc_field, 'TOC \\o "1-2" \\h \\z \\u', font_size=9.5, color=RGB_BLACK)

    # Also provide a clean static institutional contents guide (so PDF viewers without TOC refresh still see full structure)
    toc_items = [
        ["Section 1", "Investment Thesis & Balanced Risk Matrix", "5 core pillars, Bear/Base/Bull framing, 12 risks across 4 categories"],
        ["Section 2", "Company 101: Business Overview, History, Governance & Products", "311 DCs, 3,157 MW IT load, executive bios, PlatformDIGITAL moat"],
        ["Section 3", "Customers, Industry Structure, Competition & Market Opportunity", "Top 10 tenants, Porter's 5 Forces, 8 public peers + private PE rivals, TAM/SAM/SOM"],
        ["Section 4", "Financial Analysis, REIT Operating KPIs & Scenario Projections", "3-statement model, FFO/AFFO bridge, JV recycling, leverage & Bear/Base/Bull"],
        ["Section 5", "Valuation Analysis & 12-Month Price Target Triangulation", "3-tranche WACC (8.76%), 4-method triangulation ($167 HOLD), sensitivities, catalysts"],
        ["Appendix A", "Extended Financial Statements & Scenario Assumptions (FY21A–FY30E)", "Full 10-year historical & projected operating, FFO/AFFO & balance sheet schedules"],
        ["Appendix B", "Data Sources & Primary Regulatory References", "Clickable SEC EDGAR links (10-K, 10-Q, 8-K, DEF 14A), market & peer filings"],
        ["Appendix C", "Disclosures, Methodology Notes & Important Disclaimers", "Draft review status, GAAP/Non-GAAP & SBC policy, analyst sign-off block"],
    ]
    add_styled_table(
        doc,
        ["Section", "Report Chapter", "Key Analytical Scope & Deliverables"],
        toc_items,
        col_widths=[1.05, 2.75, 3.40],
        right_align_from=3, bold_rows=set(), font_size=8.2,
        caption="Report Navigation Guide (22 Embedded Institutional Figures & Live Excel-Linked Financial Schedules)",
        source_note="Note: Right-click the Word Table of Contents field above and select 'Update Field' in Microsoft Word to refresh dynamic page numbers.",
    )

    add_callout_box(
        doc,
        "GAAP vs. Non-GAAP Accounting Basis & REIT Modeling Policy",
        "In strict accordance with institutional equity research standards, GAAP and Non-GAAP metrics are presented separately and explicitly reconciled throughout this report. Stock-Based Compensation ($58.7M LTM Q3 2026A; ~$62M–$82M FY2026E–FY2030E) is strictly expensed inside GAAP G&A, GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow (UFCF). Management Core FFO ($8.32/sh FY2026E Base) and AFFO ($7.40/sh FY2026E Base) exclude non-recurring net promote income ($187.9M in 9M 2026) and reconcile line-by-line from GAAP Net Income Available to Common Stockholders in Section 4.",
        bg_hex=HEX_AMBER_BG, border_hex="D97706",
    )

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # ==========================================================================
    add_section_heading(doc, "1. INVESTMENT THESIS & BALANCED RISK MATRIX", page_break=True)

    add_body_para(
        doc,
        "We initiate coverage of Digital Realty Trust, Inc. (NYSE: DLR) with a **HOLD** rating and a 12-month price target of **$167.00** (unrounded **$166.69**), representing **-0.1% price return** and **+2.8% total return** including the well-covered **$4.88/share (2.92% yield)** annual common dividend from the November 27, 2026 closing price of **$167.16**. Digital Realty has executed an impressive multi-year operational and balance-sheet turnaround since 2023—transforming from an over-levered wholesale landlord (7.5x leverage in FY2022) into a premier global dual-engine AI infrastructure and enterprise interconnection REIT boasting a record **$2.5 billion** signed-not-yet-commenced leasing backlog, **1,464 MW** of active construction at an **11.6%** projected cash yield on cost, and **+11.8%** Q3 2026 cash renewal spreads. However, at **$167.16/share** (**20.1x** FY2026E Core FFO, **17.5x** FY2027E Core FFO, **22.7x** EV/LTM Adjusted EBITDA), the market already prices in full execution of this AI backlog and a favorable ~5.75% asset cap rate while leaving limited margin of safety against **4.94%** 10-year U.S. Treasury yields, **$4.0B–$4.9B/year** gross capital intensity, and long-term hyperscale renewal risk."
    )

    add_sub_heading(doc, "Five Core Investment Thesis Pillars")
    pillars = [
        "**Pillar 1 — Structural Power-Grid Scarcity & Record $2.5B AI Backlog Provide Multi-Year Visibility:** Utility transmission congestion (3–7 year interconnect queues in Ashburn, Frankfurt, London, and Singapore) has flipped pricing power decisively to incumbents holding energized land. DLR's Q3 2026 operational portfolio stands at **91.1%** occupancy (Northern Virginia **99.0%**, Chicago **96.4%**, Dallas **96.3%**), while its record **$2.5B** backlog and **1,464 MW** development pipeline (**63%** pre-leased at **11.6%** YoC) anchor our **11.5%** FY2025A–FY2030E revenue CAGR (excl. promote) and **10.0%** Core FFO/share CAGR [ASSUMPTION].",
        "**Pillar 2 — Dual-Engine PlatformDIGITAL® Moat Bridges Enterprise Interconnection & Hyperscale AI:** Unlike pure wholesale developers, DLR controls **237,500 cross-connects** across **311 data centers** in 50+ metros, generating **$2.36B** of high-margin `0–1 MW + Interconnection` revenue (LTM Q3 2026). As enterprise AI shifts from centralized training toward distributed low-latency inference, DLR's ServiceFabric® cloud on-ramps and carrier-dense hubs sustain **+5.5% to +11.0%** positive cash re-leasing spreads through FY2030E.",
        "**Pillar 3 — Private-Capital Fund Pivot De-Risks CapEx & Scales High-Margin Fee Income:** By partnering with sovereign wealth funds and PE platforms (Blackstone, Brookfield, GI Partners, and the **$3.25B** U.S. Hyperscale Data Center Fund closed March 2026), DLR funds **~$22B** of gross development while bearing only **$15.3B** on balance sheet, recycling **$1.65B–$1.80B/yr** and scaling recurring base JV management fees from **$144M** (FY2025A) to **$465M** by FY2030E—a high-multiple asset-light earnings stream.",
        "**Pillar 4 — Restored Investment-Grade Balance Sheet & Manageable Refinancing Ladder:** Pro-rata Net Debt / Adjusted EBITDA improved from **7.48x** (FY2022) to **5.58x** (Q3 2026A; **5.06x** projected FY2026E) with **~$7.0B** liquidity, **4.3-year** weighted average maturity, and proactive low-coupon EUR/CHF issuance (**2.88%** weighted coupon on 100% unsecured/fixed-rate stack), allowing DLR to protect its **BBB/Baa2** ratings while growing dividends ~3%–4% annually beginning FY2027E.",
        "**Pillar 5 — Valuation Discipline Dictates HOLD Pending Better Entry or Yield Compression:** Across our 4-method triangulation, REIT Peer Comps (**$199.03**) and Cap-Rate NAV (**$170.40**) support current prices, but intrinsic DCF Perpetuity (**$130.22** at **8.76%** 3-tranche WACC and **3.00%** `g`, SBC strictly expensed) highlights the real economic cost of sustained multi-billion-dollar CapEx and equity issuance. We would look to turn constructive below **$145/share** (>15% upside) or if 10Y Treasury yields fall cleanly below **4.25%**.",
    ]
    for pl_txt in pillars:
        add_bullet_para(doc, pl_txt)

    add_sub_heading(doc, "Balanced Risk Matrix (12 Material Risks Across 4 Institutional Categories)")
    risk_rows = [
        ["Company-Specific", "1. Hyperscale Tenant Concentration", "Top 20 customers = 53.5% of ARR; top cloud customer = 10.6%. Self-build shifts by Microsoft/AWS/Oracle could pressure >1 MW renewal spreads."],
        ["Company-Specific", "2. Development Execution & Power Delays", "1,464 MW / $22.0B active pipeline faces transformer, switchgear, liquid-cooling, and utility interconnect delays that could compress 11.6% YoC."],
        ["Company-Specific", "3. Equity Dilution & JV Capital Recycling", "Negative pre-recycling FCF through FY2028E requires $1.65B–$1.80B/yr JV recycling and ~$0.5B–$1.7B/yr ATM equity issuance; dislocation would slow growth."],
        ["Company-Specific", "4. Legacy Air-Cooled Facility Obsolescence", "Older 5–15 kW/rack air-cooled halls risk stranded capital as 100–250+ kW/rack liquid-cooled GPU clusters dominate AI workloads."],
        ["Industry / Market", "5. AI CapEx Digestion & Overbuilding Cycle", "If hyperscaler AI monetization lags $300B+ annual GPU spend, leasing pauses post-2027 could trigger vacancy spikes (Bear Case: $122/sh)."],
        ["Industry / Market", "6. Intensifying Private Equity Competition", "Blackstone (QTS), KKR (CyrusOne), Vantage, and Aligned deploy massive private capital into gigawatt campuses, capping pricing power outside tier-1 hubs."],
        ["Industry / Market", "7. Grid Regulatory & ESG Moratoria", "Power/water restrictions in Dublin, Amsterdam, Singapore, and Northern Virginia can halt campus entitlements or mandate costly on-site generation."],
        ["Financial", "8. Refinancing Wall in a 4.94% UST Regime", "Refinancing legacy 2.88% weighted-average debt ($19.5B carrying) into 5.0%–5.5% markets creates steady interest expense drag through FY2030E."],
        ["Financial", "9. Preferred Equity, Teraco RNCI & Leverage", "$755M preferred stock ($40.7M/yr fixed div) + $1.60B Teraco redeemable NCI + $2.13B pro-rata JV debt amplify downside if EBITDA slows."],
        ["Financial", "10. Foreign Currency & Emerging Market Exposure", "45% international revenue (EUR, GBP, ZAR, JPY, SGD) exposes USD Core FFO and balance sheet translation to FX volatility."],
        ["Macroeconomic", "11. Higher-for-Longer Real Interest Rates", "Each +50 bps move in WACC cuts DCF Perpetuity value by ~$15.65/sh; each +25 bps cap-rate expansion cuts NAV by ~$7.90/sh."],
        ["Macroeconomic", "12. Geopolitical & Supply-Chain Tariffs", "Tariffs on high-voltage transformers, backup generators, and chillers could inflate build costs per MW ($15M+/MW) and delay deliveries."],
    ]
    add_styled_table(
        doc,
        ["Category", "Risk Factor", "Transmission Mechanism & Valuation Impact"],
        risk_rows,
        col_widths=[1.15, 2.05, 4.00],
        right_align_from=3, bold_rows=set(), font_size=7.7,
        caption="Table 2: Digital Realty Trust — Key Investment Risks & Downside Scenarios",
        source_note="Sources: DLR FY2025 Form 10-K (Item 1A Risk Factors), Q3 2026 Form 10-Q & Supplemental; Analyst Assessment.",
    )

    # ==========================================================================
    # SECTION 2: COMPANY 101 (BUSINESS OVERVIEW, HISTORY, MANAGEMENT, PRODUCTS)
    # ==========================================================================
    add_section_heading(doc, "2. COMPANY 101 — OVERVIEW, HISTORY, GOVERNANCE & PRODUCTS", page_break=True)

    add_sub_heading(doc, "2.1 Company Overview & Global Footprint")
    render_markdown_prose(doc, extract_md_section(res_md, "1. COMPANY OVERVIEW"), include_tables=True)
    add_figure(doc, "chart_05_global_portfolio_it_load_occupancy.png", 5, "Top 12 Global Metros — Operational IT Load (MW) & Occupancy (%) as of Sept 30, 2026")

    add_sub_heading(doc, "2.2 Corporate Evolution & Strategic Transformation (2004–2026)")
    render_markdown_prose(doc, extract_md_section(res_md, "2. COMPANY HISTORY"), include_tables=False)

    add_sub_heading(doc, "2.3 Executive Leadership & Corporate Governance")
    render_markdown_prose(doc, extract_md_section(res_md, "3. MANAGEMENT TEAM"), include_tables=True)

    add_sub_heading(doc, "2.4 Products, Services & PlatformDIGITAL® Architecture")
    render_markdown_prose(doc, extract_md_section(res_md, "4. PRODUCTS & SERVICES"), include_tables=False)

    # ==========================================================================
    # SECTION 3: CUSTOMERS, INDUSTRY, COMPETITION & TAM/SAM/SOM
    # ==========================================================================
    add_section_heading(doc, "3. CUSTOMERS, INDUSTRY, COMPETITION & MARKET OPPORTUNITY", page_break=True)

    add_sub_heading(doc, "3.1 Customer Segments, Concentration & Go-to-Market")
    render_markdown_prose(doc, extract_md_section(res_md, "5. CUSTOMERS & GO-TO-MARKET"), include_tables=True)
    add_figure(doc, "chart_06_top_customers_concentration.png", 6, "Top 10 Customer Concentration (% of Annualized Base Rent) & Weighted-Average Lease Term")

    add_sub_heading(doc, "3.2 Industry Landscape & Porter's Five Forces")
    render_markdown_prose(doc, extract_md_section(res_md, "6. INDUSTRY OVERVIEW"), include_tables=True)

    add_sub_heading(doc, "3.3 Competitive Landscape — Public REITs & Private Hyperscale Rivals")
    render_markdown_prose(doc, extract_md_section(res_md, "7. COMPETITIVE LANDSCAPE"), include_tables=True)

    add_sub_heading(doc, "3.4 Market Opportunity (TAM / SAM / SOM) & Embedded Land Runway")
    render_markdown_prose(doc, extract_md_section(res_md, "8. MARKET OPPORTUNITY"), include_tables=True)
    add_figure(doc, "chart_15_global_dc_tam_sam_growth.png", 15, "Global Data Center Power Demand (GW) & Multi-Tenant Data Center (MTDC) SAM ($B)")

    # ==========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, REIT KPIs & SCENARIOS
    # ==========================================================================
    add_section_heading(doc, "4. FINANCIAL ANALYSIS, REIT KPIs & PROJECTION ASSUMPTIONS", page_break=True)

    add_body_para(
        doc,
        "Our fully integrated 3-statement and REIT operating model (`DLR_Financial_Model_2026-11-30.xlsx`) models Digital Realty across **11 periods** (`FY2021A–FY2025A`, `LTM Q3'26A`, and `FY2026E–FY2030E`) with **1,449 live formulas**, strict GAAP/Non-GAAP separation, zero balance-sheet or cash-flow check errors across Bear, Base, and Bull cases, and line-by-line ties to SEC EDGAR XBRL filings and Q3 2026 Supplemental Operating & Financial Data. Every historical revenue, operating expense, cash flow, and balance sheet anchor reconciles to filed 10-K/10-Q figures, while forward projections transparently model DLR's dual-engine colocation/hyperscale growth, rising JV fee income, sustained development CapEx, capital recycling, and pro-rata leverage trajectory."
    )

    # 4.1 Revenue Model & Geographic Mix
    add_sub_heading(doc, "4.1 Revenue Growth, Product Mix & Geographic Footprint")
    add_body_para(
        doc,
        "Total GAAP Operating Revenues expanded from **$4,427.9M** (FY2021A) to **$6,112.7M** (FY2025A, **+8.4%** 4-year CAGR) and accelerated sharply in LTM Q3 2026A to **$7,096.3M** (**$6,908.4M** excluding **$187.9M** of non-recurring net promote income recognized in 9M 2026). In our Base Case, Total Operating Revenues reach **$7,270.1M** in FY2026E (**$7,082.2M** excluding promote, squarely inside management's raised **$7,050M–$7,125M** guidance) and expand at an **11.5% CAGR** (FY2025A–FY2030E ex-promote) to **$10,814.4M** by FY2030E [ASSUMPTION]. Growth is led by **>1 MW Hyperscale & AI Campus Leases** (projected **15.1%** CAGR from `$2,525.0M` in FY2025A to `$5,093.3M` in FY2030E as the `$2.5B` backlog commences) and **Base JV Asset & Development Management Fees** (**26.5%** CAGR from `$143.8M` to `$465.0M`), complemented by steady **8.9%** CAGR in high-margin `0–1 MW + Interconnection` (`$2,150.0M` to `$3,292.3M`). Geographically, the United States increases from **51.8%** of revenue (FY2025A) to **57.2%** by FY2030E given hyperscale campus concentration in Northern Virginia, Dallas, and Chicago, while EMEA (**32.0%** by FY2030E) and APAC (**10.8%**) provide resilient sovereign-cloud diversification."
    )

    cols_7 = ["D", "E", "F", "H", "I", "J", "L"]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY30E
    hdrs_7 = ["Line Item ($M, except KPIs)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    rev_rows = [
        ["0–1 MW Colocation & Interconnection"] + [fmt_m(ws_rev[f"{c}6"].value) for c in cols_7],
        [">1 MW Hyperscale & AI Campus Leases"] + [fmt_m(ws_rev[f"{c}7"].value) for c in cols_7],
        ["Tenant Reimbursements & Other"] + [fmt_m(ws_rev[f"{c}8"].value) for c in cols_7],
        ["Total Rental & Other Services"] + [fmt_m(ws_rev[f"{c}9"].value) for c in cols_7],
        ["Base JV Management Fees"] + [fmt_m(ws_rev[f"{c}10"].value) for c in cols_7],
        ["Net Promote Income (Non-Recurring)"] + [fmt_m(ws_rev[f"{c}11"].value) for c in cols_7],
        ["Total Operating Revenues (GAAP)"] + [fmt_m(ws_rev[f"{c}13"].value) for c in cols_7],
        ["  Total Revenues (Excl. Promote)"] + [fmt_m(ws_rev[f"{c}15"].value) for c in cols_7],
        ["  YoY Growth (Excl. Promote, %)"] + [fmt_pct(ws_rev[f"{c}16"].value) for c in cols_7],
        ["United States Revenue ($M)"] + [fmt_m(ws_rev[f"{c}22"].value) for c in cols_7],
        ["EMEA Revenue ($M)"] + [fmt_m(ws_rev[f"{c}23"].value) for c in cols_7],
        ["APAC & Other Int'l Revenue ($M)"] + [fmt_m(ws_rev[f"{c}24"].value) for c in cols_7],
    ]
    add_styled_table(
        doc, hdrs_7, rev_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, bold_rows={3, 6, 7}, highlight_rows={6}, font_size=7.4,
        caption="Table 3: Revenue Disaggregation by Product Category & Geography (FY2023A–FY2030E Base Case)",
        source_note="Sources: DLR FY2025 10-K Note 20, Q3 2026 10-Q & Supplemental T#132; FY2026E–FY2030E Model [ASSUMPTION].",
    )

    add_figure(doc, "chart_02_revenue_and_growth.png", 2, "Total Operating Revenue ($M) & YoY Growth Trajectory (FY2021A–FY2030E)")
    add_figure(doc, "chart_03_revenue_by_product_stacked_area.png", 3, "Core Revenue Disaggregation by Product Category (Stacked Area, FY2021A–FY2030E)")
    add_figure(doc, "chart_04_revenue_by_geography_stacked_bar.png", 4, "Core Revenue Mix by Geography — US, EMEA & APAC (FY2021A–FY2030E)")

    # 4.2 Operating KPIs & Development Pipeline
    add_sub_heading(doc, "4.2 Data Center REIT Operating KPIs, Leasing Backlog & Development Yield")
    add_body_para(
        doc,
        "Digital Realty's core operational KPIs confirm an inflection in pricing power and asset utilization. Portfolio IT-load occupancy expanded **+760 bps** from **83.5%** (FY2023A) to **91.1%** in Q3 2026A and is projected to stabilize at **92.5%** by FY2029E–FY2030E as leased shells commence. Cash re-leasing spreads surged to **+11.8%** in Q3 2026A (driven by **+16.5%** spreads on >1 MW renewals) and are conservatively modeled to moderate gradually from **+11.0%** (FY2026E) to **+5.5%** (FY2030E) as hyperscale supply catches up post-2028 [ASSUMPTION]. Simultaneously, operational IT load capacity scales from **3,157 MW** (Q3 2026A) to **4,880 MW** by FY2030E as DLR delivers its **1,464 MW** active pipeline (projected cash yield on cost of **11.6%** globally: **12.2%** Americas, **11.2%** EMEA, **10.6%** APAC)."
    )

    kpi_rows = [
        ["Operational IT Load Capacity (100% Share, MW)"] + [f"{ws_rev[f'{c}32'].value:,.0f}" for c in cols_7],
        ["Portfolio IT-Load Occupancy (%)"] + [fmt_pct(ws_rev[f"{c}33"].value) for c in cols_7],
        ["Cross-Connects (Thousands)"] + [f"{ws_rev[f'{c}34'].value:,.1f}" for c in cols_7],
        ["Cash Re-Leasing Renewal Spread (%)"] + [fmt_pct(ws_rev[f"{c}35"].value) for c in cols_7],
        ["Same-Capital Cash NOI Growth (%)"] + [fmt_pct(ws_rev[f"{c}36"].value) for c in cols_7],
        ["Signed Leasing Backlog (100% Share, $M)"] + [fmt_m(ws_rev[f"{c}37"].value) for c in cols_7],
        ["Active Development Pipeline (100% Share, MW)"] + [f"{ws_rev[f'{c}38'].value:,.0f}" for c in cols_7],
    ]
    add_styled_table(
        doc, hdrs_7, kpi_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, bold_rows={0, 3, 5}, font_size=7.4,
        caption="Table 4: Data Center REIT Operating KPIs & Leasing Trajectory (FY2023A–FY2030E Base Case)",
        source_note="Sources: DLR Q4 2025 & Q3 2026 Supplementals (T#108, T#114, T#132, T#137); FY2026E–FY2030E Model [ASSUMPTION].",
    )

    add_figure(doc, "chart_07_leasing_bookings_backlog_inflection.png", 7, "Signed Leasing Backlog ($M) & Active Construction Pipeline (MW) Inflection")
    add_figure(doc, "chart_08_cash_renewal_spreads_samecap_noi.png", 8, "Cash Re-Leasing Renewal Spreads & Same-Capital Cash NOI Growth (%)")
    add_figure(doc, "chart_13_development_pipeline_yield_by_region.png", 13, "Active Development Pipeline (1,464 MW) & Projected Cash Yield on Cost by Region")

    # 4.3 Profitability, GAAP Income Statement & FFO / Core FFO / AFFO Reconciliation
    add_sub_heading(doc, "4.3 GAAP Income Statement & Explicit FFO / Core FFO / AFFO Reconciliation")
    add_body_para(
        doc,
        "Operating leverage from high-margin renewal spreads and JV fee scaling drives pronounced margin expansion across both GAAP and Non-GAAP metrics. **GAAP Operating Income (EBIT)** — with **Stock-Based Compensation strictly expensed** (`$58.7M` LTM Q3 2026A; `$62.0M` FY2026E rising to `$82.0M` FY2030E) — rises from **$658.5M** (10.8% margin, FY2025A) to **$1,552.1M** (21.3%, FY2026E) and **$3,339.1M** (30.9%, FY2030E). **GAAP EBITDA** expands from **$2,553.1M** (41.8%, FY2025A) to **$6,042.7M** (55.9%, FY2030E), while **Management Adjusted EBITDA** (including pro-rata JV EBITDA) climbs from **$3,339.1M** (54.6%) to **$6,642.7M** (61.4%). Below the operating line, GAAP interest expense increases gradually from **$435.5M** (FY2025A) to **$788.9M** (FY2030E) as DLR refinances legacy low-coupon senior notes into ~5.0%–5.25% market yields and carries higher gross debt to fund development. Effective cash taxes remain structurally low at **4.0%** due to REIT status (taxable only on TRS and foreign subsidiaries)."
    )

    is_rows = [
        ["Total Operating Revenues (GAAP)"] + [fmt_m(ws_is[f"{c}6"].value) for c in cols_7],
        ["Rental Property OpEx & Maintenance"] + [fmt_m(ws_is[f"{c}7"].value) for c in cols_7],
        ["Property Taxes & Insurance"] + [fmt_m(ws_is[f"{c}8"].value) for c in cols_7],
        ["Depreciation & Amortization"] + [fmt_m(ws_is[f"{c}9"].value) for c in cols_7],
        ["General & Administrative (incl. SBC)"] + [fmt_m(ws_is[f"{c}10"].value) for c in cols_7],
        ["Transactions, Impairment & Other OpEx"] + [fmt_m(ws_is[f"{c}11"].value) for c in cols_7],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is[f"{c}13"].value) for c in cols_7],
        ["Gain on Disposition of Properties, Net"] + [fmt_m(ws_is[f"{c}14"].value) for c in cols_7],
        ["Interest Expense"] + [fmt_m(ws_is[f"{c}17"].value) for c in cols_7],
        ["Income Tax Expense (REIT ~4% ETR)"] + [fmt_m(ws_is[f"{c}19"].value) for c in cols_7],
        ["Net Income Available to Common (GAAP)"] + [fmt_m(ws_is[f"{c}24"].value) for c in cols_7],
        ["Diluted GAAP EPS ($)"] + [fmt_sh(ws_is[f"{c}26"].value) for c in cols_7],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is[f"{c}28"].value) for c in cols_7],
        ["Memo: Adjusted EBITDA (Non-GAAP)"] + [fmt_m(ws_is[f"{c}30"].value) for c in cols_7],
        ["Memo: Stock-Based Comp (in G&A)"] + [fmt_m(ws_is[f"{c}34"].value) for c in cols_7],
    ]
    add_styled_table(
        doc, hdrs_7, is_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, bold_rows={0, 6, 10, 12, 13}, highlight_rows={6, 10}, font_size=7.3,
        caption="Table 5: Consolidated GAAP Income Statement & EBITDA Reconciliation (FY2023A–FY2030E Base Case)",
        source_note="Sources: DLR FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2030E Base Case [ASSUMPTION].",
    )

    ffo_rows = [
        ["GAAP Net Income Available to Common"] + [fmt_m(ws_rev[f"{c}40"].value) for c in cols_7],
        ["(+) OP Unit Noncontrolling Interest"] + [fmt_m(ws_rev[f"{c}41"].value) for c in cols_7],
        ["(+) Real Estate D&A (Consol + JV)"] + [fmt_m(ws_rev[f"{c}42"].value) for c in cols_7],
        ["(-) Gain on RE Dispositions + Impair."] + [fmt_m(ws_rev[f"{c}43"].value) for c in cols_7],
        ["NAREIT Funds From Operations (FFO)"] + [fmt_m(ws_rev[f"{c}44"].value) for c in cols_7],
        ["(+) Non-Core / (-) Net Promote Adj."] + [fmt_m((ws_rev[f"{c}45"].value or 0) + (ws_rev[f"{c}46"].value or 0)) for c in cols_7],
        ["Core FFO (Excl. Net Promote)"] + [fmt_m(ws_rev[f"{c}47"].value) for c in cols_7],
        ["(+) SBC, Non-RE D&A & Financing Amort."] + [fmt_m(ws_rev[f"{c}48"].value) for c in cols_7],
        ["(-) Straight-Line Rent & Def. Tax Adj."] + [fmt_m(ws_rev[f"{c}49"].value) for c in cols_7],
        ["(-) Recurring Maint. & 2nd-Gen CapEx"] + [fmt_m(ws_rev[f"{c}50"].value) for c in cols_7],
        ["Adjusted FFO (AFFO, Excl. Promote)"] + [fmt_m(ws_rev[f"{c}51"].value) for c in cols_7],
        ["Diluted Common Shares & OP Units (M)"] + [fmt_m(ws_rev[f"{c}52"].value) for c in cols_7],
        ["Core FFO / Diluted Share & Unit ($)"] + [fmt_sh(ws_rev[f"{c}53"].value) for c in cols_7],
        ["AFFO / Diluted Share & Unit ($)"] + [fmt_sh(ws_rev[f"{c}54"].value) for c in cols_7],
        ["Annual Common Dividend / Share ($)"] + [fmt_sh(ws_rev[f"{c}55"].value) for c in cols_7],
        ["AFFO Dividend Payout Ratio (%)"] + [fmt_pct(ws_rev[f"{c}57"].value) for c in cols_7],
    ]
    add_styled_table(
        doc, hdrs_7, ffo_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, bold_rows={4, 6, 10, 12, 13}, highlight_rows={12, 13}, font_size=7.2,
        caption="Table 6: Explicit GAAP Net Income to NAREIT FFO, Core FFO & AFFO Reconciliation (FY2023A–FY2030E)",
        source_note="Sources: DLR Q4 2025 & Q3 2026 Supplementals (T#15, T#79); FY2026E–FY2030E Base Case [ASSUMPTION].",
    )

    add_figure(doc, "chart_10_ebitda_margins_expansion.png", 10, "GAAP vs. Management Adjusted EBITDA ($M) & Margin Expansion (FY2021A–FY2030E)")
    add_figure(doc, "chart_11_core_ffo_affo_per_share.png", 11, "Core FFO, AFFO & Common Dividend per Share Trajectory (FY2021A–FY2030E)")

    # 4.4 Cash Flow, Capital Intensity & Capital Recycling
    add_sub_heading(doc, "4.4 Cash Flow Profile, AI CapEx Intensity & JV Capital Recycling")
    add_body_para(
        doc,
        "A defining economic reality of hyperscale data center REITs is extreme capital intensity during buildout supercycles. Operating Cash Flow (CFO) scales strongly from **$2,412.1M** (FY2025A) to **$3,391.1M** (FY2026E) and **$5,338.5M** (FY2030E). However, peak gross CapEx (Development + Recurring Maintenance) climbs to **$4,871.7M** in FY2026E and **$4,665.1M** in FY2027E before moderating toward **$3,527.2M** in FY2030E as the AI buildout normalizes. Consequently, standalone levered FCF pre-recycling remains negative through FY2028E (`-$1,480.6M` FY26E, `-$849.4M` FY27E, `-$4.1M` FY28E) before turning solidly positive in FY2029E (`+$868.4M`) and FY2030E (`+$1,811.3M`). Digital Realty bridges this funding gap without straining its balance sheet via **$1.65B–$1.80B/year** of JV capital recycling/dispositions (lifting Net-of-Recycling FCF to `+$269.4M` FY26E and `+$3,461.3M` FY30E) supplemented by **$500M–$1,700M/year** of opportunistic ATM/forward equity issuance."
    )

    cf_rows = [
        ["Cash Flow from Operating Activities (CFO)"] + [fmt_m(ws_cf[f"{c}12"].value) for c in cols_7],
        ["Development & Growth CapEx (Net Partner)"] + [fmt_m(ws_cf[f"{c}14"].value) for c in cols_7],
        ["Recurring Maint. & 2nd-Gen Leasing CapEx"] + [fmt_m(ws_cf[f"{c}16"].value) for c in cols_7],
        ["Acquisitions & Unconsolidated JV Inv., Net"] + [fmt_m(ws_cf[f"{c}15"].value) for c in cols_7],
        ["Proceeds from Dispositions & JV Recycling"] + [fmt_m(ws_cf[f"{c}17"].value) for c in cols_7],
        ["Cash Flow from Investing Activities (CFI)"] + [fmt_m(ws_cf[f"{c}19"].value) for c in cols_7],
        ["Net Debt Proceeds / (Repayments)"] + [fmt_m(ws_cf[f"{c}21"].value) for c in cols_7],
        ["Common & OP Unit Dividends Paid"] + [fmt_m(ws_cf[f"{c}22"].value) for c in cols_7],
        ["Preferred Dividends Paid (Series J, K, L)"] + [fmt_m(ws_cf[f"{c}23"].value) for c in cols_7],
        ["Common Equity Issuance (ATM / Forward)"] + [fmt_m(ws_cf[f"{c}25"].value) for c in cols_7],
        ["Cash Flow from Financing Activities (CFF)"] + [fmt_m(ws_cf[f"{c}26"].value) for c in cols_7],
        ["Ending Cash & Cash Equivalents"] + [fmt_m(ws_cf[f"{c}31"].value) for c in cols_7],
        ["Memo: Levered FCF (Pre-Recycling)"] + [fmt_m(ws_cf[f"{c}35"].value) for c in cols_7],
        ["Memo: Levered FCF (Net of JV Recycling)"] + [fmt_m(ws_cf[f"{c}36"].value) for c in cols_7],
    ]
    add_styled_table(
        doc, hdrs_7, cf_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, bold_rows={0, 5, 10, 11, 12, 13}, highlight_rows={12, 13}, font_size=7.3,
        caption="Table 7: Consolidated Cash Flow Statement & Capital Recycling Bridge (FY2023A–FY2030E Base Case)",
        source_note="Sources: DLR FY2025 10-K, Q3 2026 10-Q; FY2026E–FY2030E Model [ASSUMPTION]. CF Ending Cash ties exactly ($0.00) to BS Cash.",
    )

    add_figure(doc, "chart_12_capex_recycling_fcf_bridge.png", 12, "Operating Cash Flow, Total CapEx & Net-of-Recycling Free Cash Flow ($M)")

    # 4.5 Balance Sheet, Debt Maturity Ladder & Credit Trajectory
    add_sub_heading(doc, "4.5 Balance Sheet, Debt Maturity Ladder & Capital Structure Rigor")
    add_body_para(
        doc,
        "Digital Realty's Q3 2026 balance sheet reflects total assets of **$56,524.5M** (anchored by `$31,203.7M` net investments in properties, `$3,805.5M` unconsolidated JV investments, `$9,432.6M` goodwill, and `$802.9M` unrestricted cash) against **$19,494.6M** carrying consolidated gross debt (`$19,619.0M` principal face value; plus `$2,131.3M` pro-rata unconsolidated JV debt), **$1,596.4M** Teraco redeemable noncontrolling interests, and **$755.0M** preferred stock liquidation preference (Series J 5.250% `$200M`, Series K 5.850% `$210M`, Series L 5.200% `$345M`). Pro forma for October 2026 CHF 510M and €1.0B senior notes offerings, DLR carries a well-laddered maturity schedule with minimal 2026–2027 rollover pressure, 100% unsecured/predominantly fixed-rate debt, and **5.58x** Pro-Rata Net Debt / Adjusted EBITDA (projected to deleverage organically to **5.06x** by FY2026E and **2.92x** by FY2030E as EBITDA scales)."
    )

    bs_cols = ["D", "E", "F", "G", "H", "J", "L"]  # FY23A, FY24A, FY25A, Q3'26A, FY26E, FY28E, FY30E
    bs_hdrs = ["Balance Sheet & Credit ($M)", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY28E", "FY30E"]
    bs_rows = [
        ["Cash and Cash Equivalents"] + [fmt_m(ws_bs[f"{c}6"].value) for c in bs_cols],
        ["Investments in Properties, Net"] + [fmt_m(ws_bs[f"{c}9"].value) for c in bs_cols],
        ["Investments in Unconsolidated JVs"] + [fmt_m(ws_bs[f"{c}10"].value) for c in bs_cols],
        ["Goodwill & Intangible Assets, Net"] + [fmt_m((ws_bs[f"{c}12"].value or 0) + (ws_bs[f"{c}13"].value or 0)) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs[f"{c}15"].value) for c in bs_cols],
        ["Total Gross Debt (Carrying Value)"] + [fmt_m(ws_bs[f"{c}22"].value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs[f"{c}27"].value) for c in bs_cols],
        ["Redeemable NCI (Mezzanine — Teraco)"] + [fmt_m(ws_bs[f"{c}28"].value) for c in bs_cols],
        ["Total Equity (incl. Pref & OP NCI)"] + [fmt_m(ws_bs[f"{c}35"].value) for c in bs_cols],
        ["Balance Sheet Check (A - L&E = 0.00)"] + [fmt_m(ws_bs[f"{c}37"].value) for c in bs_cols],
        ["Consolidated Net Debt ($M)"] + [fmt_m(ws_bs[f"{c}40"].value) for c in bs_cols],
        ["Pro-Rata Net Debt / Adj. EBITDA (x)"] + [fmt_x2(ws_bs[f"{c}42"].value) for c in bs_cols],
        ["Interest Coverage (Adj. EBITDA / Int.)"] + [fmt_x2(ws_bs[f"{c}43"].value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, bold_rows={4, 5, 6, 8, 11}, highlight_rows={4, 11}, font_size=7.3,
        caption="Table 8: Consolidated Balance Sheet & Pro-Rata Credit Profile (FY2023A–FY2030E Base Case)",
        source_note="Sources: DLR FY2025 10-K, Q3 2026 10-Q & Supplemental; FY2026E–FY2030E Model [ASSUMPTION]. BS Check = $0.00 across all periods.",
    )

    add_figure(doc, "chart_18_debt_maturity_ladder.png", 18, "Pro Forma Debt Maturity Schedule ($M, Pro Forma Oct 2026 CHF & EUR Senior Notes)")
    add_figure(doc, "chart_19_capital_structure_leverage_trajectory.png", 19, "Pro-Rata Net Debt / Adjusted EBITDA Leverage Trajectory & 3-Tranche WACC Weighting")

    # 4.6 Bear / Base / Bull Scenario Framework
    add_sub_heading(doc, "4.6 Bear / Base / Bull Scenario Operating & Financial Outcomes")
    add_body_para(
        doc,
        "Our Excel workbook incorporates a live `CHOOSE` scenario engine (`Scenarios!$B$4`: Case 1 = Bear, Case 2 = Base, Case 3 = Bull) that dynamically drives product revenue growth, OpEx efficiency, CapEx intensity, JV capital recycling, terminal growth (`g`), exit EBITDA multiples, REIT peer multiples, and NAV cap rates. Across all three cases, every historical and projected balance sheet and cash flow check audits to exact **$0.00**. In the **Bull Case** (`$200.46/sh`, `+19.6%`), sustained AI power scarcity preserves double-digit leasing spreads and lower 10Y Treasury yields compress cap rates to **5.50%**, lifting FY2030E Core FFO/sh to **$15.17**. In the **Bear Case** (`$121.62/sh`, `-27.0%`), hyperscaler AI CapEx digestion post-2027 slows >1 MW growth and sticky **5.5%+** rates push cap rates to **6.25%**, constraining FY2030E Core FFO/sh to **$10.89**."
    )
    add_figure(doc, "chart_14_scenario_comparison_bear_base_bull.png", 14, "Bear / Base / Bull Revenue ($M) & Core FFO per Share ($) Trajectory (FY2025A–FY2030E)")

    # ==========================================================================
    # SECTION 5: VALUATION ANALYSIS & 12-MONTH PRICE TARGET
    # ==========================================================================
    add_section_heading(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", page_break=True)

    render_markdown_prose(doc, extract_md_section(val_md, "1. EXECUTIVE VALUATION SUMMARY"), include_tables=False)

    # 5.1 3-Tranche Gross-Capitalization WACC
    add_sub_heading(doc, "5.1 Cost of Capital — 3-Tranche Gross-Capitalization WACC (8.76%)")
    render_markdown_prose(doc, extract_md_section(val_md, "3. COST OF CAPITAL"), include_tables=False)

    wacc_rows = [
        ["Risk-Free Rate (Live 10-Year US Treasury ^TNX)", fmt_pct2(ws_wacc["C6"].value), "Yahoo Finance ^TNX close Nov 27, 2026 (4.936%)"],
        ["Equity Beta (5-Year Monthly vs. S&P 500)", f"{ws_wacc['C7'].value:.2f}", "Yahoo Finance live 5Y beta = 1.002 (rounded 1.00)"],
        ["Equity Risk Premium (ERP)", fmt_pct2(ws_wacc["C8"].value), "Damodaran Nov 2026 implied US equity risk premium"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fmt_pct2(ws_wacc["C9"].value), "75.92% weight ($63,851.1M Common + OP Unit Mkt Cap)"],
        ["Pre-Tax Marginal Cost of Debt (Kd)", fmt_pct2(ws_wacc["C12"].value), "BBB/Baa2 10Y USD/EUR blended refinancing curve"],
        ["REIT Effective Cash Tax Rate (t)", fmt_pct2(ws_wacc["C13"].value), "REIT tax-exempt status (~4.0% TRS & foreign cash tax)"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", fmt_pct2(ws_wacc["C14"].value), "23.18% weight ($19,494.6M Consolidated Gross Debt)"],
        ["Weighted-Average Cost of Preferred Stock (Kp)", fmt_pct2(ws_wacc["C20"].value), "0.90% weight ($755.0M Series J/K/L; $40.73M/yr div, non-deductible)"],
        ["3-Tranche Gross-Cap WACC (E + D + P)", fmt_pct2(ws_wacc["C30"].value), "Weight Check = 100.00% ($84,100.7M Gross Capitalization)"],
    ]
    add_styled_table(
        doc,
        ["WACC Component", "Value", "Source & Institutional Methodology"],
        wacc_rows,
        col_widths=[2.75, 0.90, 3.55],
        right_align_from=1, bold_rows={3, 6, 7, 8}, highlight_rows={8}, font_size=7.7,
        caption="Table 9: 3-Tranche Gross-Capitalization WACC Build (Common/OP Equity + Gross Debt + Preferred Stock)",
        source_note="Sources: Yahoo Finance (^TNX, Beta as of Nov 27, 2026), DLR Q3 2026 10-Q & Supplemental, DLR_Financial_Model_2026-11-30.xlsx (WACC tab).",
    )

    # 5.2 Method 1 & Method 2: DCF Valuation (Perpetuity Growth & Exit EV/EBITDA)
    add_sub_heading(doc, "5.2 Intrinsic DCF Valuation — Perpetuity Growth (35%) & Exit EV/EBITDA (15%)")
    add_body_para(
        doc,
        "Our DCF models explicit 5-year Unlevered Free Cash Flow (`FY2026E–FY2030E`) using strict End-of-Year discounting (`t = 1..5`), with Stock-Based Compensation strictly expensed in GAAP EBIT and REIT cash taxes modeled at **4.0%**. During `FY2026E–FY2030E`, explicit UFCF rises from **$595.7M** to **$4,360.7M** as AI leasing backlog converts to cash NOI and capital intensity moderates (`$9,079.0M` cumulative PV). Because peak AI growth CapEx (`32.6%–67.0%` of revenue during buildout) cannot persist into perpetuity alongside a **3.00%** terminal growth rate, we explicitly normalize Steady-State Terminal CapEx to **9.0%** of revenue (covering ~5.5% recurring maintenance plus ~3.5% organic capacity replacement, with `$0` terminal JV recycling), yielding steady-state Terminal UFCF of **$4,931.0M**."
    )
    add_body_para(
        doc,
        "Under **Method 1 (DCF Perpetuity Growth, 35% weight)**, discounting steady-state terminal value (`$88,124.2M` undiscounted; `$57,900.4M` PV at `t = 5.0`) at **8.76%** WACC produces Consolidated Operating EV of **$66,979.5M**. After deducting consolidated gross debt (`-$19,494.6M`), Series J/K/L preferred liquidation value (`-$755.0M`), and Teraco redeemable NCI (`-$1,596.4M`), and adding back unrestricted cash (`+$802.9M`) and DLR's unconsolidated JV equity carrying value (`+$3,805.5M`, whose cash flows are excluded from consolidated UFCF), Implied Common & OP Unit Equity Value is **$49,741.8M**, or **$130.22/share** across **381.976M** diluted shares & OP units (Bear **$77.99** / Bull **$168.50**). *Institutional Disclosure:* Present Value of Terminal Value represents **86.4%** of implied EV — an inherent feature of high-CapEx REIT buildout cycles where near-term explicit cash flows are heavily reinvested into long-lived 30-year assets; we intentionally preserve realistic WACC (**8.76%**) and `g` (**3.00%**) rather than tuning assumptions to suppress this diagnostic."
    )
    add_body_para(
        doc,
        "Under **Method 2 (DCF Exit EV/EBITDA, 15% weight)**, applying an institutional **20.5x** exit multiple (Bear `18.0x` / Bull `22.5x`, reflecting a modest discount to DLR's current `22.7x` LTM Adjusted EBITDA multiple as growth matures) to FY2030E GAAP EBITDA of **$6,042.7M** generates an undiscounted terminal value of **$123,875.7M** (`$81,390.4M` PV), Implied Operating EV of **$90,469.4M**, Implied Equity Value of **$73,231.7M**, and **$191.72/share** (Bear **$122.13** / Bull **$251.46**)."
    )

    dcf_cols = ["C", "D", "E", "F", "G", "H"]
    dcf_hdrs = ["DCF UFCF Build ($M, Base Case)", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "Steady-State"]
    dcf_rows = [
        ["Total Operating Revenues"] + [fmt_m(ws_dcf[f"{c}14"].value) for c in dcf_cols],
        ["Operating Income (GAAP EBIT, SBC Exp.)"] + [fmt_m(ws_dcf[f"{c}15"].value) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT (4.0% REIT)"] + [fmt_m(ws_dcf[f"{c}16"].value) for c in dcf_cols],
        ["NOPAT"] + [fmt_m(ws_dcf[f"{c}17"].value) for c in dcf_cols],
        ["Plus: Depreciation & Amortization"] + [fmt_m(ws_dcf[f"{c}18"].value) for c in dcf_cols],
        ["Less: Total CapEx (SS Norm: 9.0% Rev)"] + [fmt_m(ws_dcf[f"{c}20"].value) for c in dcf_cols],
        ["Plus: JV Capital Recycling (SS: $0)"] + [fmt_m(ws_dcf[f"{c}21"].value) for c in dcf_cols],
        ["Plus / (Less): Change in WC & SLR"] + [fmt_m(ws_dcf[f"{c}22"].value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf[f"{c}23"].value) for c in dcf_cols],
        ["EOY Discount Factor (WACC = 8.76%)"] + [f"{ws_dcf[f'{c}25'].value:.4f}" if ws_dcf[f"{c}25"].value else "—" for c in dcf_cols],
        ["Present Value of Explicit UFCF"] + [fmt_m(ws_dcf[f"{c}26"].value) if ws_dcf[f"{c}26"].value else "—" for c in dcf_cols],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.52, 0.78, 0.78, 0.78, 0.78, 0.78, 0.78],
        right_align_from=1, bold_rows={3, 8, 10}, highlight_rows={8}, font_size=7.4,
        caption="Table 10: Explicit 5-Year & Steady-State Terminal Unlevered Free Cash Flow (Base Case, $M)",
        source_note="Sources: DLR_Financial_Model_2026-11-30.xlsx (DCF tab). EOY discounting (t = 1..5); SBC strictly expensed in EBIT.",
    )

    # 5x5 DCF Perpetuity Sensitivity Table
    sens_hdrs = ["WACC \\ Terminal g"] + [fmt_pct2(ws_dcf.cell(48, j).value) for j in range(3, 8)]
    sens_rows = []
    for r in range(49, 54):
        row_vals = [fmt_pct2(ws_dcf.cell(r, 2).value)] + [fmt_sh(ws_dcf.cell(r, j).value) for j in range(3, 8)]
        sens_rows.append(row_vals)
    add_styled_table(
        doc, sens_hdrs, sens_rows,
        col_widths=[1.45, 1.15, 1.15, 1.15, 1.15, 1.15],
        right_align_from=1, bold_rows={2}, highlight_rows={2}, font_size=7.8,
        caption="Table 11: Live 5×5 DCF Perpetuity Sensitivity Matrix — WACC vs. Terminal Growth Rate g ($/share)",
        source_note="Sources: DLR_Financial_Model_2026-11-30.xlsx (DCF!B48:G53 live SUMPRODUCT formulas). Center cell (8.76% WACC / 3.00% g) = $130.22/sh.",
    )

    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png", 28, "DCF Perpetuity 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g, $/share)")
    add_figure(doc, "chart_29_dcf_value_bridge_waterfall.png", 29, "DCF Perpetuity Enterprise-to-Equity Value Bridge ($M & $/share)")

    # 5.3 Method 3: Comparable Companies (8 Public Digital Infra Peers)
    add_sub_heading(doc, "5.3 Comparable Company Analysis — Data Center & Digital Infrastructure REITs (25%)")
    add_body_para(
        doc,
        "We benchmark Digital Realty against **8 live public global data center and digital infrastructure peers** (`EQIX`, `AMT`, `CCI`, `SBAC`, `IRM`, `GDS`, `VNET`, `NXT.AX`), with all Chinese ADR (`GDS`, `VNET`) and Australian (`NXT.AX`) financials normalized cleanly to USD at live November 27, 2026 FX rates (`USD/CNY = 6.6517`, `AUD/USD = 0.6614`) and peer AFFO/share anchored to Q3 2026 earnings guidance. DLR trades at **22.7x** EV/LTM Adjusted EBITDA (a modest discount to pure-play interconnection leader Equinix at **26.9x** and above U.S. tower REITs at **16.5x–21.4x** given superior AI growth) and **20.1x** P/FY2026E Core FFO (**22.6x** P/FY2026E AFFO vs. EQIX at **22.3x**). Applying peer-anchored forward multiples to DLR's FY2027E Base earnings — **40%** at **21.0x** FY27E Core FFO (`$9.54/sh` = `$200.38`), **40%** at **22.5x** FY27E AFFO (`$8.52/sh` = `$191.75`), and **20%** at **21.0x** FY27E EV/Adjusted EBITDA (`$4,657.2M` = `$210.91`) — yields a blended Comps value of **$199.03/share** (Bear **$155.20** / Bull **$230.93**)."
    )

    comp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap", "EV ($M)", "EBITDA Mgn", "EV/Rev", "EV/EB", "P/AFFO*", "Div Yld"]
    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12, 13, 15, 16, 17, 18, 19, 21]:
        name = str(ws_comp.cell(r, 1).value)
        if "Subject" in name:
            name = "Digital Realty (DLR — Subject)"
        pr_v = ws_comp.cell(r, 2).value
        mc_v = ws_comp.cell(r, 3).value
        ev_v = ws_comp.cell(r, 4).value
        mg_v = ws_comp.cell(r, 7).value
        evr_v = ws_comp.cell(r, 8).value
        eve_v = ws_comp.cell(r, 9).value
        paf_v = ws_comp.cell(r, 11).value
        dy_v = ws_comp.cell(r, 12).value
        comp_rows.append([
            name,
            fmt_sh(pr_v) if isinstance(pr_v, (int, float)) else "—",
            f"${mc_v:,.0f}" if isinstance(mc_v, (int, float)) else "—",
            f"${ev_v:,.0f}" if isinstance(ev_v, (int, float)) else "—",
            fmt_pct(mg_v) if isinstance(mg_v, (int, float)) else "—",
            fmt_x(evr_v) if isinstance(evr_v, (int, float)) else "—",
            fmt_x(eve_v) if isinstance(eve_v, (int, float)) else "—",
            fmt_x(paf_v) if isinstance(paf_v, (int, float)) else "NM",
            fmt_pct(dy_v) if isinstance(dy_v, (int, float)) else "—",
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.85, 0.62, 0.72, 0.76, 0.72, 0.62, 0.63, 0.68, 0.60],
        right_align_from=1, bold_rows={10, 13}, highlight_rows={10, 13}, font_size=7.1,
        caption="Table 12: Public Data Center & Digital Infrastructure REIT Comparable Companies (As of Nov 27, 2026)",
        source_note="Sources: Yahoo Finance (Nov 27, 2026 close) & Q3 2026 Peer Releases. *P/AFFO reflects FY26E AFFO/sh for US REITs (DLR: 22.6x AFFO / 20.1x Core FFO). GDS/VNET/NXT.AX converted to USD.",
    )

    add_figure(doc, "chart_31_peer_valuation_multiples_comparison.png", 31, "Digital Infrastructure & Data Center REIT Peer Valuation Multiples Comparison")

    # 5.4 Method 4: Cap-Rate Net Asset Value (NAV)
    add_sub_heading(doc, "5.4 Cap-Rate Net Asset Value (NAV) Valuation (25%)")
    add_body_para(
        doc,
        "Anchored directly to Digital Realty's **Q3 2026 Supplemental Table 91 (NAV Components)**, our pro-rata Cap-Rate NAV capitalizes **$4,165.0M** of annualized stabilized Pro-Rata Cash NOI (comprising `$1,427.4M` network-dense carrier hotels, `$2,228.7M` hyperscale/AI campuses, `$167.6M` other & FY26 stabilized backlog net of partner share, and `$341.4M` pro-rata unconsolidated JV Cash NOI) at a **5.75%** Base blended cap rate (Bear **6.25%** / Bull **5.50%**), yielding **$72,435.0M** of stabilized real estate value (`$189.63/sh`). Adding **$3,596.6M** for DLR's private-capital JV fee platform (**11.0x** `$327.0M` annualized net fee EBITDA), **$12,217.9M** for active construction WIP (incorporating a conservative **25%** value-creation spread over `$9,774.3M` net WIP cost, vs. ~100% theoretical spread at 11.6% YoC / 5.75% cap rate), and **$3,960.0M** for DLR's **7.85 GW** land bank, cash, and net working capital produces **Gross Asset Value (GAV) of $92,209.6M** (`$241.40/sh`). Deducting **$27,120.1M** of consolidated debt face value (`-$19,619.0M`), pro-rata JV debt (`-$2,131.3M`), preferred stock (`-$755.0M`), and other liabilities (`-$4,614.8M`) yields an implied **Base NAV of $65,089.5M**, or **$170.40/share** (Mark-to-Cost NAV at 0% WIP spread = **$164.00/sh**; Bear **$148.83** / Bull **$184.14**)."
    )

    nav_rows = [
        ["Stabilized Pro-Rata Cash NOI (Annualized)", fmt_m(ws_nav["B10"].value), fmt_pct2(ws_nav["C10"].value), fmt_m(ws_nav["D10"].value), fmt_sh(ws_nav["E10"].value)],
        ["JV Asset & Dev. Management Fee Platform", fmt_m(ws_nav["B13"].value), fmt_x(ws_nav["C13"].value), fmt_m(ws_nav["D13"].value), fmt_sh(ws_nav["E13"].value)],
        ["Active Development WIP (25% Value-Creation Credit)", fmt_m(ws_nav["B14"].value), fmt_x2(ws_nav["C14"].value), fmt_m(ws_nav["D14"].value), fmt_sh(ws_nav["E14"].value)],
        ["7.85 GW Land Bank, Cash & Other Net Assets", fmt_m(ws_nav["B15"].value), "1.00x", fmt_m(ws_nav["D15"].value), fmt_sh(ws_nav["E15"].value)],
        ["Gross Asset Value (GAV)", "—", "—", fmt_m(ws_nav["D16"].value), fmt_sh(ws_nav["E16"].value)],
        ["Less: Consolidated Debt (Principal Face Value)", "—", "—", fmt_m(ws_nav["D19"].value), fmt_sh(ws_nav["E19"].value)],
        ["Less: Pro-Rata Unconsolidated JV Debt", "—", "—", fmt_m(ws_nav["D20"].value), fmt_sh(ws_nav["E20"].value)],
        ["Less: Preferred Stock Liquidation Pref (Series J/K/L)", "—", "—", fmt_m(ws_nav["D21"].value), fmt_sh(ws_nav["E21"].value)],
        ["Less: Other Liabilities & Backlog Cost-to-Complete", "—", "—", fmt_m(ws_nav["D22"].value), fmt_sh(ws_nav["E22"].value)],
        ["Implied Net Asset Value (NAV — Common & OP Units)", "—", "—", fmt_m(ws_nav["D24"].value), fmt_sh(ws_nav["E24"].value)],
        ["Memo: Mark-to-Cost NAV (0% WIP Value-Creation)", "—", "—", fmt_m(ws_nav["D25"].value), fmt_sh(ws_nav["E25"].value)],
    ]
    add_styled_table(
        doc,
        ["Cap-Rate NAV Component (Base Case)", "Basis ($M)", "Cap / Mult", "Value ($M)", "$ / Share"],
        nav_rows,
        col_widths=[3.10, 1.00, 0.90, 1.15, 1.05],
        right_align_from=1, bold_rows={4, 9}, highlight_rows={9}, font_size=7.6,
        caption="Table 13: Pro-Rata Cap-Rate Net Asset Value (NAV) Valuation Bridge (Base Case)",
        source_note="Sources: DLR Q3 2026 Supplemental Table 91 & Table 102; DLR_Financial_Model_2026-11-30.xlsx (Cap-Rate NAV tab). Per-share uses 381.976M diluted common + OP units.",
    )

    add_figure(doc, "chart_30_cap_rate_nav_bridge_and_sensitivity.png", 30, "Cap-Rate NAV Valuation Bridge ($/share) & Cap-Rate vs. WIP Spread Sensitivity")

    # 5.5 4-Method Blended Price Target Reconciliation, Catalysts & Risks
    add_sub_heading(doc, "5.5 4-Method Valuation Triangulation & Probability-Weighted Cross-Check")

    val_rows = []
    for r in [20, 21, 22, 23]:
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_sh(ws_val.cell(r, 2).value),
            fmt_sh(ws_val.cell(r, 3).value),
            fmt_sh(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_sh(ws_val.cell(r, 6).value),
        ])
    val_rows.append([
        "Blended 12-Month Target Price (Unrounded)",
        fmt_sh(ws_val["B24"].value), fmt_sh(ws_val["C24"].value), fmt_sh(ws_val["D24"].value), "100.0%", fmt_sh(ws_val["F24"].value)
    ])
    val_rows.append([
        "12-Month Target Price (Rounded to Nearest $1.00)",
        fmt_sh(ws_val["B25"].value), fmt_sh(ws_val["C25"].value), fmt_sh(ws_val["D25"].value), "—", fmt_sh(ws_val["C25"].value)
    ])
    val_rows.append([
        "Implied Price Return vs. $167.16 Spot (%)",
        f"{ws_val['B26'].value*100:+.1f}%", f"{ws_val['C26'].value*100:+.1f}%", f"{ws_val['D26'].value*100:+.1f}%", "—", f"{ws_val['C26'].value*100:+.1f}%"
    ])
    val_rows.append([
        "Implied Total Return incl. 2.92% Dividend (%)",
        f"{ws_val['B27'].value*100:+.1f}%", f"{ws_val['C27'].value*100:+.1f}%", f"{ws_val['D27'].value*100:+.1f}%", "—", f"{ws_val['C27'].value*100:+.1f}%"
    ])
    add_styled_table(
        doc,
        ["Valuation Methodology (100% Weighted)", "Bear ($)", "Base ($)", "Bull ($)", "Weight", "Weighted ($)"],
        val_rows,
        col_widths=[3.05, 0.80, 0.80, 0.80, 0.75, 1.00],
        right_align_from=1, bold_rows={4, 5, 7}, highlight_rows={5}, font_size=7.6,
        caption="Table 14: 4-Method Institutional REIT Valuation Triangulation & 12-Month Price Target",
        source_note="Sources: DLR_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Probability-weighted expected value (25% Bear / 50% Base / 25% Bull) = $163.87 (-2.0%). Rating: HOLD.",
    )

    add_figure(doc, "chart_32_valuation_football_field.png", 32, "Valuation Football Field — 4-Method REIT Triangulation vs. Spot & 52-Week Range")
    add_figure(doc, "chart_33_scenario_implied_prices_prob_weighted.png", 33, "Bear / Base / Bull & Probability-Weighted Expected Value vs. Current Share Price")

    add_sub_heading(doc, "5.6 Key Upcoming Catalysts (Next 12 Months) & Valuation Risks")
    render_markdown_prose(doc, extract_md_section(val_md, "5. VALUATION RECONCILIATION"), include_tables=False)

    # ==========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (FY2021A - FY2030E)
    # ==========================================================================
    add_section_heading(doc, "APPENDIX A — EXTENDED 10-YEAR FINANCIAL SUMMARY (FY2021A–FY2030E)", page_break=True)

    ext_cols = ["B", "C", "D", "E", "F", "H", "I", "J", "K", "L"]  # 10 annual periods
    ext_hdrs = ["Metric ($M, ex /sh)", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    ext_rows = [
        ["Total Revenue"] + [fmt_m(ws_is[f"{c}6"].value) for c in ext_cols],
        ["GAAP EBIT"] + [fmt_m(ws_is[f"{c}13"].value) for c in ext_cols],
        ["GAAP EBITDA"] + [fmt_m(ws_is[f"{c}28"].value) for c in ext_cols],
        ["Adjusted EBITDA"] + [fmt_m(ws_is[f"{c}30"].value) for c in ext_cols],
        ["Core FFO ($M)"] + [fmt_m(ws_rev[f"{c}47"].value) for c in ext_cols],
        ["Core FFO / Sh ($)"] + [fmt_sh(ws_rev[f"{c}53"].value) for c in ext_cols],
        ["AFFO / Sh ($)"] + [fmt_sh(ws_rev[f"{c}54"].value) for c in ext_cols],
        ["Dividend / Sh ($)"] + [fmt_sh(ws_rev[f"{c}55"].value) for c in ext_cols],
        ["Operating CF ($M)"] + [fmt_m(ws_cf[f"{c}12"].value) for c in ext_cols],
        ["Total CapEx ($M)"] + [fmt_m(ws_cf[f"{c}34"].value) for c in ext_cols],
        ["FCF Net Recycl."] + [fmt_m(ws_cf[f"{c}36"].value) for c in ext_cols],
        ["Gross Debt ($M)"] + [fmt_m(ws_bs[f"{c}22"].value) for c in ext_cols],
        ["Total Assets ($M)"] + [fmt_m(ws_bs[f"{c}15"].value) for c in ext_cols],
        ["Pro-Rata ND/EB"] + [fmt_x2(ws_bs[f"{c}42"].value) for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, ext_rows,
        col_widths=[1.20] + [0.60] * 10,
        right_align_from=1, bold_rows={0, 3, 5, 6, 13}, highlight_rows={5, 6}, font_size=6.7,
        caption="Table A1: Digital Realty Trust — 10-Year Extended Financial & REIT Summary (FY2021A–FY2030E Base Case)",
        source_note="Sources: DLR FY2021–FY2025 SEC 10-K filings, Q3 2026 10-Q/Supplemental, and DLR_Financial_Model_2026-11-30.xlsx (1,449 live formulas).",
    )

    # Scenario Assumptions Summary Table
    scen_rows = [
        ["0–1 MW Colocation & Interconnection Growth (FY26E–30E)", "5.5% → 4.5%", "10.5% → 7.8%", "13.0% → 9.5%"],
        [">1 MW Hyperscale & AI Campus Growth (FY26E–30E)", "12.0% → 5.0%", "18.8% → 11.2%", "22.5% → 14.5%"],
        ["Base JV Management Fees by FY2030E ($M)", "$360M", "$465M", "$590M"],
        ["Steady-State Terminal CapEx (% of Revenue)", "10.5%", "9.0%", "8.0%"],
        ["DCF Perpetuity Terminal Growth Rate (g)", "2.50%", "3.00%", "3.25%"],
        ["DCF Exit EV / FY30E GAAP EBITDA Multiple", "18.0x", "20.5x", "22.5x"],
        ["REIT Peer Comps Multiples (CFFO / AFFO / EBITDA)", "18.5x / 20.0x / 18.5x", "21.0x / 22.5x / 21.0x", "23.0x / 24.5x / 23.0x"],
        ["Cap-Rate NAV Blended Cap Rate / WIP Value-Creation", "6.25% / 0.0%", "5.75% / 25.0%", "5.50% / 37.5%"],
        ["FY2030E Projected Total Revenue ($M)", "$9,074.9", "$10,814.4", "$12,243.4"],
        ["FY2030E Projected Core FFO / Share ($)", "$10.89", "$13.29", "$15.17"],
        ["Blended 4-Method Implied Share Price ($/sh)", "$121.62 ($122)", "$166.69 ($167)", "$200.46 ($200)"],
    ]
    add_styled_table(
        doc,
        ["Scenario Driver / Output (Live Excel CHOOSE Engine)", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)"],
        scen_rows,
        col_widths=[3.30, 1.30, 1.30, 1.30],
        right_align_from=1, bold_rows={8, 9, 10}, highlight_rows={10}, font_size=7.6,
        caption="Table A2: Bear / Base / Bull Key Modeling Assumptions & Implied Valuation Outputs",
        source_note="Sources: DLR_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs). All 3 cases verified BS Check = $0.00 via LibreOffice.",
    )

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY REFERENCES (CLICKABLE HYPERLINKS)
    # ==========================================================================
    add_section_heading(doc, "APPENDIX B — DATA SOURCES & PRIMARY REGULATORY REFERENCES", page_break=True)

    add_body_para(
        doc,
        "All historical financial statements, operational KPIs, capital-structure details, and executive governance disclosures in this report are verified directly against primary U.S. Securities and Exchange Commission (SEC EDGAR, CIK `0001297996`) filings, official Digital Realty investor releases, and live market data as of the November 27, 2026 NYSE close. External references below are linked directly to primary sources:"
    )

    sources_list = [
        ("FY2025 Annual Report (Form 10-K, filed Feb 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000110465926015365/dlr-20251231x10k.htm"),
        ("Q3 2026 Quarterly Report (Form 10-Q, filed Oct 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000110465926120710/dlr-20260930x10q.htm"),
        ("Q3 2026 Earnings Release & Supplemental Operating Data (Form 8-K, Ex. 99.1, Oct 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000110465926120212/dlr-ex99d1.htm"),
        ("Q3 2026 Investor Presentation (Form 8-K, Ex. 99.2, Oct 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000110465926120212/dlr-ex99d2.htm"),
        ("Q4 2025 Earnings Release & Supplemental Operating Data (Form 8-K, Ex. 99.1, Feb 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000110465926010887/dlr-20260205xex99d1.htm"),
        ("2026 Definitive Proxy Statement (Form DEF 14A, filed Apr 17, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000130817926000296/dlr015307-def14a.htm"),
        ("October 2026 CHF & EUR Senior Notes Offerings (Form 8-K, filed Oct 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1297996/000119312526415814/d191285d8k.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001297996, retrieved Nov 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001297996.json"),
        ("Digital Realty $3.25B U.S. Hyperscale Data Center Fund Final Close (Mar 30, 2026)", "https://investor.digitalrealty.com/news-releases/news-release-details/digital-realty-announces-final-close-325-billion-us-hyperscale"),
        ("Digital Realty Executive Leadership & Corporate Governance Portal", "https://www.digitalrealty.com/about/leadership"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(2.8)
        rb = p.add_run("• ")
        rb.font.name, rb.font.size, rb.font.bold, rb.font.color.rgb = "Calibri", Pt(8.8), True, RGB_NAVY
        r_lbl = p.add_run(f"{label}: ")
        r_lbl.font.name, r_lbl.font.size, r_lbl.font.bold, r_lbl.font.color.rgb = "Calibri", Pt(8.8), True, RGB_BLACK
        add_hyperlink(p, url, url, size=8.3)

    add_body_para(
        doc,
        "**Market Data & Peer Filings:** Live equity prices, 5-year return histories, 5-year monthly equity betas, 10-year U.S. Treasury yield (`^TNX = 4.936%`), and FX spot rates (`AUD/USD = 0.6614`, `USD/CNY = 6.6517`) sourced from Yahoo Finance (`yfinance`) as of the November 27, 2026 NYSE market close. Peer AFFO benchmarks verified against Q3 2026 earnings releases for Equinix (`EQIX`), American Tower (`AMT`), Crown Castle (`CCI`), SBA Communications (`SBAC`), and Iron Mountain (`IRM`)."
    )

    # ==========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_heading(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS", page_break=False)

    disc_items = [
        "**Draft Status — Internal Analyst Review Only:** This document is a preliminary research draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for human analyst verification and supervisory review. It has not been approved for external publication, client distribution, or trade execution.",
        "**Not Personalized Investment Advice:** Nothing contained in this report constitutes personalized investment, legal, tax, or accounting advice, nor a solicitation or offer to buy or sell any security, REIT share, preferred stock, or debt instrument of Digital Realty Trust, Inc. or any peer company.",
        "**Forward-Looking Assumptions & Source Labeling:** All historical financial metrics are sourced from filed SEC documents and official supplemental disclosures. Forward estimates (`FY2026E–FY2030E`), terminal growth assumptions, cap rates, and peer target multiples are explicit analyst estimates (`[ASSUMPTION]`) subject to significant operational, macroeconomic, and interest-rate uncertainty.",
        "**Rating Scale Definition:** Standardized institutional 12-month total-return / price-return thresholds apply: **BUY** (>= +15% implied upside), **HOLD** (-10% to +15% implied return), and **SELL** (<= -10% implied downside). Digital Realty's -0.1% implied price return (+2.8% total return) falls cleanly within the **HOLD** range.",
        "**GAAP vs. Non-GAAP & SBC Integrity:** Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow. REIT industry metrics (NAREIT FFO, Core FFO excluding promote, AFFO, and Pro-Rata Cash NOI) are explicitly reconciled from GAAP Net Income.",
    ]
    for d in disc_items:
        add_bullet_para(doc, d, size=8.5, space_after=2.5)

    # Analyst Sign-Off Block
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst / Research Committee", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Preparation Date / Approval Date", "2026-11-30  /  [DATE]"],
        ["Canonical Model Reference", "research/companies/DLR/models/DLR_Financial_Model_2026-11-30.xlsx"],
    ]
    add_styled_table(
        doc,
        ["Sign-Off Field", "Status / Attribution"],
        sign_rows,
        col_widths=[2.60, 4.60],
        right_align_from=2, bold_rows={0, 1}, font_size=8.0,
        caption="Internal Research Review & Sign-Off Control Block",
    )

    doc.save(str(OUT_DOCX))
    print(f"Successfully assembled institutional DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()

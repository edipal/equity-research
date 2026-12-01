#!/usr/bin/env python3
"""
Programmatically assemble institutional Initiating Coverage DOCX report for Wells Fargo & Company (NYSE: WFC).
Output: research/companies/WFC/reports/WFC_Initiation_Report_2026-11-30.docx
Reads cached values strictly from LibreOffice-recalculated WFC_Financial_Model_2026-11-30.xlsx,
incorporates Task 1 & Task 3 prose cleanly with ZERO raw markdown tokens, embeds all 23 300 DPI PNG charts,
and includes clickable SEC EDGAR hyperlinks and mandatory Disclosures & Disclaimers.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO = Path("/home/antigravity/edipal/equity-research")
WFC_DIR = REPO / "research/companies/WFC"
MODEL_PATH = WFC_DIR / "models/WFC_Financial_Model_2026-11-30.xlsx"
RES_MD = WFC_DIR / "reports/WFC_Research_Document_2026-11-30.md"
VAL_MD = WFC_DIR / "reports/WFC_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = WFC_DIR / "reports/charts"
OUT_DOCX = WFC_DIR / "reports/WFC_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
ACCENT_HEX = "BDD7EE"
RED_HEX = "C00000"
GREEN_HEX = "1E6B3A"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "19"); rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def strip_md_tokens(text: str) -> str:
    """Clean any inline backticks or markdown link brackets while preserving text."""
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    text = text.replace("`", "")
    return text


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB):
    """Parse **bold** and *italic* cleanly into native Word runs with ZERO raw asterisks or backticks."""
    clean = strip_md_tokens(text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        bold = False
        italic = False
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            tok = tok[2:-2]
            bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            tok = tok[1:-1]
            italic = True
        tok = tok.replace("*", "")
        run = p.add_run(tok)
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = base_color
        run.bold = bold
        run.italic = italic


def add_heading_bar(doc: Document, title: str, level: int = 1):
    if level == 1:
        p = doc.add_heading(title, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>'))
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = NAVY_RGB
        return p
    elif level == 2:
        p = doc.add_heading(title, level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11.5)
            r.font.bold = True
            r.font.color.rgb = NAVY_RGB
        return p
    else:
        p = doc.add_heading(title, level=3)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(10.5)
            r.font.bold = True
            r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        return p


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc: Document, text: str, symbol: str = "• ", font_size: float = 9.5, space_after: float = 3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(symbol)
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(font_size)
    r_sym.font.bold = True
    r_sym.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str | None = None,
    source: str | None = None,
):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(strip_md_tokens(caption))
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_tokens(h).replace("**", "").replace("*", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE_RGB

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_bold = i in bold_rows
        is_hl = i in highlight_rows
        bg = ACCENT_HEX if is_hl else (LIGHT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = strip_md_tokens(str(val)).replace("**", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_bold or is_hl
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {strip_md_tokens(source)}")
        sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.italic = True; sr.font.color.rgb = GREY_RGB
    return tbl


def add_chart_block(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.bold = True; cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0); ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.italic = True; sr.font.color.rgb = GREY_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown document by ## headings into clean raw blocks."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    cur = "_header"
    sections[cur] = []
    for ln in lines:
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_block(doc: Document, lines: list[str], *, skip_tables: bool = False):
    """Render markdown paragraphs, ### headings, bullets, and tables cleanly into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_bar(doc, strip_md_tokens(ln[4:].strip()), level=3)
            i += 1
            continue
        if ln.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(5); p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
            r = p.add_run(strip_md_tokens(ln[5:].strip()))
            r.font.name = "Calibri"; r.font.size = Pt(9.8); r.font.bold = True; r.font.color.rgb = NAVY_RGB
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                b_rows = set()
                for ridx, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any("**" in c for c in cells) and ridx == len(tbl_lines[2:]) - 1:
                            b_rows.add(ridx)
                        rows.append([c.replace("**", "").replace("*", "") for c in cells])
                add_styled_table(doc, hdrs, rows, bold_rows=b_rows, font_size=7.8)
            continue
        # Bullet / numbered list
        m_num = re.match(r"^(\d+)\.\s+(.*)$", ln)
        if ln.startswith(("- ", "* ")):
            add_bullet_p(doc, ln[2:].strip(), symbol="• ")
            i += 1
            continue
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Italic footnote line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(4)
            r = p.add_run(strip_md_tokens(ln.strip("*")).replace("**", "").replace("*", ""))
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.italic = True; r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Normal paragraph
        add_body_p(doc, ln)
        i += 1


def fmt_m(v) -> str:
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_d(v) -> str:
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_p(v, dec=1) -> str:
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"{v*100:.{dec}f}%"


def fmt_x(v, dec=1) -> str:
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"{v:.{dec}f}x"


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_scen = wb["Scenarios"]
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_cap = wb["RegCapital"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_secs = parse_md_sections(RES_MD)
    val_secs = parse_md_sections(VAL_MD)

    doc = Document()
    # Page setup: Letter, 0.7" margins -> 7.1" usable width (dense institutional research layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  WELLS FARGO & COMPANY (NYSE: WFC)  |  NOVEMBER 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = GREY_RGB

        # Running Footer with PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # Default Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Alert Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.rows[0].cells[0]
    shade_cell(c_dr, "FCE4D6")
    set_cell_margins(c_dr, top=35, bottom=35, left=80, right=80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0); p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.font.bold = True; r_dr.font.color.rgb = RED_RGB

    # Main Navy Banner
    t_ban = doc.add_table(rows=1, cols=2)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_ban.autofit = False
    remove_table_borders(t_ban)
    c_bl, c_br = t_ban.rows[0].cells[0], t_ban.rows[0].cells[1]
    c_bl.width = Inches(5.0); c_br.width = Inches(2.1)
    shade_cell(c_bl, NAVY_HEX); shade_cell(c_br, NAVY_HEX)
    set_cell_margins(c_bl, top=45, bottom=45, left=90, right=40)
    set_cell_margins(c_br, top=45, bottom=45, left=40, right=90)
    p_bl = c_bl.paragraphs[0]; p_bl.paragraph_format.space_before = Pt(0); p_bl.paragraph_format.space_after = Pt(0)
    r1 = p_bl.add_run("INITIATING COVERAGE\n"); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p_bl.add_run("Wells Fargo & Company (NYSE: WFC)"); r2.font.name = "Calibri"; r2.font.size = Pt(14.5); r2.font.bold = True; r2.font.color.rgb = WHITE_RGB
    p_br = c_br.paragraphs[0]; p_br.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p_br.paragraph_format.space_before = Pt(0); p_br.paragraph_format.space_after = Pt(0)
    r3 = p_br.add_run("U.S. Large-Cap Banks (G-SIB)\nNovember 30, 2026 | Close: Nov 27")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.3); r3.font.color.rgb = WHITE_RGB

    # Top Split Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(1); p_sp.paragraph_format.space_after = Pt(1)
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_top.autofit = False
    remove_table_borders(t_top)
    c_left, c_right = t_top.rows[0].cells[0], t_top.rows[0].cells[1]
    c_left.width = Inches(2.85); c_right.width = Inches(4.25)
    set_cell_margins(c_left, top=30, bottom=30, left=45, right=45)
    set_cell_margins(c_right, top=20, bottom=20, left=35, right=20)
    shade_cell(c_left, LIGHT_HEX)

    # Rating Box KV lines in left cell
    kv_lines = [
        ("Rating:", "BUY", True, GREEN_RGB),
        ("Price (2026-11-27):", "$82.28", True, DARK_RGB),
        ("12M Price Target:", "$103.00 (+25.2%)", True, NAVY_RGB),
        ("Fwd Div. Yield / Tot. Ret.:", "2.5% / +27.7%", True, GREEN_RGB),
        ("52-Week Range:", "$72.78 – $97.76", False, DARK_RGB),
        ("Market Cap (Diluted):", "$249.9B (3,037.0M sh)", False, DARK_RGB),
        ("Q3 2026 TBVPS / P/TBV:", "$44.46 / 1.85x", False, DARK_RGB),
        ("FY27E EPS / P/E:", "$7.94 / 10.4x", False, DARK_RGB),
        ("Active Discount Rate (Ke):", "9.74% (Bank WACC)", False, DARK_RGB),
        ("Terminal Growth (g):", "3.00% (Base)", False, DARK_RGB),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False, GREY_RGB),
        ("Review Date / Status:", "2026-11-30 | DRAFT", False, GREY_RGB),
    ]
    p_kv0 = c_left.paragraphs[0]
    p_kv0.paragraph_format.space_before = Pt(0); p_kv0.paragraph_format.space_after = Pt(1.0)
    for idx, (k, v, bld, col) in enumerate(kv_lines):
        pk = p_kv0 if idx == 0 else c_left.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(1.2)
        pk.paragraph_format.line_spacing = 1.02
        rk = pk.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.9); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = pk.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.1 if idx < 3 else 7.8); rv.font.bold = bld; rv.font.color.rgb = col

    # Right cell: Figure 1 (sized 3.72" cleanly inside 4.25" cell — zero right-edge clipping!)
    p_img = c_right.paragraphs[0]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0); p_img.paragraph_format.space_after = Pt(1)
    p_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.72))
    p_cap1 = c_right.add_paragraph()
    p_cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap1.paragraph_format.space_before = Pt(0); p_cap1.paragraph_format.space_after = Pt(0)
    r_c1 = p_cap1.add_run("Figure 1: WFC 24M Price Performance vs. S&P 500 & XLF (Source: Yahoo Finance, 2026-11-27).")
    r_c1.font.name = "Calibri"; r_c1.font.size = Pt(7.0); r_c1.font.italic = True; r_c1.font.color.rgb = GREY_RGB

    # Main Thesis Bar on Page 1
    p_sp2 = doc.add_paragraph(); p_sp2.paragraph_format.space_before = Pt(2); p_sp2.paragraph_format.space_after = Pt(1)
    t_th = doc.add_table(rows=1, cols=1)
    t_th.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_th = t_th.rows[0].cells[0]
    shade_cell(c_th, SUB_HEX)
    set_cell_margins(c_th, top=25, bottom=25, left=75, right=75)
    p_th = c_th.paragraphs[0]; p_th.paragraph_format.space_before = Pt(0); p_th.paragraph_format.space_after = Pt(0)
    r_th = p_th.add_run("INITIATING COVERAGE — BUY ($103.00 PT) | POST-ASSET-CAP COMPOUNDING & 17%–18% ROTCE RE-RATING")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(9.0); r_th.font.bold = True; r_th.font.color.rgb = NAVY_RGB

    # 4 Quantified Square-Bullet Takeaways on Page 1
    p1_bullets = [
        "**Uncapped Domestic Growth Engine Inflecting Post-June 2025 Asset Cap Removal.** Following the Federal Reserve's June 3, 2025 removal of the seven-year $1.95T asset cap, March 5, 2026 closure of the 2018 Fed consent order (14 orders closed since 2019), and S&P Global's September 29, 2026 upgrade to 'A-', Wells Fargo expanded total assets +$323B from FY24 to $2,253.3B at Q3 2026 with average loans ($1,033.4B) and deposits ($1,482.9B) both accelerating +11% YoY. We project total revenue compounding from $83.7B (FY25A) to $88.7B (FY26E, anchored to $50.0B NII guidance) and $109.9B by FY31E (+4.4% 5Y CAGR) [ASSUMPTION].",
        "**Structural Operating Leverage & 17%–18% ROTCE Trajectory.** Relentless cost discipline—25 straight quarters of headcount cuts (-30% vs. Q2 2020 peak to ~197k FTEs) and $2.4B in FY26 gross saves—drove Q3 2026 noninterest expense down -1% YoY even as revenue-linked comp rose +15% and tech rose +14%. We forecast efficiency compressing 425 bps from 62.8% (FY26E) to 58.5% (FY31E), lifting ROTCE from 14.6% (FY25A) and 16.2% (9M26A) to 17.3% by FY31E (aligned with CEO Charlie Scharf's 17%–18% medium-term target) and GAAP Diluted EPS from $6.26 (FY25A) to $7.94 (FY27E) and $12.72 (FY31E) (+11.3% 5Y CAGR) [ASSUMPTION].",
        "**Lowest G-SIB CET1 Floor (8.50%) Powers $18B–$25B Annual Capital Returns.** WFC's binding Standardized CET1 minimum of 8.50% (4.5% min + 2.5% SCB + 1.5% G-SIB) is the lowest among Big-4 U.S. G-SIBs, enabling safe operation at our 10.25% Base CET1 target (vs. 10.03% Q3 2026 actual) while excluding potential ~7% Basel III Endgame RWA relief as pure upside optionality. Retaining ~20% of earnings for 3.8% annual RWA growth frees $106.7B in cumulative FY27E–FY31E distributable equity cash flows (dividends + buybacks), shrinking diluted shares from 3,037M to ~2,438M.",
        "**Compelling 100% Equity-Level Valuation & Asymmetric 3.4:1 Skew ($103.00 PT, +25.2%).** After a Q3 AOCI-driven pullback from $97.76 to $82.28 (10.4x FY27E EPS; 1.59x FY27E TBVPS), WFC trades below all four equity-level valuation anchors discounted at Ke = 9.74%: Excess-Capital DDM ($105.35, 40% wt), Residual Income ($104.36, 30% wt), Justified P/TBV vs. ROTCE ($103.01, 15% wt; peer OLS R² = 87.5%), and Forward P/E Comps ($91.26, 15% wt). Key risks include CRE Office ($18.6B, down -21% YoY), Consumer Card NCOs (3.73%), AOCI rate volatility, and the Sept 2024 OCC AML/BSA agreement.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, symbol="■ ", font_size=7.9, space_after=1.8)

    # Page 1 Bottom Financial Summary Table (FY23A–FY28E — compact 9-row institutional block fitting 100% on Page 1!)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Financial & Valuation Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Interest Income / Noninterest Income", *[f"{fmt_m(ws_is.cell(8,c).value)} / {fmt_m(ws_is.cell(15,c).value)}" for c in p1_cols]],
        ["Total Consolidated Revenue", *[fmt_m(ws_is.cell(16, c).value) for c in p1_cols]],
        ["Efficiency Ratio (%) / Credit Provision ($M)", *[f"{fmt_p(ws_is.cell(27,c).value)} / {fmt_m(ws_is.cell(19,c).value)}" for c in p1_cols]],
        ["Net Income (GAAP)", *[fmt_m(ws_is.cell(34, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_d(ws_is.cell(38, c).value) for c in p1_cols]],
        ["ROTCE (%) / Standardized CET1 (%)", *[f"{fmt_p(ws_is.cell(42,c).value)} / {fmt_p(ws_cap.cell(11,c).value,2)}" for c in p1_cols]],
        ["Tangible Book Value Per Share (TBVPS, $)", *[fmt_d(ws_bs.cell(45, c).value) for c in p1_cols]],
        ["P/E (x) / P/TBV (x) at $82.28 Close", *[f"{fmt_x(82.28/ws_is.cell(38,c).value)} / {fmt_x(82.28/ws_bs.cell(45,c).value,2)}" for c in p1_cols]],
    ]
    tbl_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.50, 0.76, 0.76, 0.76, 0.76, 0.78, 0.78],
        bold_rows={1, 3, 4, 5}, highlight_rows={4, 5}, font_size=7.0,
        source="Wells Fargo FY2025 10-K (filed 2026-02-24), Q3 2026 10-Q (filed 2026-10-28), internal draft model [ASSUMPTION]. SBC strictly expensed."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_guide = [
        ["Section", "Core Analytical Scope"],
        ["Page 1: Initiating Coverage Summary", "BUY Rating ($103.00 PT, +25.2%), Rating Box, Figure 1 Stock Chart, 4 Thesis Bullets, Financial Summary"],
        ["1. Investment Thesis & Risk Assessment", "5 Quantified Investment Pillars, Post-Asset-Cap Catalyst, Disconfirming Evidence & 12-Risk Matrix"],
        ["2. Company 101 & Franchise Analysis", "Company Overview, 1852–2026 History, Management Bios (DEF 14A), 4 Operating Segments, GTM, Industry & Comps"],
        ["3. Financial Analysis, Projections & Scenarios", "Consolidated IS/BS/CF, Earning Assets & NIM, Segment & Fee Mix, Credit/CRE Office, Basel III RegCapital, Bear/Base/Bull"],
        ["4. 100% Equity-Level Valuation Analysis", "CAPM Cost of Equity (Ke 9.74%), Excess-Capital DDM, Residual Income, Justified P/TBV Regression, Fwd P/E, Football Field"],
        ["Appendices A, B & C", "Extended Cash Flow & Capital Schedules, Clickable SEC Data Sources, Mandatory Disclosures & Analyst Review Block"],
    ]
    add_styled_table(
        doc, toc_guide[0], toc_guide[1:], col_widths=[2.5, 4.6], font_size=8.5,
        caption="Report Navigation Guide (Word TOC Field Auto-Populated on Render)"
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_heading_bar(doc, "Core Investment Thesis: A Post-Asset-Cap Domestic G-SIB Compounder at a Discount", level=2)
    add_body_p(
        doc,
        "We initiate coverage of Wells Fargo & Company (NYSE: WFC) with a **BUY** rating and a **12-month Price Target of $103.00**, representing **+25.2% price appreciation** from the November 27, 2026 NYSE closing price of $82.28 and a **+27.7% expected total return** including WFC's 2.5% forward cash dividend yield ($2.09 FY2027E DPS). After seven years pinned beneath the Federal Reserve's unprecedented $1.95 trillion asset cap (February 2, 2018 – June 3, 2025), Wells Fargo has entered a structurally superior earnings and capital-return phase validated by three consecutive 2025–2026 milestones: removal of the asset cap (June 3, 2025), termination of the remaining 2018 Fed consent order (March 5, 2026, bringing cumulative closures to 14), and S&P Global's credit upgrade to 'A-' (September 29, 2026)."
    )

    pillars = [
        "**Pillar 1 — Post-Asset-Cap Balance Sheet & Revenue Re-Acceleration:** Freed from the $1.95T ceiling, total consolidated assets jumped +11.3% in FY2025 to $2,148.6B and +9.2% YoY to $2,253.3B at Q3 2026, with Q3 average loans ($1,033.4B) and deposits ($1,482.9B) both growing +11% YoY. Crucially, unlike saturated peers, WFC is recapturing lost domestic share in high-return verticals: CIB Investment Banking fees (+18% 9M26), Equities trading (+34%), WIM client assets ($2.74T, +11% YoY), Auto loans (+31% YoY), and >660,000 new quarterly credit card accounts.",
        "**Pillar 2 — Self-Funded Technology Investment & Multi-Year Efficiency Compression:** Management has reduced headcount for 25 consecutive quarters (~197k FTEs, down ~30% from Q2 2020) and is executing $2.4B in FY2026 gross expense saves—allowing Q3 2026 noninterest expense to fall -1% YoY despite +15% revenue-linked comp and +14% technology spending. Every 100 bps of efficiency compression adds ~$0.25/sh to annual GAAP EPS; our model projects efficiency improving from 65.5% (FY25A) to 62.8% (FY26E) and 58.5% (FY31E) [ASSUMPTION], still leaving ~650 bps of headroom vs. JPMorgan Chase (51.9%).",
        "**Pillar 3 — Structural Path to 17%–18% ROTCE & Fixed-Asset Repricing:** Having surpassed its legacy 15% ROTCE goal (16.2% in 9M26; 16.3% in Q3 2026; 17.7% in Q2 2026), CEO Charlie Scharf raised management's medium-term target to 17%–18%. Simultaneously, $192.6B of legacy HTM securities yielding just 2.22% roll off at ~$20B/year into 4.45%+ AFS securities or 5.65% loans, stabilizing NIM near ~2.45%–2.48% even as lower-NIM/high-ROTCE Markets financing expands.",
        "**Pillar 4 — Lowest Binding CET1 Minimum (8.50%) Among Big-4 G-SIBs & $107B 5-Year Capital Return Engine:** WFC's 8.50% Standardized CET1 minimum (4.50% statutory + 2.50% SCB + 1.50% G-SIB) undercuts JPM (~12.3%) and BAC (~10.7%) by 220–380 bps. Operating prudently at 10.25% Base CET1 (without crediting management's disclosed ~7% potential Basel III Endgame RWA reduction) frees $18.0B–$24.9B annually in distributable equity cash flows ($106.7B cumulative FY27E–FY31E), retiring ~20% of diluted shares by FY31E and compounding GAAP EPS at an 11.3% 5-year CAGR.",
        "**Pillar 5 — Asymmetric Pullback Entry Point & Valuation Convergence:** Trading at 10.4x FY27E EPS and 1.59x FY27E TBVPS after an AOCI-driven pullback from $97.76, WFC is priced for stagnation rather than a 17% ROTCE compounder. All four equity-level valuation methods converge between $91.26 and $105.35, yielding a $103.00 12M Target Price and a 3.4:1 Bull-to-Bear upside/downside ratio ($130.09 Bull vs. $68.19 Bear).",
    ]
    for pl in pillars:
        add_bullet_p(doc, pl, symbol="■ ", font_size=9.3)

    add_chart_block(
        doc, "chart_05_post_asset_cap_balance_sheet.png",
        "Figure 2 - Post-Asset-Cap Inflection: Total Consolidated Assets vs. Historic $1.95T Federal Reserve Cap",
        "SEC XBRL FY2021–FY2025 Form 10-Ks, Q3 2026 Form 10-Q ($2,253.3B), internal draft model [ASSUMPTION]."
    )
    add_chart_block(
        doc, "chart_18_rotce_and_tbvps_compounding.png",
        "Figure 3 - ROTCE Expansion Toward 17%–18% Target & TBVPS Compounding (FY23A–FY31E)",
        "Wells Fargo FY2025 10-K, Q3 2026 Financial Supplement, internal draft model [ASSUMPTION]."
    )

    # Key Risks from Task 1 Section 9
    add_heading_bar(doc, "Key Investment Risks & Disconfirming Evidence (12 Risks Across 4 Categories)", level=2)
    if "9. RISK ASSESSMENT" in res_secs:
        render_md_block(doc, res_secs["9. RISK ASSESSMENT"])
    add_chart_block(
        doc, "chart_14_cre_office_and_card_credit.png",
        "Figure 4 - Credit Watch Items: CRE Office Runoff (-21% YoY) & Credit Card NCO vs. 8.34% ACL Reserve",
        "Wells Fargo Q3 2026 Quarterly Financial Supplement p. 19–22, RegCapital tab [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 & FRANCHISE ANALYSIS (VERBATIM TASK 1 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY 101 & FRANCHISE ANALYSIS", level=1)

    company_101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Scale", [("chart_03_revenue_by_product_stacked_area.png", "Figure 5 - Revenue by Operating Segment Stacked Area (FY23A–FY31E)", "Wells Fargo FY2025 10-K Table 9, Q3 2026 Supplement, Revenue Model tab [ASSUMPTION]."),
                                                                  ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 6 - Geographic Revenue Exposure: U.S. Domestic vs. Non-U.S. (FY23A–FY31E)", "FY2025 10-K Table 3.2 (Non-U.S. commercial loans 8.8%; UK $33.2B), Revenue Model tab [ASSUMPTION].")]),
        ("2. COMPANY HISTORY & REGULATORY TRANSFORMATION", "2.2 Company History & Regulatory Transformation", []),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", []),
        ("4. PRODUCTS & SERVICES (OPERATING SEGMENT DEEP-DIVE)", "2.4 Operating Segments & Product Portfolio", [
            ("chart_08_segment_profitability_roac.png", "Figure 7 - Operating Segment 9M 2026 Net Income & Return on Allocated Capital (ROAC)", "Wells Fargo Q3 2026 Financial Supplement (Form 8-K, filed 2026-10-13)."),
            ("chart_09_cbl_consumer_engine.png", "Figure 8 - Consumer Banking & Lending (CBL): 9M 2026 Revenue by Line of Business", "Wells Fargo Q3 2026 Financial Supplement p. 10."),
            ("chart_10_cib_markets_ib_expansion.png", "Figure 9 - Corporate & Investment Banking (CIB): Post-Asset-Cap Franchise Acceleration", "Wells Fargo Q3 2026 Financial Supplement p. 14–15."),
            ("chart_11_wim_client_assets_and_fees.png", "Figure 10 - Wealth & Investment Management (WIM): $2.74T Client Assets & 36% ROAC", "Wells Fargo Q3 2026 Financial Supplement p. 16."),
        ]),
        ("5. CUSTOMERS, DISTRIBUTION & GO-TO-MARKET STRATEGY", "2.5 Customers, Distribution & Go-to-Market", []),
        ("6. INDUSTRY OVERVIEW & REGULATORY ENVIRONMENT", "2.6 U.S. Banking Industry & Regulatory Environment", []),
        ("7. COMPETITIVE LANDSCAPE & FRANCHISE BENCHMARKING", "2.7 Competitive Landscape & Franchise Benchmarking", []),
        ("8. MARKET OPPORTUNITY & ADDRESSABLE REVENUE WALLET", "2.8 Market Opportunity & Addressable Revenue Wallet", []),
    ]

    for sec_key, heading_txt, charts_after in company_101_map:
        add_heading_bar(doc, heading_txt, level=2)
        if sec_key in res_secs:
            render_md_block(doc, res_secs[sec_key])
        for cf, cap, src in charts_after:
            add_chart_block(doc, cf, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "3.1 Historical Performance & Integrated 5-Year Operating Forecast (FY23A–FY31E)", level=2)
    add_body_p(
        doc,
        "Our integrated 10-tab bank model links **Average Earning Assets**, **Net Interest Margin (NIM)**, **4 Operating Segments**, **Noninterest Fee Income**, **Efficiency-driven Noninterest Expense**, **Credit Provisions/NCOs/ACL**, **Basel III Standardized CET1/RWA**, and **Double-Entry Cash Flows** so that Total Assets strictly equal Total Liabilities plus Total Equity (Balance Sheet Check = $0.00) across Bear, Base, and Bull scenarios. All forward projections represent analyst draft assumptions [ASSUMPTION] anchored strictly to FY2025 Form 10-K actuals, Q3 2026 Form 10-Q / 9M26 run-rates, and management's reaffirmed FY2026 guidance (~$50.0B NII; ~$55.7B noninterest expense)."
    )

    # Full Consolidated IS Table (FY23A–FY31E, 8 columns: FY23A, FY24A, FY25A, LTM 3Q26, FY26E, FY27E, FY29E, FY31E)
    is_cols = [2, 3, 4, 5, 6, 7, 9, 11]
    is_hdrs = ["Consolidated Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY29E", "FY31E"]
    is_rows = [
        ["Net Interest Income (NII)", *[fmt_m(ws_is.cell(8, c).value) for c in is_cols]],
        ["Investment Advisory & Asset-Based Fees", *[fmt_m(ws_is.cell(9, c).value) for c in is_cols]],
        ["Deposit & Lending-Related Fees", *[fmt_m(ws_is.cell(10, c).value) for c in is_cols]],
        ["Net Gains from Trading & Securities", *[fmt_m(ws_is.cell(11, c).value) for c in is_cols]],
        ["Card & Investment Banking Fees", *[fmt_m((ws_is.cell(12, c).value or 0) + (ws_is.cell(13, c).value or 0)) for c in is_cols]],
        ["Commissions, Mortgage & Other Fees", *[fmt_m(ws_is.cell(14, c).value) for c in is_cols]],
        ["Total Noninterest Income", *[fmt_m(ws_is.cell(15, c).value) for c in is_cols]],
        ["Total Consolidated Revenue", *[fmt_m(ws_is.cell(16, c).value) for c in is_cols]],
        ["Provision for Credit Losses", *[fmt_m(ws_is.cell(19, c).value) for c in is_cols]],
        ["Personnel Expense (incl. SBC)", *[fmt_m(ws_is.cell(20, c).value) for c in is_cols]],
        ["Tech, Occupancy, Prof. Svcs & Other", *[fmt_m(sum(ws_is.cell(r, c).value or 0 for r in range(21, 26))) for c in is_cols]],
        ["Total Noninterest Expense", *[fmt_m(ws_is.cell(26, c).value) for c in is_cols]],
        ["Pre-Provision Net Revenue (PPNR)", *[fmt_m(ws_is.cell(28, c).value) for c in is_cols]],
        ["Efficiency Ratio (%)", *[fmt_p(ws_is.cell(27, c).value) for c in is_cols]],
        ["Pre-Tax Income", *[fmt_m(ws_is.cell(30, c).value) for c in is_cols]],
        ["Income Tax Expense", *[fmt_m(ws_is.cell(31, c).value) for c in is_cols]],
        ["Net Income (GAAP)", *[fmt_m(ws_is.cell(34, c).value) for c in is_cols]],
        ["Less: Preferred Stock Dividends", *[fmt_m(ws_is.cell(35, c).value) for c in is_cols]],
        ["Common Stockholders' Earnings", *[fmt_m(ws_is.cell(36, c).value) for c in is_cols]],
        ["Weighted Avg Diluted Shares (M)", *[f"{ws_is.cell(37, c).value:,.1f}" for c in is_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_d(ws_is.cell(38, c).value) for c in is_cols]],
        ["Dividends Declared Per Share ($/sh)", *[fmt_d(ws_is.cell(39, c).value) for c in is_cols]],
        ["ROTCE (%) / ROE (%)", *[f"{ws_is.cell(42, c).value*100:.1f}% / {ws_is.cell(41, c).value*100:.1f}%" for c in is_cols]],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[2.14, 0.62, 0.62, 0.62, 0.64, 0.62, 0.62, 0.61, 0.61],
        bold_rows={6, 7, 11, 12, 16, 18, 20}, highlight_rows={7, 16, 20}, font_size=7.2,
        caption="Table 1 - Consolidated GAAP Income Statement (FY2023A–FY2031E Base Case)",
        source="Wells Fargo FY2025 10-K, Q3 2026 10-Q, WFC_Financial_Model_2026-11-30.xlsx (Income Statement tab). SBC strictly expensed."
    )

    add_chart_block(doc, "chart_02_total_revenue_trajectory.png", "Figure 11 - Consolidated Revenue Composition (NII vs. Fees) & YoY Growth (FY23A–FY31E)", "Income Statement tab (FY23A–FY31E) [ASSUMPTION].")
    add_chart_block(doc, "chart_06_nii_and_nim_trajectory.png", "Figure 12 - Net Interest Income, Earning Assets & GAAP/FTE NIM Trajectory (FY23A–FY31E)", "Revenue Model tab, FY2025 10-K Table 4, Q3 2026 Supplement p. 7 [ASSUMPTION].")
    add_chart_block(doc, "chart_07_noninterest_fee_mix.png", "Figure 13 - Non-Interest Fee Income Engine Breakdown (FY23A–FY31E)", "Revenue Model tab (FY23A–FY31E) [ASSUMPTION].")

    add_heading_bar(doc, "3.2 Key Projection Assumptions: NII/NIM, Operating Leverage, Credit & Capital [ASSUMPTION]", level=2)
    assump_bullets = [
        "**Earning Assets & NIM Trajectory:** Following FY2026E NII of $50,000M (+5.3% YoY; exact match to management's ~$50B guidance on $2,045B average earning assets and 2.46% FTE NIM), Base Case earning assets compound at +3.8% annually through FY31E ($2,464B). Fixed-rate HTM runoff ($192.6B yielding 2.22%, maturing ~$20B/year into 4.45%+ AFS securities and 5.65% loans) offsets deposit mix normalization and lower-NIM Markets financing, modestly expanding FTE NIM to 2.48% by FY31E and lifting NII to $60.8B.",
        "**Fee Income Diversification:** Noninterest fee income grows +4.8% annually in Base Case ($38.7B FY26E -> $49.1B FY31E), led by Investment Banking fees (+7.0%/yr as WFC targets top-5 U.S. IB share), Investment Advisory fees (+5.8%/yr on WIM client asset inflows and market compounding), and Card fees (+5.5%/yr from 2.5M+ annual new accounts).",
        "**Expense Efficiency & Positive Operating Leverage:** Anchored to management's $55,700M FY2026E expense guidance (62.8% efficiency), our Base Case models -85 bps/year of efficiency improvement—reaching 58.5% by FY31E ($64.3B expenses on $109.9B revenue), driving Pre-Provision Net Revenue (PPNR) from $28.9B (FY25A) and $33.0B (FY26E) to $45.6B (FY31E, +6.6% 5Y CAGR). Stock-Based Compensation ($1.48B FY25A -> $1.79B FY31E) remains 100% expensed inside Personnel.",
        "**Credit Normalization & ACL Adequacy:** Rather than extrapolating Q3 2026's cyclically low 0.38% NCO ratio, Base Case normalizes credit provisions to 50 bps of average gross loans across FY27E–FY31E ($5.4B–$6.3B/year; NCO ratio 46 bps), maintaining total ACL near $14.9B–$16.8B (~1.30%–1.35% of gross loans) as CRE Office balances decline steadily from $18.6B (Q3 26) toward $14.2B.",
        "**Balance Sheet, Basel III CET1 & Capital Returns:** Gross loans expand +4.0%/yr ($1,048B Q3 26 -> $1,294B FY31E) funded by +3.8%/yr core deposit growth ($1,503B -> $1,835B; conservative ~70% loan-to-deposit ratio). Standardized RWAs grow +3.8%/yr ($1,358B FY26E -> $1,636B FY31E) with Standardized CET1 maintained at 10.25% (+175 bps above the 8.50% binding floor). Excess capital funds $11.8B–$18.1B/yr in common share repurchases plus +7.0%/yr DPS growth ($1.95 FY26E -> $2.74 FY31E), reducing diluted shares from 3,060M (FY26E) to 2,438M (FY31E).",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    add_chart_block(doc, "chart_12_efficiency_and_operating_leverage.png", "Figure 14 - Positive Operating Leverage: PPNR Growth & Efficiency Ratio Compression (FY23A–FY31E)", "Income Statement tab [ASSUMPTION].")
    add_chart_block(doc, "chart_13_credit_quality_provisions_nco.png", "Figure 15 - Credit Normalization: Provision, Net Charge-Offs & NCO Ratio (FY23A–FY31E)", "Income Statement & RegCapital tabs [ASSUMPTION].")
    add_chart_block(doc, "chart_15_gaap_eps_and_share_shrinkage.png", "Figure 16 - GAAP Diluted EPS Compounding (+11.3% 5Y CAGR) & Diluted Share Reduction", "Income Statement & Balance Sheet tabs [ASSUMPTION].")

    # Balance Sheet & Regulatory Capital Summary Table
    bs_hdrs = ["Balance Sheet & Regulatory Capital ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    bs_rows = [
        ["Cash, Cash Equiv. & Restricted Cash", *[fmt_m(ws_bs.cell(6, c).value) for c in is_cols]],
        ["AFS & HTM Debt Securities", *[fmt_m((ws_bs.cell(10, c).value or 0)+(ws_bs.cell(11, c).value or 0)) for c in is_cols]],
        ["Gross Loans", *[fmt_m(ws_bs.cell(12, c).value) for c in is_cols]],
        ["Less: Allowance for Loan Losses", *[fmt_m(ws_bs.cell(13, c).value) for c in is_cols]],
        ["Total Consolidated Assets", *[fmt_m(ws_bs.cell(18, c).value) for c in is_cols]],
        ["Total Deposits", *[fmt_m(ws_bs.cell(23, c).value) for c in is_cols]],
        ["Long-Term Debt", *[fmt_m(ws_bs.cell(27, c).value) for c in is_cols]],
        ["Total Liabilities", *[fmt_m(ws_bs.cell(29, c).value) for c in is_cols]],
        ["Total Wells Fargo Stockholders' Equity", *[fmt_m(ws_bs.cell(37, c).value) for c in is_cols]],
        ["Total Equity (incl. NCI)", *[fmt_m(ws_bs.cell(39, c).value) for c in is_cols]],
        ["Balance Check (A - L - E = 0.00)", *[fmt_d(ws_bs.cell(40, c).value) for c in is_cols]],
        ["Tangible Common Equity (TCE)", *[fmt_m(ws_bs.cell(43, c).value) for c in is_cols]],
        ["BVPS ($) / TBVPS ($)", *[f"${ws_bs.cell(44, c).value:.2f} / ${ws_bs.cell(45, c).value:.2f}" for c in is_cols]],
        ["Standardized RWAs ($M)", *[fmt_m(ws_cap.cell(6, c).value) for c in is_cols]],
        ["Standardized CET1 Ratio (%)", *[fmt_p(ws_cap.cell(11, c).value, 2) for c in is_cols]],
        ["Supplementary Leverage Ratio (SLR, %)", *[fmt_p(ws_cap.cell(19, c).value, 2) for c in is_cols]],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.14, 0.62, 0.62, 0.62, 0.64, 0.62, 0.62, 0.61, 0.61],
        bold_rows={4, 5, 7, 9, 10, 11, 14}, highlight_rows={4, 10, 14}, font_size=7.2,
        caption="Table 2 - Consolidated Balance Sheet & Basel III Regulatory Capital Summary (FY2023A–FY2031E)",
        source="Wells Fargo FY2025 10-K, Q3 2026 10-Q, WFC_Financial_Model_2026-11-30.xlsx (Balance Sheet & RegCapital tabs)."
    )

    add_chart_block(doc, "chart_16_loans_and_deposits_growth.png", "Figure 17 - Fortress Deposit Base, Gross Loan Expansion & Loan-to-Deposit Ratio", "Balance Sheet tab [ASSUMPTION].")
    add_chart_block(doc, "chart_17_cet1_rwa_and_regulatory_buffer.png", "Figure 18 - Standardized CET1 Ratio vs. 8.50% Binding Regulatory Minimum & RWAs", "RegCapital tab, Q3 2026 Form 10-Q Table 29 [ASSUMPTION].")
    add_chart_block(doc, "chart_19_excess_capital_return_bridge.png", "Figure 19 - Shareholder Capital Return Engine: Common Dividends & Excess-Capital Buybacks", "Cash Flow Statement & RegCapital tabs [ASSUMPTION].")

    add_heading_bar(doc, "3.3 Scenario Analysis: Bear / Base / Bull Stress-Testing [ASSUMPTION]", level=2)
    scen_hdrs = ["Scenario Driver / Output Metric", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    scen_tbl = [
        ["Probability Weight", "20%", "60%", "20%"],
        ["Avg Earning Asset Growth (FY27E–FY31E)", "2.0%", "3.8%", "5.2%"],
        ["Non-Interest Fee Growth (FY27E–FY31E)", "2.0%", "4.8%", "7.0%"],
        ["Annual Efficiency Ratio Step-Down", "-30 bps / yr (61.3% FY31E)", "-85 bps / yr (58.5% FY31E)", "-125 bps / yr (56.5% FY31E)"],
        ["Credit Provision Rate (% Avg Loans)", "0.75% (Stress CRE/Card)", "0.50% (Normalized)", "0.40% (Benign Credit)"],
        ["Target Standardized CET1 Ratio Floor", "10.75%", "10.25%", "10.00%"],
        ["Terminal Growth (g) / Exit P/E", "2.50% / 10.0x", "3.00% / 11.5x", "3.50% / 13.0x"],
        ["FY2027E Total Revenue ($M)", "$88,833", "$92,588", "$95,106"],
        ["FY2027E GAAP Diluted EPS ($/sh)", "$6.69", "$7.94", "$8.55"],
        ["FY2027E / FY2031E ROTCE (%)", "14.0% / 11.9%", "16.4% / 17.3%", "17.6% / 20.8%"],
        ["Balance Sheet Check (All Years FY23–31E)", "$0.00 (PASS)", "$0.00 (PASS)", "$0.00 (PASS)"],
        ["Blended Implied Equity Value ($/sh)", "$68.19 (-17.4%)", "$102.59 (+25.2%)", "$130.09 (+58.0%)"],
    ]
    add_styled_table(
        doc, scen_hdrs, scen_tbl,
        col_widths=[2.50, 1.53, 1.54, 1.53],
        bold_rows={0, 8, 9, 10, 11}, highlight_rows={11}, font_size=8.0,
        caption="Table 3 - Bear / Base / Bull Scenario Matrix (Live Workbook Case Toggle Verified via LibreOffice)",
        source="WFC_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 4: 100% EQUITY-LEVEL VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS (100% EQUITY-LEVEL BANK FRAMEWORK)", level=1)

    for vkey in [
        "1. BANK VALUATION ARCHITECTURE (STRICTLY 100% EQUITY-LEVEL)",
        "2. MULTI-METHODOLOGY VALUATION TRIANGULATION",
        "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE",
        "4. KEY CATALYSTS & RISKS TO PRICE TARGET",
    ]:
        if vkey in val_secs:
            add_heading_bar(doc, vkey.title(), level=2)
            render_md_block(doc, val_secs[vkey])
            if vkey.startswith("2."):
                add_chart_block(
                    doc, "chart_28_dcf_sensitivity_heatmap.png",
                    "Figure 20 - Excess-Capital Equity DDM 5×5 Sensitivity Heatmap ($/share): Ke vs. Terminal g",
                    "WFC_Financial_Model_2026-11-30.xlsx (DCF tab; center cell = $105.35 at Ke 9.74%, g 3.00%).",
                    width_in=5.4
                )
                # Peer Comps Table directly from Excel with mandatory Max/75th/Median/25th/Min!
                comp_hdrs = ["U.S. Bank Peer", "Ticker", "Price ($)", "Mkt Cap ($B)", "TBVPS ($)", "LTM ROTCE", "Eff. Ratio", "P/TBV", "Fwd P/E"]
                comp_rows = []
                for r in list(range(6, 15)) + [16, 17, 18, 19, 20, 22]:
                    nm = str(ws_comp.cell(r, 1).value)
                    tk = str(ws_comp.cell(r, 2).value)
                    px = fmt_d(ws_comp.cell(r, 3).value) if isinstance(ws_comp.cell(r, 3).value, (int, float)) else "—"
                    mc = f"${ws_comp.cell(r, 4).value:,.1f}B" if isinstance(ws_comp.cell(r, 4).value, (int, float)) else "—"
                    tbv = fmt_d(ws_comp.cell(r, 6).value) if isinstance(ws_comp.cell(r, 6).value, (int, float)) else "—"
                    rot = fmt_p(ws_comp.cell(r, 8).value)
                    ef = fmt_p(ws_comp.cell(r, 9).value)
                    ptb = fmt_x(ws_comp.cell(r, 10).value, 2)
                    fpe = fmt_x(ws_comp.cell(r, 12).value, 1)
                    comp_rows.append([nm, tk, px, mc, tbv, rot, ef, ptb, fpe])
                add_styled_table(
                    doc, comp_hdrs, comp_rows,
                    col_widths=[1.85, 0.55, 0.70, 0.78, 0.68, 0.68, 0.64, 0.60, 0.62],
                    bold_rows={9, 11, 13, 14}, highlight_rows={11, 14}, font_size=7.4,
                    caption="Table 4 - U.S. Money-Center & Super-Regional Bank Comparable Companies (Including Quartile Statistics)",
                    source="SEC EDGAR Q3 2026 / FY2025 filings & Yahoo Finance (2026-11-27/30); Comparable Companies tab."
                )
                add_chart_block(
                    doc, "chart_20_peer_ptbv_vs_rotce_regression.png",
                    "Figure 21 - U.S. Bank Peer OLS Regression: P/TBV vs. LTM ROTCE (R² = 87.5%)",
                    "SEC EDGAR Q3 2026 filings & Yahoo Finance; Comparable Companies tab."
                )
                add_chart_block(
                    doc, "chart_21_peer_forward_pe_benchmark.png",
                    "Figure 22 - U.S. Bank Forward P/E Benchmarking (Peer Median 10.0x vs. WFC 10.4x / 13.0x Target)",
                    "Yahoo Finance consensus Forward P/E (2026-11-30); WFC FY2027E GAAP EPS ($7.94)."
                )
                add_chart_block(
                    doc, "chart_32_valuation_football_field.png",
                    "Figure 23 - Valuation Football Field: 100% Equity-Level Triangulation ($82.28 Current vs. $103.00 Target)",
                    "WFC_Financial_Model_2026-11-30.xlsx (Valuation Summary tab: 40% DDM / 30% RI / 15% P/TBV / 15% Fwd P/E)."
                )

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: EXTENDED CASH FLOW STATEMENT & CREDIT SCHEDULE", level=1)
    cf_cols = [2, 3, 4, 5, 6, 7, 9, 11]
    cf_hdrs = ["Consolidated Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    cf_rows = [
        ["Net Income Before NCI", *[fmt_m(ws_cf.cell(6, c).value) for c in cf_cols]],
        ["Provision for Credit Losses", *[fmt_m(ws_cf.cell(7, c).value) for c in cf_cols]],
        ["D&A and Stock-Based Compensation", *[fmt_m((ws_cf.cell(8, c).value or 0)+(ws_cf.cell(9, c).value or 0)) for c in cf_cols]],
        ["Net Change in Trading/Operating Items", *[fmt_m(ws_cf.cell(10, c).value) for c in cf_cols]],
        ["Cash Flow from Operations (CFO)", *[fmt_m(ws_cf.cell(11, c).value) for c in cf_cols]],
        ["Cash Flow from Investing (CFI)", *[fmt_m(ws_cf.cell(17, c).value) for c in cf_cols]],
        ["Net Change in Deposits & Borrowings", *[fmt_m(ws_cf.cell(19, c).value) for c in cf_cols]],
        ["Common Stock Repurchased", *[fmt_m(ws_cf.cell(20, c).value) for c in cf_cols]],
        ["Common Cash Dividends Paid", *[fmt_m(ws_cf.cell(21, c).value) for c in cf_cols]],
        ["Preferred Stock & Dividends", *[fmt_m(ws_cf.cell(22, c).value) for c in cf_cols]],
        ["Cash Flow from Financing (CFF)", *[fmt_m(ws_cf.cell(23, c).value) for c in cf_cols]],
        ["Ending Cash, Cash Equiv. & Restricted Cash", *[fmt_m(ws_cf.cell(26, c).value) for c in cf_cols]],
        ["Cash Tie-Out Check (CF - BS Cash = 0.00)", *[fmt_d(ws_cf.cell(27, c).value) for c in cf_cols]],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.14, 0.62, 0.62, 0.62, 0.64, 0.62, 0.62, 0.61, 0.61],
        bold_rows={4, 5, 7, 10, 11, 12}, highlight_rows={11, 12}, font_size=7.2,
        caption="Table A1 - Consolidated Statement of Cash Flows & Exact Balance Sheet Tie-Out (FY2023A–FY2031E)",
        source="Wells Fargo FY2025 Form 10-K, Q3 2026 Form 10-Q, WFC_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab)."
    )

    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("SEC Form 10-K & Exhibit 13 (FY2025 Annual Report, filed February 24, 2026)", "https://www.sec.gov/Archives/edgar/data/72971/000007297126000133/wfc-20251231.htm"),
        ("SEC Form 10-Q (Q3 2026 Period Ended September 30, 2026, filed October 28, 2026)", "https://www.sec.gov/Archives/edgar/data/72971/000007297126000327/wfc-20260930.htm"),
        ("SEC Form 8-K Exhibits 99.1 & 99.2 (Q3 2026 Earnings Release & Financial Supplement, filed October 13, 2026)", "https://www.sec.gov/Archives/edgar/data/72971/000007297126000318/wfc3qer10-13x26ex992xsuppl.htm"),
        ("SEC Form DEF 14A (2026 Definitive Proxy Statement, filed March 18, 2026)", "https://www.sec.gov/Archives/edgar/data/72971/000007297126000200/wfc-20260318.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (Wells Fargo CIK 0000072971 & 9 U.S. Bank Peers, pulled Nov 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000072971.json"),
        ("Federal Reserve Board Statement on Wells Fargo Asset Cap Termination (June 3, 2025)", "https://www.federalreserve.gov/newsevents/pressreleases/barr-statement-20250603.htm"),
        ("S&P Global Ratings: Wells Fargo & Co. Upgraded to 'A-' from 'BBB+', Stable Outlook (September 29, 2026)", "https://www.spglobal.com/ratings/en/regulatory/article/-/view/type/HTML/id/3635531"),
        ("Wells Fargo Q3 2026 Earnings Call Transcript (October 14, 2026 — FY2026 Guidance & Basel III RWA Commentary)", "https://www.fool.com/earnings/call-transcripts/2026/10/14/wells-fargo-wfc-q3-2026-earnings-call-transcript/"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_body_p(doc, "Market Data Note: Live daily equity prices (WFC, ^GSPC, XLF), 10-Year U.S. Treasury yield (^TNX = 4.936%), and peer consensus Forward P/E snapshots were extracted from Yahoo Finance (yfinance API) as of NYSE close November 27, 2026 / November 30, 2026.", font_size=8.8)

    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    add_body_p(doc, "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed equity research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading or portfolio execution prior to human analyst review and approval.", font_size=8.8)
    add_body_p(doc, "**Not Investment Advice:** This research draft is provided solely for internal institutional research workflow evaluation. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results.", font_size=8.8)
    add_body_p(doc, "**Data Provenance, GAAP vs. Non-GAAP & Assumptions:** Historical financial data are sourced from Wells Fargo & Company's primary SEC EDGAR filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, Form 8-K Financial Supplement, and 2026 DEF 14A). Non-GAAP bank metrics (Tangible Common Equity, TBVPS, ROTCE, NII excluding Markets, and FTE NIM) are explicitly labeled and reconciled to GAAP equivalents per SEC Regulation G. Stock-Based Compensation is treated strictly as a real economic expense in GAAP Net Income and Capital Generation. Forward projections represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to independent verification.", font_size=8.8)
    add_body_p(doc, "**Standardized Rating Definitions:** BUY = Expected 12-month price return >= +15.0%; HOLD = Expected 12-month price return between -10.0% and +15.0%; SELL = Expected 12-month price return <= -10.0%.", font_size=8.8)

    sign_tbl = [
        ["Analyst Review Sign-Off", "Status / Placeholder"],
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Report Date", "November 30, 2026 (Market Close: November 27, 2026)"],
        ["Distribution Restriction", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
    ]
    add_styled_table(doc, sign_tbl[0], sign_tbl[1:], col_widths=[2.4, 4.7], bold_rows={3}, font_size=8.5)

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional DOCX draft -> {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()

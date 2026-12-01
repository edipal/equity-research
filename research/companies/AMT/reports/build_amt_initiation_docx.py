#!/usr/bin/env python3
"""
Task 5: Institutional Initiation Report DOCX Assembly for American Tower Corporation (NYSE: AMT).
Programmatically assembles research/companies/AMT/reports/AMT_Initiation_Report_2026-11-30.docx
from:
  - Task 1: AMT_Research_Document_2026-11-30.md (verbatim Company 101 prose converted cleanly to DOCX)
  - Task 2 & 3: AMT_Financial_Model_2026-11-30.xlsx (data_only=True cached LibreOffice values)
  - Task 3: AMT_Valuation_Analysis_2026-11-30.md & thesis.md
  - Task 4: 23 high-resolution 300 DPI PNG charts in reports/charts/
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

# =============================================================================
# Paths & Constants
# =============================================================================
ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/AMT")
MODEL_PATH = ROOT / "models" / "AMT_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "AMT_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "AMT_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "AMT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
LIGHT_BLUE_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FB"
WARN_BG_HEX = "FFF4E5"
TOTAL_BG_HEX = "E8EEF5"
BORDER_HEX = "BFCDDB"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
BLUE_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)
GREEN_RGB = RGBColor(0x16, 0x65, 0x34)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

DRAFT_BANNER = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"

# =============================================================================
# Load Excel Model Cached Values (LibreOffice-Recalculated)
# =============================================================================
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_reit = wb["REIT & AFFO Schedule"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_scen = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comps = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]


def v(ws, row: int, col: int):
    return ws.cell(row, col).value


def f_num(val, decimals: int = 1, prefix: str = "", suffix: str = "") -> str:
    if val is None or val == "" or isinstance(val, str):
        return str(val) if val not in (None, "") else "—"
    n = float(val)
    if abs(n) < 1e-9:
        return f"{prefix}0{'.' + '0' * decimals if decimals > 0 else ''}{suffix}"
    if n < 0:
        return f"({prefix}{abs(n):,.{decimals}f}{suffix})"
    return f"{prefix}{n:,.{decimals}f}{suffix}"


def f_pct(val, decimals: int = 1) -> str:
    if val is None or isinstance(val, str):
        return str(val) if val else "—"
    return f"{float(val) * 100:.{decimals}f}%"


def f_mult(val, decimals: int = 1) -> str:
    if val is None or isinstance(val, str):
        return str(val) if val else "—"
    return f"{float(val):.{decimals}f}x"


# =============================================================================
# XML & python-docx Helper Utilities
# =============================================================================
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top: int = 45, bottom: int = 45, left: int = 75, right: int = 75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = BORDER_HEX, outer_none: bool = False) -> None:
    tblPr = table._tbl.tblPr
    style = "none" if outer_none else "single"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="{style}" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:bottom w:val="{style}" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:insideH w:val="{style}" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_paragraph_shading(paragraph, fill_hex: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    pPr.append(shd)


def set_paragraph_bottom_border(paragraph, color_hex: str = NAVY_HEX, sz: str = "12") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)

    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_italic: bool = False) -> None:
    """
    Parse inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into native Word runs
    leaving ZERO raw markdown tokens (#, **, `, [](url)) in the rendered DOCX/PDF.
    """
    # Normalize escaped asterisks or stray markdown escapes
    clean = text.replace("\\*", "*").replace("\\$", "$")
    # Tokenize markdown links, bold, italic, inline code
    token_re = re.compile(
        r'(\[[^\]]+\]\(https?://[^\)]+\)|\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)'
    )
    pos = 0
    for m in token_re.finditer(clean):
        if m.start() > pos:
            r = paragraph.add_run(clean[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lm = re.match(r'^\[([^\]]+)\]\((https?://[^\)]+)\)$', tok)
            if lm:
                add_hyperlink(paragraph, lm.group(1), lm.group(2), font_size=base_size)
        elif tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = paragraph.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = paragraph.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = paragraph.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = base_italic
        pos = m.end()
    if pos < len(clean):
        tail = clean[pos:].replace("`", "").replace("**", "")
        r = paragraph.add_run(tail)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.italic = base_italic


def add_section_h1(doc: Document, title: str, page_break_before: bool = False) -> None:
    if page_break_before:
        doc.add_page_break()
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    set_paragraph_bottom_border(p, NAVY_HEX, "10")


def add_section_h2(doc: Document, title: str) -> None:
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = BLUE_RGB


def add_section_h3(doc: Document, title: str) -> None:
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5, italic: bool = False, color=DARK_RGB) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_rich_runs(p, text, base_size=size, base_color=color, base_italic=italic)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "• ", space_after: float = 3.2, size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size, base_color=DARK_RGB)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 6.0) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.exists(), f"Missing chart file: {img_path}"
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    rs = sp.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = GRAY_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    title: str | None = None,
    source: str | None = None,
    col_widths: list[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    left_align_cols: set[int] | None = None,
) -> None:
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.color.rgb = NAVY_RGB

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    left_align_cols = left_align_cols if left_align_cols is not None else {0}

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        if col_widths:
            cell.width = Inches(col_widths[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx in left_align_cols else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for r_idx, r_data in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        set_row_cant_split(row)
        is_bold = r_idx in bold_rows
        is_hl = r_idx in highlight_rows
        fill = LIGHT_BLUE_HEX if is_hl else (TOTAL_BG_HEX if is_bold else (ZEBRA_HEX if r_idx % 2 == 1 else "FFFFFF"))
        for c_idx, val in enumerate(r_data):
            cell = row.cells[c_idx]
            if col_widths:
                cell.width = Inches(col_widths[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if fill != "FFFFFF":
                set_cell_shading(cell, fill)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx in left_align_cols else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold or is_hl
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5.5)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = GRAY_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into top-level ## sections preserving exact prose lines."""
    sections: dict[str, list[str]] = {}
    cur = "_header"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Convert Task 1 markdown lines verbatim into native Word paragraphs, bullets, headings & tables."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_h2(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("#### "):
            add_section_h3(doc, ln[5:].strip())
            i += 1
            continue
        # Markdown pipe table
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            raw_headers = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < n and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            # Bold last row if it says Consolidated Total
            b_rows = {len(t_rows) - 1} if t_rows and "Consolidated" in t_rows[-1][0] else set()
            left_cols = {0, 1, len(raw_headers) - 1} if len(raw_headers) >= 7 else {0}
            add_styled_table(
                doc, raw_headers, t_rows,
                bold_rows=b_rows, font_size=7.6, left_align_cols=left_cols,
            )
            continue
        # Bullet list
        if ln.startswith("- "):
            add_bullet_p(doc, ln[2:].strip(), bullet_char="• ")
            i += 1
            continue
        # Numbered list
        num_m = re.match(r'^(\d+)\.\s+(.*)$', ln)
        if num_m:
            add_bullet_p(doc, num_m.group(2).strip(), bullet_char=f"{num_m.group(1)}. ")
            i += 1
            continue
        # Footnote italic line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            add_body_p(doc, ln.strip("*"), space_after=4.5, size=8.1, italic=True, color=GRAY_RGB)
            i += 1
            continue
        # Normal prose paragraph (join soft-wrapped lines if needed, though Task 1 paragraphs are single-line)
        add_body_p(doc, ln)
        i += 1


# =============================================================================
# Document Initialization & Headers / Footers
# =============================================================================
def init_doc() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.62)
    section.bottom_margin = Inches(0.62)
    section.left_margin = Inches(0.68)
    section.right_margin = Inches(0.68)
    section.different_first_page_header_footer = True

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Subsequent-pages Header
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("INITIATING COVERAGE  |  American Tower Corporation (NYSE: AMT)  |  November 30, 2026  |  DRAFT")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.0)
    hr.font.color.rgb = GRAY_RGB
    set_paragraph_bottom_border(hp, BORDER_HEX, "4")

    # Footer on Page 1 & Subsequent Pages
    for ftr in (section.first_page_footer, section.footer):
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r1 = fp.add_run(f"{DRAFT_BANNER}    |    Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.6)
        r1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.6)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.6)
        r2.font.color.rgb = GRAY_RGB
        r_tot = fp.add_run()
        r_tot.font.name = "Calibri"
        r_tot.font.size = Pt(7.6)
        r_tot.font.color.rgb = GRAY_RGB
        add_field(r_tot, "NUMPAGES")

    return doc


# =============================================================================
# PAGE 1: INITIATING COVERAGE TEARSHEET (Built with Reconciled Final Numbers)
# =============================================================================
def build_page_1(doc: Document) -> None:
    # 1. Prominent Draft Banner
    b_p = doc.add_paragraph()
    b_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b_p.paragraph_format.space_before = Pt(0)
    b_p.paragraph_format.space_after = Pt(3)
    set_paragraph_shading(b_p, WARN_BG_HEX)
    rb = b_p.add_run(DRAFT_BANNER)
    rb.font.name = "Calibri"
    rb.font.size = Pt(8.5)
    rb.font.bold = True
    rb.font.color.rgb = RED_RGB

    # 2. Institutional Title Bar
    t_p = doc.add_paragraph()
    t_p.paragraph_format.space_before = Pt(1)
    t_p.paragraph_format.space_after = Pt(4)
    set_paragraph_shading(t_p, NAVY_HEX)
    rt1 = t_p.add_run("  INITIATING COVERAGE  |  AMERICAN TOWER CORPORATION (NYSE: AMT)")
    rt1.font.name = "Calibri"
    rt1.font.size = Pt(12.5)
    rt1.font.bold = True
    rt1.font.color.rgb = WHITE_RGB
    rt2 = t_p.add_run("    |    November 30, 2026")
    rt2.font.name = "Calibri"
    rt2.font.size = Pt(9.5)
    rt2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # 3. Top Two-Column Split: Rating Box + Analyst Block (Left) | Figure 1 Chart (Right)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    set_table_borders(top_tbl, outer_none=True)
    left_cell = top_tbl.rows[0].cells[0]
    right_cell = top_tbl.rows[0].cells[1]
    left_cell.width = Inches(3.05)
    right_cell.width = Inches(4.09)
    set_cell_margins(left_cell, top=20, bottom=20, left=30, right=70)
    set_cell_margins(right_cell, top=20, bottom=20, left=50, right=10)

    # Left: Rating Box Sub-Table
    lp0 = left_cell.paragraphs[0]
    lp0.paragraph_format.space_before = Pt(0)
    lp0.paragraph_format.space_after = Pt(2)
    set_paragraph_shading(lp0, LIGHT_BLUE_HEX)
    r_hd = lp0.add_run("  RATING: HOLD   |   12M TARGET: $200.00 (+8.1%)")
    r_hd.font.name = "Calibri"
    r_hd.font.size = Pt(9.2)
    r_hd.font.bold = True
    r_hd.font.color.rgb = NAVY_RGB

    kv_lines = [
        ("Rating (Buy ≥+15% / Hold / Sell ≤-10%):", "Hold"),
        ("Price (Nov 27, 2026 Close):", "$184.93"),
        ("12-Month Price Target:", "$200.00 (+8.1% Price)"),
        ("Expected 12M Total Return (incl. Div):", "+12.0% (3.87% Yield)"),
        ("52-Week Trading Range:", "$160.06 – $202.50"),
        ("Market Cap (465.45M Dil. Sh.):", "$86.1B ($86,075M)"),
        ("Enterprise Value (MV-NCI Basis):", "$133.1B ($133,090M)"),
        ("Net Debt / Q3'26 Ann. Adj. EBITDA:", "$35.7B (4.9x)"),
        ("Bear / Base / Bull Targets:", "$153 / $200 / $238"),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Date / Status:", "Nov 30, 2026 | DRAFT"),
    ]
    for k, val in kv_lines:
        p = left_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0.5)
        p.paragraph_format.space_after = Pt(1.2)
        p.paragraph_format.line_spacing = 1.05
        rk = p.add_run(k + " ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.9)
        rk.font.bold = True
        rk.font.color.rgb = DARK_RGB
        rv = p.add_run(val)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.9)
        rv.font.bold = (val in ("Hold", "$200.00 (+8.1% Price)"))
        rv.font.color.rgb = NAVY_RGB if val in ("Hold", "$200.00 (+8.1% Price)") else DARK_RGB

    # Right: Figure 1 Stock Price Performance Chart
    rp0 = right_cell.paragraphs[0]
    rp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp0.paragraph_format.space_before = Pt(0)
    rp0.paragraph_format.space_after = Pt(0.5)
    rp0.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.68))
    rp1 = right_cell.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rp1.paragraph_format.space_before = Pt(0)
    rp1.paragraph_format.space_after = Pt(0)
    r_src = rp1.add_run("Source: Yahoo Finance daily close through Nov 27, 2026; internal draft target [ASSUMPTION].")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(6.8)
    r_src.font.italic = True
    r_src.font.color.rgb = GRAY_RGB

    # 4. Thesis Headline Section Bar
    sbar = doc.add_paragraph()
    sbar.paragraph_format.space_before = Pt(2)
    sbar.paragraph_format.space_after = Pt(2)
    set_paragraph_shading(sbar, LIGHT_BLUE_HEX)
    rsb = sbar.add_run("  INITIATING COVERAGE — HOLD ($200 PT) | POST-DISH & CORESITE INFLECTION BALANCED BY 8.01% WACC & $11.3B MV NCI")
    rsb.font.name = "Calibri"
    rsb.font.size = Pt(8.6)
    rsb.font.bold = True
    rsb.font.color.rgb = NAVY_RGB

    # 5. Four Quantified Square Bullets
    p1_bullets = [
        "**Initiate at Hold with $200.00 12M Target (+8.1% Price / +12.0% Total Return).** We initiate coverage on American Tower Corporation (NYSE: AMT) at Hold ($199.68 blended raw fair value; +8.1% price upside vs. $184.93 close on Nov 27, 2026, plus 3.87% dividend yield from $7.16/sh annualized payout). Both price (+8.1%) and total return (+12.0%) sit within our Hold band (-10% to +15%), supported by symmetric Bear / Base / Bull scenarios ($153 / $200 / $238; probability-weighted EV $197.69).",
        "**Post-DISH U.S. Rebound & CoreSite AI Compounding Drive 5.6% Revenue CAGR [ASSUMPTION].** The Nov 23, 2026 proposed $525M DISH/EchoStar FCC Trust cash settlement resolves AMT's top U.S. overhang as 100% DISH churn laps into a +3.0%–4.2% U.S. & Canada revenue recovery in FY27E–FY28E alongside April 2027 Upper C-Band spectrum auctions. CoreSite Data Centers (+16.1% FY26E guide to $1,223M; raised three times in 2026) compounds at 12.0% FY26E–FY31E CAGR, lifting Consolidated Revenue from $11.07B (FY26E) to $14.50B (FY31E).",
        "**8.01% WACC & $12.24B 2027–2028 Debt Refinancing Wall Dampen Near-Term AFFO Growth.** With 10Y Treasury yields at 4.94% and REIT tax status limiting debt shields (7.0% cash tax rate → 4.88% after-tax Kd), gross-cap WACC reaches 8.01%. Rolling $4.73B of 2027 maturities (2.52% avg coupon) and $7.51B of 2028 notes into ~5.30%–5.75% USD / 4.20%–4.50% EUR paper limits FY27E Attributable AFFO/sh growth to +2.7% ($11.47 vs. $11.17 FY26E) before re-accelerating to +6.7%–7.6% in FY28E–FY31E.",
        "**$11.31B Fair-Value NCI Clips Parent Upside by $10.87/sh; Rate Pullback or <$174 Entry Unlocks Buy.** Marking Stonepeak's converted 36% CoreSite stake ($5.99B) and CDPQ/Allianz/PGGM's 53.5% ATC Europe stake ($5.32B) to Fair Value deducts $5.06B ($10.87/sh) more than Book NCI ($6.25B). Key upgrade triggers: pullback below <$174/sh, 10Y UST falling ≤4.40% (every -50 bps WACC adds +$32.66/sh to Perpetuity DCF), or favorable H1 2027 AT&T Mexico arbitration outcome.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■ ", space_after=1.6, size=8.05)

    # 6. Page 1 Compact Financial & Valuation Summary Table (FY2024A–FY2028E)
    cols = [4, 5, 7, 8, 9]  # FY24A, FY25A, FY26E, FY27E, FY28E
    headers = ["Summary Financials ($M, except per-share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cur_ev = float(v(ws_dcf, 15, 3))
    cur_px = float(v(ws_dcf, 6, 3))
    rows = [
        ["Total Operating Revenues"] + [f_num(v(ws_is, 8, c), 1, "$") for c in cols],
        ["YoY Revenue Growth (%)"] + [f_pct(v(ws_is, 9, c), 1) for c in cols],
        ["Gross Margin (excl. D&A, %)"] + [f_pct(v(ws_is, 14, c), 1) for c in cols],
        ["GAAP EBITDA (Post-SBC)"] + [f_num(v(ws_is, 43, c), 1, "$") for c in cols],
        ["Management Adjusted EBITDA (Non-GAAP)"] + [f_num(v(ws_is, 45, c), 1, "$") for c in cols],
        ["Adjusted EBITDA Margin (%)"] + [f_pct(v(ws_is, 46, c), 1) for c in cols],
        ["GAAP Diluted EPS ($)"] + [f_num(v(ws_is, 40, c), 2, "$") for c in cols],
        ["Attributable AFFO / Diluted Share (Non-GAAP)"] + [f_num(v(ws_reit, 18, c), 2, "$") for c in cols],
        ["P / Attributable AFFO (at $184.93)"] + [f_mult(cur_px / float(v(ws_reit, 18, c)), 1) for c in cols],
        ["EV / Adjusted EBITDA (MV-NCI EV $133.1B)"] + [f_mult(cur_ev / float(v(ws_is, 45, c)), 1) for c in cols],
    ]
    add_styled_table(
        doc, headers, rows,
        source="AMT FY2025 Form 10-K (filed Feb 24, 2026), Q3 2026 Form 10-Q, internal draft model (A = actual; E = [ASSUMPTION]). GAAP & Non-GAAP separated explicitly.",
        col_widths=[2.64, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_rows={0, 4, 7},
        font_size=7.3,
        left_align_cols={0},
    )


# =============================================================================
# PAGE 2: TABLE OF CONTENTS
# =============================================================================
def build_page_2_toc(doc: Document) -> None:
    add_section_h1(doc, "Table of Contents", page_break_before=True)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    r_toc = p.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    # Clean institutional coverage roadmap summary below live Word TOC
    add_body_p(
        doc,
        "Note: Live Word Table of Contents fields populate automatically upon LibreOffice / Word pagination. "
        "Below is the structural map of this institutional initiating coverage draft:",
        size=8.4, italic=True, color=GRAY_RGB, space_after=5,
    )
    toc_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "Rating Box (Hold | $200 PT), Figure 1 Stock Chart, 4 Key Thesis Bullets, Summary Financials"],
        ["Section 1", "Investment Thesis & Key Risks", "5 Quantified Thesis Pillars, Falsifiable Scorecard, 12 Risks Across 4 Categories, Catalysts"],
        ["Section 2", "Company Overview (Company 101)", "Business Model, 30-Year History, Management Bios (DEF 14A), Products, Customers, Industry & Comps"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY23A–FY31E Operating Model, Segment Drivers, AFFO Reconciliation, Cash Flows, Debt Wall, Scenarios"],
        ["Section 4", "Valuation Analysis & Rating Framework", "8.01% WACC, 5Y DCF & 5×5 Heatmaps, 7-Peer Comps, SOTP NAV ($11.3B MV NCI), Football Field"],
        ["Appendix A", "Extended Model & Scenario Driver Tables", "Bear/Base/Bull Driver Matrix & Contractual Debt Maturity Schedule (FY2025 10-K)"],
        ["Appendix B", "Data Sources & Primary Filings", "Dated Clickable SEC EDGAR Hyperlinks & Market Data Disclosures"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Draft Notice, Non-Advice Disclaimer, [ASSUMPTION] Policy, Analyst Sign-Off Block"],
    ]
    add_styled_table(
        doc,
        ["Section", "Title", "Key Analytical Contents"],
        toc_rows,
        col_widths=[1.0, 2.3, 3.84],
        font_size=8.3,
        left_align_cols={0, 1, 2},
    )


# =============================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# =============================================================================
def build_section_1_thesis(doc: Document) -> None:
    add_section_h1(doc, "1. Investment Thesis & Risk Assessment", page_break_before=True)

    add_section_h2(doc, "1.1 Core Investment Thesis: Quality Operational Inflection Priced In at $184.93")
    add_body_p(
        doc,
        "We initiate coverage on **American Tower Corporation (NYSE: AMT)** with a **Hold** rating and a **12-Month Price Target of $200.00** "
        "(raw four-method blended fair value **$199.68**), implying **+8.1% price upside** from the November 27, 2026 NYSE closing price of **$184.93** "
        "and **+12.0% expected 12-month total return** inclusive of AMT's **$7.16/share annualized dividend (3.87% yield)**. "
        "Under our standardized institutional rating thresholds (**Buy ≥ +15.0%**, **Hold -10.0% to +15.0%**, **Sell ≤ -10.0%**), both price return "
        "and dividend-inclusive total return fall squarely within the Hold corridor.",
    )
    add_body_p(
        doc,
        "American Tower enters 2027 on its cleanest operational footing in five years. Under CEO Steven Vondran (appointed February 2024), management "
        "has systematically exited low-ROIC emerging markets (India for $2.16B in September 2024; Australia, New Zealand, South Africa Fiber, Philippines, "
        "Bangladesh, and the pending $202M ATC Canada divestiture), brought net leverage below its 5.0x ceiling (4.9x as of Q3 2026), scaled **CoreSite "
        "Data Centers** into a **+16.1% YoY AI-edge compounding engine** ($1,223M FY26E revenue midpoint), expanded share buyback capacity to **$3.1 billion**, "
        "and announced the November 23, 2026 proposed **$525 million DISH/EchoStar FCC Trust litigation settlement**. Once 100% DISH Wireless churn laps at "
        "year-end 2026, U.S. & Canada organic billings are poised to re-accelerate from ~0.5% in FY2026E back toward **+3.5%–4.5% in FY2027E–FY2028E** [ASSUMPTION], "
        "catalyzed further by the FCC's April 2027 Upper C-Band (160 MHz) spectrum auction.",
    )
    add_body_p(
        doc,
        "Yet three structural valuation headwinds prevent us from assigning a Buy rating at $184.93: **(1) Higher-for-Longer Benchmark Rates** "
        "(10-Year U.S. Treasury at **4.94%** on Nov 27, 2026 driving an **8.01% gross-capitalization WACC** due to minimal 7.0% REIT debt tax shields); "
        "**(2) A $12.24 Billion 2027–2028 Refinancing Wall** rolling pandemic-era 2.52%–4.15% senior notes into **5.30%–5.75% USD / 4.20%–4.50% EUR** "
        "paper (per Nov 13 & Nov 25, 2026 Form 8-Ks), capping FY2027E Attributable AFFO/share growth at just **+2.7%** ($11.47 vs. $11.17 FY26E) [ASSUMPTION]; "
        "and **(3) $11.31 Billion of Fair-Value Noncontrolling Interest (MV NCI) Leakage** from Stonepeak's converted **36.0% common stake in CoreSite** "
        "(Aug 8, 2026 conversion) and CDPQ/Allianz/PGGM's **53.5% economic stake in ATC Europe**, which deducts **$5.06B ($10.87/sh)** more than carrying "
        "Book NCI ($6.25B) in intrinsic equity bridges.",
    )

    add_section_h2(doc, "1.2 Five Investment Thesis Pillars & Falsifiable Scorecard")
    scorecard_rows = [
        ["1. Post-DISH U.S. Tower Inflection", "DISH $525M FCC Trust closes by Q1'27; U.S. Organic Billings rebound from ~0.5% (FY26E) to +3.5%–4.5% in FY27E–FY28E.", "Improving", "Settlement fails Bankruptcy/FCC approval OR ex-DISH U.S. organic billings <3.0%."],
        ["2. CoreSite AI-Edge Compounding", "CoreSite grows +16.1% FY26E ($1,223M) and 12.0% FY26E–31E CAGR; SOP margins expand 53.2% → 56.2% [ASSUMPTION].", "Strengthening", "CoreSite growth slows <10% OR substation/power delays push dev yields <9%."],
        ["3. Refi Drag & Rate Duration", "$4.73B (2027 @ 2.52%) & $7.51B (2028) refi at ~5.25% blended; caps FY27E Att. AFFO/sh at +2.7% ($11.47).", "Headwind", "Bull: 10Y UST ≤4.40% (+$32.66/sh DCF per -50 bps). Bear: 10Y UST >5.50%."],
        ["4. NCI & Capital Allocation", "$1.0B/yr buybacks ($3.1B auth) + $727M DISH/Canada proceeds; Net Debt/EBITDA falls 4.9x → 3.6x; $11.3B MV NCI.", "Stable", "Net leverage rises >5.3x OR dilutive M&A displaces share repurchases."],
        ["5. Emerging Market Containment", "India/APAC/Canada exits complete; AT&T Mexico arbitration ($300M rev; $60M reserves) resolves with <15% cut.", "Watch", "Adverse AT&T Mexico ruling cuts rents >25% OR EM FX triggers >$150M AFFO drag."],
    ]
    add_styled_table(
        doc,
        ["Thesis Pillar", "Initiation Baseline Expectation (Nov 30, 2026)", "Trend", "Falsification / Disconfirming Trigger"],
        scorecard_rows,
        title="Table 1 - Investment Thesis Pillars & Falsifiable Tracking Scorecard",
        source="AMT FY2025 10-K, Q3 2026 10-Q/PR, Nov 13/23/25 2026 Form 8-Ks, internal draft thesis (thesis.md) [ASSUMPTION].",
        col_widths=[1.45, 2.55, 0.85, 2.29],
        font_size=7.9,
        left_align_cols={0, 1, 2, 3},
    )

    add_chart(
        doc, "chart_15_rate_sensitivity_tnx_vs_amt.png",
        "Figure 14 - REIT Interest Rate Duration: AMT Share Price vs. 10-Year U.S. Treasury Yield (^TNX, 12M)",
        "Yahoo Finance daily close data through Nov 27, 2026; internal DCF sensitivity model.",
        width_in=5.9,
    )

    add_section_h2(doc, "1.3 Capital Allocation Discipline & Shareholder Returns")
    add_body_p(
        doc,
        "Following the completion of its India divestiture and deleveraging below 5.0x Net Debt/Adjusted EBITDA, AMT shifted decisively toward balanced "
        "capital returns. Alongside its mandatory REIT dividend ($3.28B projected in FY2026E; $7.16/sh annualized run-rate growing +4.5%/yr through FY2031E "
        "[ASSUMPTION]), the Board authorized an **additional $2.0 billion** in share repurchases on October 23, 2026 — lifting remaining authorization to "
        "**$3.1 billion (~3.6% of market cap)** after $364.6M of FY2025 buybacks and $586M YTD through October 20, 2026 (`Q3 2026 Earnings Release`, p. 2). "
        "We model **$1.0 billion of annual share repurchases** across FY2027E–FY2031E [ASSUMPTION], shrinking diluted share count from **466.2M (FY26E) "
        "to 446.5M (FY31E)** and adding ~85–95 bps per year to Attributable AFFO/share compounding while net leverage declines from **4.91x to 3.60x**.",
    )
    add_chart(
        doc, "chart_27_capital_allocation_and_ownership.png",
        "Figure 17 - Annual Capital Allocation Framework (FY2023A–FY2031E) & Institutional Ownership Structure",
        "AMT FY2025 10-K, 2026 DEF 14A (p. 78), Q3 2026 Earnings Release, internal draft model [ASSUMPTION].",
        width_in=5.95,
    )

    add_section_h2(doc, "1.4 Balanced Risk Assessment (12 Distinct Risks Across 4 Categories)")
    add_body_p(
        doc,
        "Consistent with institutional research objectivity, we highlight **12 material investment risks** spanning Company-Specific, Industry/Market, "
        "Financial, and Macroeconomic domains (`FY2025 Form 10-K`, Item 1A, pp. 10–22; `Q3 2026 Form 10-Q`, pp. 30, 55). The summary risk matrix below "
        "distills severity, likelihood, quantified exposure, and structural mitigants (detailed narrative also appears in Section 2.9).",
    )
    risk_rows = [
        ["Company", "1. Tenant Concentration & AT&T Mexico Dispute", "High", "High", "Top 4 = 59% rev; AT&T Mexico ($300M rev, $60M res.) arbitration could cut EBITDA $60–$90M/yr."],
        ["Company", "2. DISH/EchoStar $525M Settlement Closing Risk", "Medium", "Low-Med", "Contingent on definitive agreement, Bankruptcy Court & FCC Trust modification."],
        ["Company", "3. Minority JV Governance & NCI Leakage", "Medium", "High", "Stonepeak 36% CoreSite + CDPQ/Allianz/PGGM 53.5% Europe = $11.3B MV NCI & ~$435M AFFO."],
        ["Company", "4. CoreSite Power/Substation & CapEx Delays", "Medium", "Medium", "$695M FY26E dev CapEx (~38% of total) exposed to utility power bottlenecks & cost inflation."],
        ["Industry", "5. Carrier Consolidation & RAN Sharing", "High", "Medium", "European 4-to-3 M&A or LatAm churn (Oi Brazil) triggers multi-year decommissioning cycles."],
        ["Industry", "6. U.S. Wireless CapEx Cyclicality", "Medium", "High", "9M 2026 U.S. Services rev -34.5% YoY signals cautious near-term carrier field deployment."],
        ["Industry", "7. LEO Direct-to-Cell Satellite Substitution", "Medium", "Low-Med", "Starlink/AST SpaceMobile narrow rural coverage moat; terrestrial physics protects urban core."],
        ["Financial", "8. 2027–2028 Debt Refinancing Wall ($12.24B)", "High", "High", "$4.73B (2027 @ 2.52%) & $7.51B (2028) rolling into ~4.3%–5.7% notes adds ~$110–$140M interest."],
        ["Financial", "9. REIT Qualification & ≥90% Payout Mandate", "Low", "Low", "$3.3B+ annual dividends limit retained cash; mitigated by conservative 63%–64% AFFO payout."],
        ["Financial", "10. Ground Lease Expirations (80% Leased)", "Medium", "Medium", "44% of ground leases expire pre-2035; mitigated by ~$200M/yr buyouts & fragmented landlords."],
        ["Macro", "11. Higher-for-Longer Interest Rates (^TNX 4.94%)", "High", "High", "Each +50 bps WACC trims Perpetuity DCF ~$25–$27/sh; 8.51% WACC = $161.73/sh."],
        ["Macro", "12. Emerging-Market FX & Sovereign Risk", "Medium", "High", "~29% rev in LatAm/Africa; $(809.4)M GAAP FX loss in FY25 (vs +$308.3M gain in FY24)."],
    ]
    add_styled_table(
        doc,
        ["Category", "Risk Factor", "Severity", "Likelihood", "Quantified Exposure & Key Mitigant"],
        risk_rows,
        title="Table 2 - Comprehensive 12-Factor Institutional Risk Matrix",
        source="AMT FY2025 Form 10-K (Item 1A, pp. 10–22), Q3 2026 Form 10-Q (pp. 30, 55), internal risk assessment.",
        col_widths=[0.78, 1.95, 0.65, 0.72, 3.04],
        font_size=7.6,
        left_align_cols={0, 1, 2, 3, 4},
    )


# =============================================================================
# SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM TASK 1 PROSE + CHARTS)
# =============================================================================
def build_section_2_company_101(doc: Document) -> None:
    add_section_h1(doc, "2. Company Overview & Industry Landscape (Company 101)", page_break_before=True)
    md_text = RESEARCH_MD.read_text(encoding="utf-8")
    sections = parse_md_sections(md_text)

    # Map Task 1 sections and inline charts to intersperse seamlessly
    section_plan = [
        ("1. Company Overview", "2.1 Company Overview & Economic Engine", [
            ("chart_05_global_site_footprint.png",
             "Figure 5 - Global Site Footprint (147,369 Sites) & Annualized Revenue Density by Region",
             "AMT Q3 2026 Form 10-Q (Note 14, p. 28) & FY2025 Form 10-K (Note 19)."),
        ]),
        ("2. Company History & Strategic Evolution", "2.2 Company History & Strategic Evolution", [
            ("chart_06_strategic_milestones_timeline.png",
             "Figure 6 - American Tower 30-Year Corporate Evolution & 2024–2026 Portfolio Reset",
             "AMT FY2025 10-K, Q3 2026 10-Q, 2026 DEF 14A, and Nov 23, 2026 Form 8-K."),
        ]),
        ("3. Management Team & Corporate Governance", "2.3 Management Team & Corporate Governance", []),
        ("4. Products & Services", "2.4 Products, Pricing Mechanics & CoreSite Platform", [
            ("chart_08_segment_margin_comparison.png",
             "Figure 7 - Segment Operating Profit ($M) & Margin Profile Across Reporting Segments",
             "AMT FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."),
            ("chart_13_coresite_growth_engine.png",
             "Figure 12 - CoreSite Data Centers Growth Engine & 36% Stonepeak NCI Split (FY2023A–FY2031E)",
             "AMT FY2025 10-K, Q3 2026 10-Q (Note 10), internal draft model [ASSUMPTION]."),
        ]),
        ("5. Customers & Go-to-Market Strategy", "2.5 Customers & Go-to-Market Strategy", [
            ("chart_09_customer_concentration.png",
             "Figure 8 - Customer Concentration: Consolidated Top 4 Carriers & Regional Anchor Share",
             "AMT FY2025 Form 10-K (Item 1, p. 2 & Item 2, p. 24; filed Feb 24, 2026)."),
        ]),
        ("6. Industry Overview", "2.6 Industry Overview & Secular Digital Infrastructure Drivers", []),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Economic Moat Assessment", []),
        ("8. Market Opportunity (TAM)", "2.8 Total Addressable Market (TAM) & Runway", []),
        ("9. Risk Assessment", "2.9 Detailed Risk Assessment", []),
    ]

    for key, heading, charts in section_plan:
        if key not in sections:
            continue
        add_section_h2(doc, heading)
        render_md_lines(doc, sections[key])
        for fname, cap, src in charts:
            add_chart(doc, fname, cap, src, width_in=5.95)


# =============================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
# =============================================================================
def build_section_3_financials(doc: Document) -> None:
    add_section_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenarios", page_break_before=True)

    # 3.1 Historical Performance & Revenue Architecture
    add_section_h2(doc, "3.1 Historical Performance (FY2023A–LTM Q3 2026A) & Revenue Architecture")
    add_body_p(
        doc,
        "Following the September 12, 2024 divestiture of ATC India (reclassified to discontinued operations across FY2023–FY2024), American Tower's "
        "continuing operations demonstrate steady topline compounding alongside exceptional margin resilience. Consolidated revenue expanded from "
        "**$10,012.2M in FY2023A** to **$10,127.2M in FY2024A (+1.1%)**, **$10,644.6M in FY2025A (+5.1%)**, and **$11,009.5M in LTM Q3 2026A (+3.4%)** "
        "(`FY2025 Form 10-K`, p. F-4; `Q3 2026 Form 10-Q`, p. 4). Crucially, FY2026E consolidated growth of **+4.0% ($11,065.9M)** [ASSUMPTION] masks a "
        "sharp divergence beneath the surface: U.S. & Canada Property revenue dips **-3.0% to $5,091.2M** as AMT reflects 100% of DISH Wireless churn "
        "effective January 1, 2026, while **CoreSite Data Centers surges +16.1% to $1,222.7M**, **Africa & APAC grows +16.2% to $1,653.4M**, "
        "**Latin America expands +11.0% to $1,823.3M** (aided by FX stabilization and pass-throughs), and **Europe rises +10.4% to $1,035.2M** "
        "(`Q3 2026 Earnings Release`, p. 3).",
    )

    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 2 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2023A–FY2031E)",
        "AMT FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Income Statement tab) [ASSUMPTION].",
        width_in=5.9,
    )
    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 - Revenue by Reporting Segment / Product (Stacked Area, FY2023A–FY2031E)",
        "AMT FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q (Note 14), internal draft model (Revenue Model tab) [ASSUMPTION].",
        width_in=5.95,
    )

    # Table 3: Revenue & Segment Operating Profit (FY2023A–FY2031E)
    cols_9 = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    # Keep 8 crisp columns so table fits cleanly at 7.14" width: FY23A, FY24A, FY25A, LTM Q3'26A, FY26E, FY27E, FY29E, FY31E
    t_cols = [3, 4, 5, 6, 7, 8, 10, 12]
    t_hdrs = ["Segment Revenue & SOP ($M)"] + [str(v(ws_rev, 5, c)) for c in t_cols]
    seg_rows = [
        ["U.S. & Canada Property"] + [f_num(v(ws_rev, 6, c), 1) for c in t_cols],
        ["Latin America Property"] + [f_num(v(ws_rev, 7, c), 1) for c in t_cols],
        ["Africa & APAC Property"] + [f_num(v(ws_rev, 8, c), 1) for c in t_cols],
        ["Europe Property"] + [f_num(v(ws_rev, 9, c), 1) for c in t_cols],
        ["Data Centers (CoreSite)"] + [f_num(v(ws_rev, 10, c), 1) for c in t_cols],
        ["Total Property Revenue"] + [f_num(v(ws_rev, 11, c), 1) for c in t_cols],
        ["Services Revenue (U.S.)"] + [f_num(v(ws_rev, 12, c), 1) for c in t_cols],
        ["Total Consolidated Revenue"] + [f_num(v(ws_rev, 13, c), 1) for c in t_cols],
        ["Consolidated YoY Growth (%)"] + [f_pct(v(ws_rev, 14, c), 1) for c in t_cols],
        ["North America Revenue (U.S./Can + DC + Svcs)"] + [f_num(v(ws_rev, 25, c), 1) for c in t_cols],
        ["International Revenue (LatAm + Africa + EU)"] + [f_num(v(ws_rev, 26, c), 1) for c in t_cols],
        ["Total Segment Operating Profit (SOP)"] + [f_num(v(ws_rev, 38, c), 1) for c in t_cols],
        ["U.S. & Canada SOP Margin (%)"] + [f_pct(v(ws_rev, 41, c), 1) for c in t_cols],
        ["CoreSite Data Centers SOP Margin (%)"] + [f_pct(v(ws_rev, 45, c), 1) for c in t_cols],
    ]
    add_styled_table(
        doc, t_hdrs, seg_rows,
        title="Table 3 - Revenue & Segment Operating Profit Model (FY2023A–FY2031E, $M)",
        source="AMT FY2025 10-K (Note 19), Q3 2026 10-Q (Note 14), internal draft model (Revenue Model tab) [ASSUMPTION]. Full annual series in Appendix A.",
        col_widths=[2.18] + [0.62] * 8,
        bold_rows={5, 7, 11},
        font_size=7.4,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 - Revenue by Geography: North America vs. International Markets (Stacked Bar, FY2023A–FY2031E)",
        "AMT FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q (Note 14), internal draft model (Revenue Model tab) [ASSUMPTION].",
        width_in=5.95,
    )

    # 3.2 Projection Assumptions (FY2026E–FY2031E)
    add_section_h2(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]")
    add_body_p(
        doc,
        "Our Base Case 5-year projection (FY2026E anchored to Q3 2026 management guidance midpoints, followed by explicit FY2027E–FY2031E forecasts) "
        "projects **Consolidated Revenue compounding at a 5.6% FY2026E–FY2031E CAGR** (from $11,065.9M to $14,500.2M), **Management Adjusted EBITDA "
        "compounding at 6.3% CAGR** (margins expanding +238 bps from 66.0% to 68.4%), and **GAAP EBIT compounding at 7.7% CAGR** ($5,051.9M to $7,304.8M) "
        "[ASSUMPTION]. Key line-item operating assumptions include:",
    )
    assump_bullets = [
        "**U.S. & Canada Property (-3.0% FY26E → +3.0% FY27E → +4.2% FY28E → +3.5% FY31E) [ASSUMPTION]:** FY2026E embeds 100% DISH Wireless churn plus the Q4 2026 Canada divestiture (-$202M sale price). Beginning FY2027E, contractual ~3.0% annual escalators combine with +1.0%–1.5% 5G densification and Upper C-Band amendment activity against normalized ~1.2% churn, lifting U.S. SOP margins from 79.5% (FY26E) back to 81.3% (FY31E).",
        "**CoreSite Data Centers (+16.1% FY26E → +15.0% FY27E → +9.0% FY31E; 12.0% 5Y CAGR) [ASSUMPTION]:** Anchored to $695M of FY2026E and $680M of FY2027E brownfield power-shell development across 11 Tier-1 U.S. metros, strong high-single-digit renewal pricing spreads, and rising liquid-cooled AI inference rack density. CoreSite grows from 9.9% of consolidated revenue in FY2025A to **14.8% ($2,152.8M) by FY2031E**, with SOP margins expanding +300 bps from 53.2% to 56.2%.",
        "**International Tower Segments (LatAm 3.8% CAGR | Africa & APAC 7.5% CAGR | Europe 6.0% CAGR) [ASSUMPTION]:** Latin America moderates from +11.0% in FY26E (pass-through/FX tailwind) to +3.5%–4.0% amid AT&T Mexico/Oi consolidation overhang; Africa & APAC reflects 1,000+ annual greenfield builds and CPI escalators; Europe benefits from Telefónica/1&1/Orange 5G mid-band rollouts across Germany, Spain, and France.",
        "**Operating Leverage & Strict SBC Expensing [ASSUMPTION]:** Property operating expenses improve from 26.1% of property revenue (FY26E) to 24.5% (FY31E) via ground-lease buyouts and post-DISH operating leverage. SG&A ex-SBC leverages -70 bps (7.2% → 6.5% of revenue). **Stock-Based Compensation ($149.4M FY26E → $181.3M FY31E; 1.35% → 1.25% of revenue) is strictly expensed in GAAP EBIT, GAAP EBITDA, and DCF UFCF.**",
        "**2027–2028 Debt Refinancing Interest Step-Up [ASSUMPTION]:** Effective blended interest rate on gross debt rises from **3.87% (FY26E)** to **4.22% (FY27E)**, **4.50% (FY28E)**, and **4.80% (FY31E)** as $4.73B of 2027 maturities (2.52% avg coupon) and $7.51B of 2028 notes roll into ~5.25% blended USD/EUR senior notes. Cash interest expense steps up from $1,389.4M (FY26E) to $1,552.6M (FY27E) and $1,677.0M (FY28E), temporarily compressing FY27E Attributable AFFO/sh growth to +2.7%.",
        "**CapEx Normalization & REIT Cash Tax Rate [ASSUMPTION]:** Total cash CapEx tapers from **16.4% of revenue ($1,814.8M) in FY26E** to **10.2% ($1,479.0M) by FY31E** as CoreSite campus builds harvest cash yields, while non-discretionary maintenance & corporate CapEx stays tightly anchored at ~1.65%–1.72% of revenue ($190M–$239M). Effective GAAP tax rate is modeled at **11.5%** and cash unlevered REIT tax rate at **7.0%** (reflecting federal REIT tax exemption on domestic real estate income).",
    ]
    for b in assump_bullets:
        add_bullet_p(doc, b)

    # Table 4: Consolidated Income Statement
    is_hdrs = ["Income Statement ($M, except per-share)"] + [str(v(ws_is, 5, c)) for c in t_cols]
    is_rows = [
        ["Property Revenue"] + [f_num(v(ws_is, 6, c), 1) for c in t_cols],
        ["Services Revenue"] + [f_num(v(ws_is, 7, c), 1) for c in t_cols],
        ["Total Operating Revenues"] + [f_num(v(ws_is, 8, c), 1) for c in t_cols],
        ["Total Costs of Operations (excl. D&A)"] + [f_num(v(ws_is, 12, c), 1) for c in t_cols],
        ["Gross Profit (excl. D&A)"] + [f_num(v(ws_is, 13, c), 1) for c in t_cols],
        ["Gross Margin % (excl. D&A)"] + [f_pct(v(ws_is, 14, c), 1) for c in t_cols],
        ["SG&A & Development (excl. SBC)"] + [f_num(v(ws_is, 15, c), 1) for c in t_cols],
        ["Stock-Based Compensation (Expensed)"] + [f_num(v(ws_is, 16, c), 1) for c in t_cols],
        ["Depreciation, Amortization & Accretion"] + [f_num(v(ws_is, 18, c), 1) for c in t_cols],
        ["Other Operating Expense / (Income)"] + [f_num(v(ws_is, 19, c), 1) for c in t_cols],
        ["Operating Income (GAAP EBIT)"] + [f_num(v(ws_is, 21, c), 1) for c in t_cols],
        ["GAAP Operating Margin (EBIT %)"] + [f_pct(v(ws_is, 22, c), 1) for c in t_cols],
        ["Net Interest & Other Expense"] + [f_num(v(ws_is, 27, c), 1) for c in t_cols],
        ["Income Tax Provision"] + [f_num(v(ws_is, 29, c), 1) for c in t_cols],
        ["Net Income Attributable to AMT Common"] + [f_num(v(ws_is, 35, c), 1) for c in t_cols],
        ["Weighted Avg Diluted Shares (M)"] + [f_num(v(ws_is, 38, c), 2) for c in t_cols],
        ["GAAP Diluted EPS ($)"] + [f_num(v(ws_is, 40, c), 2, "$") for c in t_cols],
        ["Memo: GAAP EBITDA (Post-SBC)"] + [f_num(v(ws_is, 43, c), 1) for c in t_cols],
        ["Memo: Management Adjusted EBITDA (Non-GAAP)"] + [f_num(v(ws_is, 45, c), 1) for c in t_cols],
        ["Memo: Adjusted EBITDA Margin (%)"] + [f_pct(v(ws_is, 46, c), 1) for c in t_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        title="Table 4 - Consolidated Income Statement (FY2023A–FY2031E, $M except per-share)",
        source="AMT FY2025 10-K, Q3 2026 10-Q, internal draft model (Income Statement tab) [ASSUMPTION].",
        col_widths=[2.18] + [0.62] * 8,
        bold_rows={2, 4, 10, 14, 16, 18},
        font_size=7.3,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_10_gross_and_ebit_margins.png",
        "Figure 9 - GAAP vs. Non-GAAP Profitability Margin Evolution (FY2023A–FY2031E)",
        "AMT FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Income Statement tab) [ASSUMPTION].",
        width_in=5.9,
    )

    # 3.3 REIT AFFO Reconciliation, Cash Flows & Balance Sheet
    add_section_h2(doc, "3.3 REIT AFFO Reconciliation, Free Cash Flow & Balance Sheet Deleveraging")
    add_body_p(
        doc,
        "For communications infrastructure REITs, **Attributable Adjusted Funds From Operations (Attributable AFFO)** is the primary institutional "
        "cash-earnings metric because GAAP Net Income is heavily distorted by $2.0B–$2.4B of non-cash tower depreciation/intangible amortization, "
        "FX remeasurement swings (-$809.4M in FY2025), and straight-line rent accruals. Table 5 provides a transparent line-by-line reconciliation from "
        "**Management Adjusted EBITDA (Non-GAAP)** to **Consolidated AFFO** and **Attributable AFFO** (after deducting minority JV claims from Stonepeak "
        "and ATC Europe partners, which rise from $391.0M in FY2025A to $435.0M in FY2026E and $694.7M by FY2031E [ASSUMPTION]).",
    )

    reit_hdrs = ["REIT AFFO & Dividend Schedule ($M / $/sh)"] + [str(v(ws_reit, 5, c)) for c in t_cols]
    reit_rows = [
        ["Management Adjusted EBITDA (Non-GAAP)"] + [f_num(v(ws_reit, 6, c), 1) for c in t_cols],
        ["Straight-Line Rev & Expense Adj. (Net)"] + [f_num((v(ws_reit, 7, c) or 0) + (v(ws_reit, 8, c) or 0), 1) for c in t_cols],
        ["Cash Interest Expense (Net of Interest Inc.)"] + [f_num((v(ws_reit, 9, c) or 0) + (v(ws_reit, 10, c) or 0), 1) for c in t_cols],
        ["Cash Paid for Income Taxes"] + [f_num(v(ws_reit, 11, c), 1) for c in t_cols],
        ["Maintenance & Corporate CapEx"] + [f_num(v(ws_reit, 12, c), 1) for c in t_cols],
        ["Discontinued Ops AFFO Adj. (ATC India)"] + [f_num(v(ws_reit, 13, c), 1) for c in t_cols],
        ["Consolidated AFFO (100% Basis)"] + [f_num(v(ws_reit, 14, c), 1) for c in t_cols],
        ["Less: NCI Adjustments & Distributions"] + [f_num(v(ws_reit, 15, c), 1) for c in t_cols],
        ["AFFO Attributable to AMT Common"] + [f_num(v(ws_reit, 16, c), 1) for c in t_cols],
        ["Attributable AFFO / Diluted Share ($)"] + [f_num(v(ws_reit, 18, c), 2, "$") for c in t_cols],
        ["Attributable AFFO / Share YoY Growth (%)"] + [f_pct(v(ws_reit, 19, c), 1) for c in t_cols],
        ["Annual Common Dividend / Share ($)"] + [f_num(v(ws_reit, 31, c), 2, "$") for c in t_cols],
        ["Dividend Payout Ratio (% of Att. AFFO)"] + [f_pct(v(ws_reit, 33, c), 1) for c in t_cols],
        ["Annual Common Share Repurchases ($M)"] + [f_num(v(ws_reit, 38, c), 1) for c in t_cols],
    ]
    add_styled_table(
        doc, reit_hdrs, reit_rows,
        title="Table 5 - Management Adjusted EBITDA to Attributable AFFO Reconciliation & Capital Return (FY2023A–FY2031E)",
        source="AMT FY2025 10-K, Q3 2026 Earnings Release, internal draft model (REIT & AFFO Schedule tab) [ASSUMPTION].",
        col_widths=[2.18] + [0.62] * 8,
        bold_rows={0, 6, 8, 9},
        font_size=7.3,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_11_affo_and_dividend_trajectory.png",
        "Figure 10 - Attributable AFFO/Share, Annual Common Dividend/Share & Payout Ratio (FY2023A–FY2031E)",
        "AMT FY2025 10-K, Q3 2026 Earnings Release, internal draft model (REIT & AFFO Schedule tab) [ASSUMPTION].",
        width_in=5.9,
    )

    # Table 6: Cash Flow Statement & Balance Sheet Summary
    cf_hdrs = ["Cash Flow & Balance Sheet Summary ($M)"] + [str(v(ws_cf, 5, c)) for c in t_cols]
    cf_rows = [
        ["Cash Provided by Operating Activities (CFO)"] + [f_num(v(ws_cf, 11, c), 1) for c in t_cols],
        ["Capital Expenditures (Maint. + Growth)"] + [f_num(v(ws_cf, 12, c), 1) for c in t_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [f_num(v(ws_cf, 15, c), 1) for c in t_cols],
        ["Levered FCF Margin (% of Revenue)"] + [f_pct(v(ws_cf, 16, c), 1) for c in t_cols],
        ["Common Stock Dividends Paid"] + [f_num(v(ws_cf, 18, c), 1) for c in t_cols],
        ["Common Stock Repurchases"] + [f_num(v(ws_cf, 19, c), 1) for c in t_cols],
        ["Ending Unrestricted Cash & Equivalents"] + [f_num(v(ws_bs, 6, c), 1) for c in t_cols],
        ["Total Assets"] + [f_num(v(ws_bs, 18, c), 1) for c in t_cols],
        ["Total Gross Debt (Current + Long-Term)"] + [f_num(v(ws_bs, 45, c), 1) for c in t_cols],
        ["Net Debt (Gross Debt - Unrest. Cash)"] + [f_num(v(ws_bs, 46, c), 1) for c in t_cols],
        ["Book Value Noncontrolling Interests"] + [f_num(v(ws_bs, 39, c), 1) for c in t_cols],
        ["Total Stockholders' Equity (incl. Book NCI)"] + [f_num(v(ws_bs, 40, c), 1) for c in t_cols],
        ["Net Debt / Adjusted EBITDA (x)"] + [f_mult(v(ws_bs, 47, c), 2) for c in t_cols],
        ["Adjusted EBITDA / GAAP Interest Expense (x)"] + [f_mult(v(ws_bs, 49, c), 2) for c in t_cols],
        ["Balance Sheet Check (Assets - L&E)"] + [f_num(v(ws_bs, 42, c), 2) for c in t_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        title="Table 6 - Consolidated Cash Flow, Capital Structure & Credit Ratios (FY2023A–FY2031E, $M)",
        source="AMT FY2025 10-K, Q3 2026 10-Q, internal draft model (Cash Flow & Balance Sheet tabs; BS Check = 0.00 across Bear/Base/Bull) [ASSUMPTION].",
        col_widths=[2.18] + [0.62] * 8,
        bold_rows={0, 2, 7, 8, 9, 12, 14},
        font_size=7.3,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_12_free_cash_flow_and_capex.png",
        "Figure 11 - Levered Free Cash Flow Expansion & CapEx Disaggregation (FY2023A–FY2031E)",
        "AMT FY2025 10-K, Q3 2026 Earnings Release, internal draft model (Cash Flow & REIT/AFFO tabs) [ASSUMPTION].",
        width_in=5.95,
    )
    add_chart(
        doc, "chart_16_leverage_and_coverage.png",
        "Figure 15 - Balance Sheet Deleveraging & Interest Coverage Trajectory (FY2023A–FY2031E)",
        "AMT FY2025 10-K, Q3 2026 10-Q, internal draft model (Balance Sheet tab) [ASSUMPTION].",
        width_in=5.9,
    )
    add_chart(
        doc, "chart_26_debt_maturity_wall.png",
        "Figure 16 - Long-Term Debt Maturity Schedule ($37.43B Principal) & 2027–2028 Refinancing Wall",
        "AMT FY2025 Form 10-K (Item 7, Material Cash Requirements & Item 7A); Nov 13 & Nov 25, 2026 Form 8-Ks.",
        width_in=5.9,
    )

    # 3.4 Bear / Base / Bull Scenario Analysis
    add_section_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (Live CHOOSE Model Cases)")
    add_body_p(
        doc,
        "Our financial model incorporates a single workbook-wide `Case` toggle (`Scenarios!C4`: `1 = Bear`, `2 = Base`, `3 = Bull`) that propagates "
        "dynamically across all operating statements, AFFO schedules, and DCF valuation outputs (with Balance Sheet Check verified equal to `0.00` "
        "in every period across all three scenarios). Weighting **25% Bear / 50% Base / 25% Bull** yields a probability-weighted expected value of "
        "**$197.69 (+6.9%)**, reinforcing our **$200.00 Base Case Target Price** and **Hold** rating.",
    )
    scen_rows = [
        ["Bear Case (Case 1)", "25%", "3.4%", "64.4%", "$11,301.8", "$12,944.8", "$10.28", "$11.16", "$112.67", "$153.00 (-17.3%)"],
        ["Base Case (Case 2 — Active)", "50%", "5.6%", "68.4%", "$11,691.2", "$14,500.2", "$11.47", "$15.14", "$188.46", "$200.00 (+8.1%)"],
        ["Bull Case (Case 3)", "25%", "7.5%", "70.4%", "$12,053.0", "$16,009.5", "$12.41", "$18.62", "$247.04", "$238.00 (+28.7%)"],
        ["Probability-Weighted EV", "100%", "5.5%", "67.9%", "—", "—", "—", "—", "$184.16", "$197.69 (+6.9%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E Adj. EBITDA %", "FY27E Rev ($M)", "FY31E Rev ($M)", "FY27E AFFO/sh", "FY31E AFFO/sh", "DCF Perp ($/sh)", "Blended PT (vs. $184.93)"],
        scen_rows,
        title="Table 7 - Bear / Base / Bull Financial & Valuation Scenario Matrix (Live LibreOffice-Verified)",
        source="Internal draft model (Scenarios & Valuation Summary tabs; BS Check = 0.00 in all 3 cases) [ASSUMPTION].",
        col_widths=[1.25, 0.42, 0.56, 0.64, 0.65, 0.65, 0.60, 0.60, 0.67, 1.10],
        bold_rows={1, 3},
        highlight_rows={1},
        font_size=7.1,
        left_align_cols={0},
    )
    add_chart(
        doc, "chart_14_scenario_comparison.png",
        "Figure 13 - Bear / Base / Bull Revenue ($M) & Attributable AFFO/Share ($/sh) Trajectories (FY2025A–FY2031E)",
        "Internal draft model (Scenarios & Valuation Summary tabs; live LibreOffice-verified across Case 1/2/3) [ASSUMPTION].",
        width_in=5.95,
    )


# =============================================================================
# SECTION 4: VALUATION ANALYSIS
# =============================================================================
def build_section_4_valuation(doc: Document) -> None:
    add_section_h1(doc, "4. Valuation Analysis & Rating Decision", page_break_before=True)

    add_section_h2(doc, "4.1 Gross-Capitalization WACC Build (8.01%)")
    add_body_p(
        doc,
        "We calculate American Tower's Weighted Average Cost of Capital strictly on **Gross Capitalization (`E + D + P = $123.65B`)**, excluding "
        "noncontrolling interests from parent WACC and deducting Fair-Value MV NCI (**$11,308.7M**) directly in the Enterprise-to-Equity bridge. "
        "Anchored to the November 27, 2026 10-Year U.S. Treasury close (**4.936%**), a 60-month OLS equity beta of **0.832** (Blume-adjusted **0.888**), "
        "and a 5.00% U.S. Equity Risk Premium [ASSUMPTION], Cost of Equity reaches **9.38%**. Blended marginal debt cost is **5.25%** (75% USD at 5.55% "
        "per Nov 13, 2026 $1.5B notes; 25% EUR at 4.35% per Nov 25, 2026 €1.2B notes), yielding **4.88% after-tax Kd** at a 7.0% effective REIT cash "
        "tax rate and an overall **WACC of 8.01%**.",
    )
    wacc_rows = [
        ["Risk-Free Rate (10-Year U.S. Treasury, ^TNX)", f_pct(v(ws_wacc, 6, 3), 2), "U.S. 10Y Treasury close on Nov 27, 2026 (4.936%)"],
        ["5-Year Monthly Raw Equity Beta (vs. S&P 500)", f_num(v(ws_wacc, 7, 3), 3), "60-month OLS regression AMT vs. ^GSPC (matches Yahoo 0.842)"],
        ["Blume Adjusted Equity Beta (2/3 Raw + 1/3 × 1.0)", f_num(v(ws_wacc, 8, 3), 3), "Standard institutional mean-reversion adjustment"],
        ["Equity Risk Premium (ERP)", f_pct(v(ws_wacc, 9, 3), 2), "Institutional U.S. ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Blume Beta × ERP)", f_pct(v(ws_wacc, 10, 3), 2), "CAPM Cost of Equity"],
        ["Blended Pre-Tax Marginal Cost of Debt (Kd)", f_pct(v(ws_wacc, 17, 3), 2), "75% USD (5.55%, Nov 13 8-K) + 25% EUR (4.35%, Nov 25 8-K) [ASSUMPTION]"],
        ["Effective REIT Cash Tax Rate", f_pct(v(ws_wacc, 13, 3), 2), "Federal REIT exemption; cash taxes on TRSs & foreign subs ($341M FY26E)"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", f_pct(v(ws_wacc, 18, 3), 2), "Minimal REIT debt tax shield"],
        ["Equity Market Cap (E) / Weight", f"$86,075.0M ({f_pct(v(ws_wacc, 23, 3), 2)})", "$184.93 × 465.446M TSM fully diluted shares"],
        ["Total Gross Debt (D) / Weight", f"$37,578.7M ({f_pct(v(ws_wacc, 24, 3), 2)})", "Q3 2026A BS ($5,363.5M curr + $32,215.2M LT; excl. ASC 842 leases)"],
        ["Preferred Stock (P) / Weight", "$0.0M (0.00%)", "Stonepeak preferred converted to common Aug 8, 2026"],
        ["Weighted Average Cost of Capital (WACC)", f_pct(v(ws_wacc, 28, 3), 2), "69.61% × 9.38% + 30.39% × 4.88% (Single Source Named Range: DCF_WACC)"],
    ]
    add_styled_table(
        doc,
        ["WACC Component", "Value", "Source / Methodology"],
        wacc_rows,
        title="Table 8 - Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="AMT Q3 2026 10-Q, Nov 13 & Nov 25, 2026 Form 8-Ks, Yahoo Finance (^TNX, AMT, ^GSPC), internal draft model (WACC tab).",
        col_widths=[2.50, 1.35, 3.29],
        bold_rows={4, 7, 11},
        highlight_rows={11},
        font_size=7.8,
        left_align_cols={0, 2},
    )

    # 4.2 5-Year Explicit DCF & Enterprise-to-Equity Bridge
    add_section_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Terminal Value Diagnostic")
    add_body_p(
        doc,
        "Explicit Unlevered Free Cash Flows run across five forward fiscal years (**FY2027E–FY2031E**) discounted on an **End-of-Year (EOY) convention "
        "(`t = 1, 2, 3, 4, 5`)** at **8.01% WACC**, with **Stock-Based Compensation strictly expensed** inside GAAP EBIT (`DCF` tab). Explicit 5-year UFCF "
        "compounds from **$5,593.4M (FY27E)** to **$7,746.6M (FY31E)**, generating **$26,417.3M in present value**. Terminal Value is evaluated under two "
        "distinct lenses: **(1) Perpetuity Growth (`g = 3.00%`, anchored to contractual U.S. tower escalators)** yielding **$188.46/sh (+1.9%)**, and "
        "**(2) Exit Multiple (`18.5x` FY31E GAAP EBITDA of $9,697.4M, strictly discounted EOY `t = 5.0`)** yielding **$217.94/sh (+17.8%)**.",
    )
    add_body_p(
        doc,
        "**Terminal Value Concentration Disclosure:** Under our Perpetuity DCF, Terminal Value represents **80.4% of Enterprise Value** (82.2% under Exit "
        "Multiple), exceeding the 50%–70% mature-industrial benchmark (`validate_dcf.py` informational diagnostic). We explicitly retain fundamental inputs "
        "(8.01% WACC, 3.00% `g`) rather than artificially tuning assumptions: communications infrastructure REITs own 30–50+ year vertical real estate assets "
        "requiring heavy near-term growth CapEx ($695M CoreSite dev in FY26E) and minimal maintenance CapEx (~1.7% of revenue), naturally concentrating "
        "75%–82% of value in terminal perpetuity. Cross-checking against Exit Multiple ($217.94), REIT Comps ($211.74), and SOTP NAV ($192.36) confirms "
        "valuation discipline.",
    )

    dcf_cols = [3, 4, 5, 6, 7]
    dcf_hdrs = ["DCF Explicit UFCF Build ($M)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5Y Total"]
    dcf_rows = [
        ["Total Consolidated Revenue"] + [f_num(v(ws_dcf, 22, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 22, c) for c in dcf_cols), 1)],
        ["GAAP Operating Income (EBIT — Post-SBC)"] + [f_num(v(ws_dcf, 23, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 23, c) for c in dcf_cols), 1)],
        ["Less: Unlevered Cash Taxes (7.0% REIT Rate)"] + [f_num(v(ws_dcf, 24, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 24, c) for c in dcf_cols), 1)],
        ["Net Operating Profit After Tax (NOPAT)"] + [f_num(v(ws_dcf, 25, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 25, c) for c in dcf_cols), 1)],
        ["Plus: Depreciation, Amortization & Accretion"] + [f_num(v(ws_dcf, 26, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 26, c) for c in dcf_cols), 1)],
        ["Less: Total Cash CapEx (Maint. + Growth)"] + [f_num(v(ws_dcf, 27, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 27, c) for c in dcf_cols), 1)],
        ["Plus / (Less): ΔNWC & Deferred Rent"] + [f_num(v(ws_dcf, 28, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 28, c) for c in dcf_cols), 1)],
        ["Unlevered Free Cash Flow (UFCF)"] + [f_num(v(ws_dcf, 29, c), 1) for c in dcf_cols] + [f_num(v(ws_dcf, 29, 8), 1)],
        ["Memo: GAAP EBITDA (Post-SBC)"] + [f_num(v(ws_dcf, 30, c), 1) for c in dcf_cols] + [f_num(sum(v(ws_dcf, 30, c) for c in dcf_cols), 1)],
        ["EOY Discount Factor (1 / (1 + 8.01%)^t)"] + [f_num(v(ws_dcf, 32, c), 4) for c in dcf_cols] + ["—"],
        ["Present Value of Explicit UFCF ($M)"] + [f_num(v(ws_dcf, 33, c), 1) for c in dcf_cols] + [f_num(v(ws_dcf, 33, 8), 1)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        title="Table 9 - Five-Year Explicit Unlevered Free Cash Flow Build (FY2027E–FY2031E, $M)",
        source="Internal draft model (DCF tab; SBC strictly expensed; EOY discounting at 8.01% WACC) [ASSUMPTION].",
        col_widths=[2.34, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        bold_rows={3, 7, 10},
        highlight_rows={10},
        font_size=7.4,
        left_align_cols={0},
    )

    bridge_rows = [
        ["PV of 5-Year Explicit UFCF (FY2027E–FY2031E)", f_num(v(ws_dcf, 37, 3), 1, "$"), f_num(v(ws_dcf, 37, 4), 1, "$")],
        ["Undiscounted Terminal Value (EOY Year 5)", f_num(v(ws_dcf, 38, 3), 1, "$"), f_num(v(ws_dcf, 38, 4), 1, "$")],
        ["Present Value of Terminal Value (EOY t = 5.0)", f_num(v(ws_dcf, 40, 3), 1, "$"), f_num(v(ws_dcf, 40, 4), 1, "$")],
        ["Implied Enterprise Value (EV)", f_num(v(ws_dcf, 41, 3), 1, "$"), f_num(v(ws_dcf, 41, 4), 1, "$")],
        ["Diagnostic: Terminal Value % of Enterprise Value", f_pct(v(ws_dcf, 42, 3), 1), f_pct(v(ws_dcf, 42, 4), 1)],
        ["Less: Total Gross Debt (Q3 2026A; excl. ASC 842 Leases)", f_num(v(ws_dcf, 43, 3), 1, "$"), f_num(v(ws_dcf, 43, 4), 1, "$")],
        ["Less: Preferred Stock (Converted Aug 8, 2026)", "$0.0", "$0.0"],
        ["Less: Fair-Value Noncontrolling Interest (MV NCI)", f_num(v(ws_dcf, 45, 3), 1, "$"), f_num(v(ws_dcf, 45, 4), 1, "$")],
        ["Plus: Unrestricted Cash & Equivalents (Q3 2026A)", f_num(v(ws_dcf, 46, 3), 1, "$"), f_num(v(ws_dcf, 46, 4), 1, "$")],
        ["Implied Parent Equity Value ($M)", f_num(v(ws_dcf, 47, 3), 1, "$"), f_num(v(ws_dcf, 47, 4), 1, "$")],
        ["Fully Diluted Shares Outstanding (TSM, M)", f_num(v(ws_dcf, 48, 3), 3), f_num(v(ws_dcf, 48, 4), 3)],
        ["Implied Share Price ($/sh)", f_num(v(ws_dcf, 49, 3), 2, "$"), f_num(v(ws_dcf, 49, 4), 2, "$")],
        ["Implied Upside vs. $184.93 Current Price", f_pct(v(ws_dcf, 50, 3), 1), f_pct(v(ws_dcf, 50, 4), 1)],
        ["Memo: Implied Share Price Using Book NCI ($6,249.0M)", f_num(v(ws_dcf, 51, 3), 2, "$"), f_num(v(ws_dcf, 51, 4), 2, "$")],
    ]
    add_styled_table(
        doc,
        ["Enterprise-to-Equity Valuation Bridge ($M, except per-share)", "Perpetuity Growth (g = 3.00%)", "Exit Multiple (18.5x FY31E EBITDA)"],
        bridge_rows,
        title="Table 10 - DCF Terminal Value & Enterprise-to-Equity Bridge (Fair-Value MV NCI Basis)",
        source="Internal draft model (DCF tab, Rows 37–51; Q3 2026A BS debt/cash; 465.446M TSM diluted shares) [ASSUMPTION].",
        col_widths=[3.74, 1.70, 1.70],
        bold_rows={3, 9, 11},
        highlight_rows={11},
        font_size=7.8,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 19 - DCF Perpetuity Enterprise-to-Equity Value Bridge Waterfall ($B & $/Share)",
        "Internal draft model (DCF tab; highlights $11.31B Fair-Value MV NCI vs. $6.25B Book NCI) [ASSUMPTION].",
        width_in=5.95,
    )

    # 4.3 Live 5x5 DCF Sensitivity Analysis
    add_section_h2(doc, "4.3 Live 5×5 DCF Sensitivity Matrices (Rate Duration & Terminal Assumptions)")
    add_body_p(
        doc,
        "Because long-duration communications REIT cash flows exhibit pronounced rate sensitivity, we present two live 5×5 sensitivity matrices centered "
        "on our **8.01% Base WACC**. A **50 bps reduction in 10-Year Treasury yields** (WACC 8.01% → 7.51%) raises Perpetuity DCF value by **+$32.66/sh "
        "(+17.3%) to $221.12**, whereas a +50 bps rate shock (WACC → 8.51%) compresses Perpetuity fair value to **$161.73 (-12.5% vs. current price)**.",
    )

    # Table 11A: Perpetuity Sensitivity Matrix
    s1_hdrs = ["WACC \\ Terminal g"] + [f_pct(v(ws_dcf, 54, c), 2) for c in range(3, 8)]
    s1_rows = []
    for r in range(55, 60):
        row_lbl = f_pct(v(ws_dcf, r, 2), 2) + (" (Base)" if r == 57 else "")
        s1_rows.append([row_lbl] + [f_num(v(ws_dcf, r, c), 2, "$") for c in range(3, 8)])
    add_styled_table(
        doc, s1_hdrs, s1_rows,
        title="Table 11A - DCF Perpetuity Implied Share Price ($) — WACC vs. Terminal Growth Rate (g)",
        source="Internal draft model (DCF tab, Rows 54–59; centered on 8.01% WACC & 3.00% g → $188.46) [ASSUMPTION].",
        col_widths=[1.64] + [1.10] * 5,
        bold_rows={2},
        highlight_rows={2},
        font_size=7.9,
        left_align_cols={0},
    )

    # Table 11B: Exit Multiple Sensitivity Matrix
    s2_hdrs = ["WACC \\ FY31E Exit Mult."] + [f_mult(v(ws_dcf, 62, c), 1) for c in range(3, 8)]
    s2_rows = []
    for r in range(63, 68):
        row_lbl = f_pct(v(ws_dcf, r, 2), 2) + (" (Base)" if r == 65 else "")
        s2_rows.append([row_lbl] + [f_num(v(ws_dcf, r, c), 2, "$") for c in range(3, 8)])
    add_styled_table(
        doc, s2_hdrs, s2_rows,
        title="Table 11B - DCF Exit Multiple Implied Share Price ($) — WACC vs. FY2031E GAAP EBITDA Multiple",
        source="Internal draft model (DCF tab, Rows 62–67; centered on 8.01% WACC & 18.5x Exit → $217.94) [ASSUMPTION].",
        col_widths=[1.64] + [1.10] * 5,
        bold_rows={2},
        highlight_rows={2},
        font_size=7.9,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 18 - DCF Perpetuity Sensitivity 5×5 Heatmap ($/share; Base = $188.46 vs. Current $184.93)",
        "Internal draft model (DCF tab, Rows 54–59; WACC 8.01%, g 3.00%, SBC expensed, MV NCI $11.31B) [ASSUMPTION].",
        width_in=5.75,
    )

    # 4.4 REIT Trading Comparables
    add_section_h2(doc, "4.4 REIT Trading Comparables Analysis (25% Weight → $211.74)")
    add_body_p(
        doc,
        "We benchmark American Tower against **seven public global tower and digital infrastructure peers** (`CCI`, `SBAC`, `EQIX`, `DLR`, `CLNX.MC`, "
        "`INW.MI`, `UNIT`) as of November 27, 2026 (`Comparable Companies` tab). On an MV-NCI Enterprise Value of **$133.1B**, AMT trades at **18.2x LTM "
        "EV/Adjusted EBITDA** and **16.6x FY26E P/Attributable AFFO** ($11.17/sh model; 16.7x on $11.10 guidance midpoint) — a **~2.0x EV/EBITDA discount** "
        "to the **20.3x Core Investment-Grade Tower & Data Center REIT Median** (and a 5.6x discount to the 23.9x U.S. Tower & DC REIT median). "
        "Applying a conservative **18.0x P/FY27E Attributable AFFO ($11.47/sh → $206.45)** and **19.0x EV/FY27E Adjusted EBITDA ($7,791.1M → $217.03)** "
        "on a 50/50 blend produces a **Comps Base Value of $211.74/sh** (Range: **$187.72–$235.76**).",
    )

    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        comp_rows.append([
            str(v(ws_comps, r, 1)),
            str(v(ws_comps, r, 2)),
            f_num(v(ws_comps, r, 4) / 1000.0, 1, "$", "B"),
            f_num(v(ws_comps, r, 5) / 1000.0, 1, "$", "B"),
            f_pct(v(ws_comps, r, 8), 1),
            f_mult(v(ws_comps, r, 9), 1),
            f_mult(v(ws_comps, r, 10), 1),
            f_mult(v(ws_comps, r, 12), 1),
            f_pct(v(ws_comps, r, 13), 2),
        ])
    # Mandatory Statistical Summary (Max / 75th / Median / 25th / Min + Core IG Median + AMT)
    for r in [14, 15, 16, 17, 18, 20, 23]:
        is_amt = (r == 23)
        comp_rows.append([
            str(v(ws_comps, r, 1)) if not is_amt else "American Tower (AMT — MV-NCI)",
            str(v(ws_comps, r, 2)) if is_amt else "—",
            f_num(v(ws_comps, r, 4) / 1000.0, 1, "$", "B") if is_amt else "—",
            f_num(v(ws_comps, r, 5) / 1000.0, 1, "$", "B") if is_amt else "—",
            f_pct(v(ws_comps, r, 8), 1),
            f_mult(v(ws_comps, r, 9), 1),
            f_mult(v(ws_comps, r, 10), 1),
            f_mult(v(ws_comps, r, 12), 1),
            f_pct(v(ws_comps, r, 13), 2),
        ])
    add_styled_table(
        doc,
        ["Company / Statistic", "Sub-Sector", "Mkt Cap", "EV", "EBITDA %", "EV/Rev", "EV/EBITDA", "P/FY26E AFFO", "Div Yield"],
        comp_rows,
        title="Table 12 - Global Tower & Data Center REIT Trading Comparables & Quartile Statistics (Nov 27, 2026)",
        source="Yahoo Finance (Nov 27, 2026; EURUSD=1.0972), peer Q3 2026 earnings releases, internal draft model (Comparable Companies tab).",
        col_widths=[1.88, 0.88, 0.62, 0.62, 0.60, 0.58, 0.66, 0.72, 0.58],
        bold_rows={9, 12, 13},
        highlight_rows={13},
        font_size=7.2,
        left_align_cols={0, 1},
    )

    add_chart(
        doc, "chart_30_comps_margin_vs_multiple_scatter.png",
        "Figure 20 - Comparable Companies Positioning: LTM EBITDA Margin vs. EV/EBITDA (Bubble = Market Cap)",
        "Yahoo Finance (Nov 27, 2026), peer Q3 2026 releases, internal draft model (Comparable Companies tab).",
        width_in=5.85,
    )
    add_chart(
        doc, "chart_31_peer_multiples_comparison.png",
        "Figure 21 - Peer Trading Multiples Benchmarking: LTM EV/EBITDA & P/FY2026E AFFO",
        "Yahoo Finance (Nov 27, 2026), peer Q3 2026 earnings releases, internal draft model (Comparable Companies tab).",
        width_in=5.95,
    )

    # 4.5 Sum-of-the-Parts (SOTP) NAV & Fair-Value NCI Bridge
    add_section_h2(doc, "4.5 Sum-of-the-Parts (SOTP) NAV & Fair-Value NCI Bridge (25% Weight → $192.36)")
    add_body_p(
        doc,
        "Because American Tower combines mature U.S. macro towers (4.88% implied cap rate / 20.5x SOP), high-growth CoreSite interconnection data centers "
        "(4.55% cap rate / 22.0x SOP), and emerging-market towers in Latin America (12.5x) and Africa (10.5x) alongside substantial minority equity stakes, "
        "SOTP NAV provides an essential fundamental cross-check. Crucially, valuing Stonepeak's **36.0% CoreSite stake ($5,991.1M)** and CDPQ/Allianz/PGGM's "
        "**53.5% ATC Europe stake ($5,317.6M)** at Fair Value produces **$11,308.7M of MV NCI** — **$5,059.7M ($10.87/sh)** above Balance Sheet Book NCI "
        "($6,249.0M) — yielding a **Base SOTP NAV of $192.36/sh** (Range: **$168.06–$216.65**). Precedent M&A transactions are assigned **0% target weight** "
        "(cross-check only) because a takeover of an $86B global tower REIT is remote and 2021-era sector multiples (Telxius ~30x, CoreSite ~26x) reflected "
        "a 1.5% Treasury regime rather than today's 4.94% yield environment.",
    )

    sotp_rows = []
    for r in range(6, 13):
        cap_rate = v(ws_val, r, 6)
        cr_str = f_pct(cap_rate, 2) if isinstance(cap_rate, (int, float)) else "N/A"
        sotp_rows.append([
            str(v(ws_val, r, 1)),
            f_num(v(ws_val, r, 2), 1, "$"),
            f"{v(ws_val, r, 3):.1f}x / {v(ws_val, r, 4):.1f}x / {v(ws_val, r, 5):.1f}x",
            cr_str,
            f_num(v(ws_val, r, 7), 1, "$"),
            f_pct(v(ws_val, r, 8), 1),
            f_num(v(ws_val, r, 9), 1, "$"),
        ])
    sotp_rows.extend([
        ["Gross Consolidated SOTP Enterprise Value", f_num(v(ws_val, 13, 2), 1, "$"), "Blended: 17.5x", "—", f_num(v(ws_val, 13, 7), 1, "$"), "8.3%", f_num(v(ws_val, 13, 9), 1, "$")],
        ["Less: Total Gross Debt (Q3 2026A)", "—", "—", "—", "($37,578.7)", "—", "—"],
        ["Less: Fair-Value Noncontrolling Interest (MV NCI)", "—", "—", "—", "($11,308.7)", "—", "(+$5,059.7 vs Book)"],
        ["Plus: Unrestricted Cash & Equivalents (Q3 2026A)", "—", "—", "—", "$1,871.9", "—", "—"],
        ["Implied Parent SOTP NAV ($M / $/Diluted Share)", "Low: $168.06", "Base: $192.36", "High: $216.65", "$89,533.0", "465.45M sh", "$192.36 (+4.0%)"],
    ])
    add_styled_table(
        doc,
        ["Operating Segment", "FY27E SOP ($M)", "Mult. (L/B/H)", "Implied Cap Rate", "Base EV ($M)", "NCI %", "Fair-Value NCI ($M)"],
        sotp_rows,
        title="Table 13 - Sum-of-the-Parts (SOTP) NAV & Fair-Value NCI Bridge ($M, except per-share)",
        source="Internal draft model (Valuation Summary tab, Rows 6–18; Q3 2026 10-Q Note 10 & FY2025 10-K Note 14) [ASSUMPTION].",
        col_widths=[1.88, 0.85, 1.05, 0.78, 0.90, 0.62, 1.06],
        bold_rows={7, 11},
        highlight_rows={11},
        font_size=7.3,
        left_align_cols={0},
    )

    # 4.6 Blended Valuation Reconciliation, Football Field & Catalysts
    add_section_h2(doc, "4.6 Four-Method Blended Valuation Reconciliation & Football Field ($200.00 PT)")
    val_rows = []
    for r in range(23, 27):
        val_rows.append([
            str(v(ws_val, r, 1)),
            f_num(v(ws_val, r, 2), 2, "$"),
            f_num(v(ws_val, r, 3), 2, "$"),
            f_num(v(ws_val, r, 4), 2, "$"),
            f_pct(v(ws_val, r, 5), 0),
            f_num(v(ws_val, r, 6), 2, "$"),
            f"{float(v(ws_val, r, 7))*100:+.1f}%",
        ])
    val_rows.append([
        "Blended 12M Target Price (Raw → Rounded $200.00)",
        f_num(v(ws_val, 27, 2), 2, "$"),
        f_num(v(ws_val, 27, 3), 2, "$"),
        f_num(v(ws_val, 27, 4), 2, "$"),
        "100%",
        "$200.00",
        "+8.1% (+12.0% TR)",
    ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted ($/sh)", "vs. $184.93"],
        val_rows,
        title="Table 14 - Four-Method Blended Valuation Summary & 12-Month Target Price Derivation",
        source="Internal draft model (Valuation Summary tab, Rows 23–29; Standardized Rating: Hold) [ASSUMPTION].",
        col_widths=[2.40, 0.72, 0.72, 0.72, 0.56, 0.90, 1.12],
        bold_rows={4},
        highlight_rows={4},
        font_size=7.8,
        left_align_cols={0},
    )

    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 22 - American Tower (AMT) Valuation Football Field & 12-Month Target Price ($200.00)",
        "Internal draft model (Valuation Summary tab; 4-method blend, 465.45M diluted shares) [ASSUMPTION]; Yahoo Finance 52W range.",
        width_in=5.95,
    )
    add_chart(
        doc, "chart_33_sotp_nav_and_scenarios.png",
        "Figure 23 - SOTP NAV Segment Breakdown (Less $11.3B MV NCI) & Bear/Base/Bull Target Price Distribution",
        "Internal draft model (Valuation Summary tab; FY27E Segment Operating Profit & Scenario Matrix) [ASSUMPTION].",
        width_in=5.95,
    )

    add_section_h2(doc, "4.7 Upcoming Catalysts & Rating Revision Triggers")
    cat_rows = [
        ["Dec 2026 – Q1 2027", "Closing of $525M DISH/EchoStar FCC Trust Settlement & $202M ATC Canada Sale", "Positive (+$727M / ~$1.56/sh liquidity for debt reduction or buybacks; not yet credited in Q3 BS bridge)."],
        ["Late Feb 2027", "Q4 2026 Earnings Release & Initial FY2027 Guidance", "High — Validates post-DISH U.S. organic rebound (>4%?) vs. 2027 refinancing interest expense drag."],
        ["April 2027", "FCC Upper C-Band (160 MHz) Spectrum Auction", "Positive — Strict 80% 6-year build-out mandates catalyze H2 2027–2029 U.S. macro amendment cycle."],
        ["H1 2027", "AT&T Mexico MLA Arbitration Ruling / Settlement", "Binary LatAm catalyst ($300M/yr tenant revenue; $60M reserves); clarity removes LatAm discount."],
        ["FY2027E", "Execution of $3.1B Share Buyback Auth. & $4.73B Refinancing", "Mixed — Accretive share retirement ($1.0B modeled) offset by ~250–300 bps coupon step-up on 2027 notes."],
    ]
    add_styled_table(
        doc,
        ["Target Timing", "Catalyst Event", "Expected Valuation & Thesis Impact"],
        cat_rows,
        title="Table 15 - 12-Month Catalyst Calendar & Monitoring Priorities",
        source="AMT Q3 2026 Form 10-Q/PR, Nov 23, 2026 Form 8-K, FCC public auction schedule, internal draft thesis.",
        col_widths=[1.15, 2.35, 3.64],
        font_size=7.9,
        left_align_cols={0, 1, 2},
    )
    add_bullet_p(doc, "**Upgrade to Buy Trigger:** Share price pullback below **<$174.00** (≥15% price upside to $200 target), OR 10-Year U.S. Treasury yields declining **≥50 bps toward ≤4.40%** (lifting blended target >$214/sh), OR CoreSite sustaining ≥15% organic growth through FY2028E paired with a favorable AT&T Mexico resolution.")
    add_bullet_p(doc, "**Downgrade to Sell Trigger:** Share price rallying above **>$222.00** without rate/fundamental improvement, OR 10-Year Treasury yields breaking sustainably above **5.50%**, OR failure of the DISH FCC Trust settlement combined with a >25% permanent rent reduction in AT&T Mexico arbitration.")


# =============================================================================
# APPENDICES: A (MODEL DRIVERS), B (CLICKABLE SOURCES), C (DISCLOSURES)
# =============================================================================
def build_appendices(doc: Document) -> None:
    add_section_h1(doc, "Appendix A: Extended Scenario Drivers & Debt Maturity Schedule", page_break_before=True)

    add_section_h2(doc, "A.1 Bear / Base / Bull Key Model Drivers (FY2027E & FY2031E) [ASSUMPTION]")
    drv_specs = [
        ("U.S. & Canada Property Rev Growth", 8, 26, 44, "pct"),
        ("Latin America Property Rev Growth", 9, 27, 45, "pct"),
        ("Africa & APAC Property Rev Growth", 10, 28, 46, "pct"),
        ("Europe Property Rev Growth", 11, 29, 47, "pct"),
        ("Data Centers (CoreSite) Rev Growth", 12, 30, 48, "pct"),
        ("Property Operating Expense (% Prop Rev)", 14, 32, 50, "pct"),
        ("SG&A ex-SBC (% Total Rev)", 16, 34, 52, "pct"),
        ("Total Cash CapEx (% Total Rev)", 19, 37, 55, "pct"),
        ("Effective Interest Rate on Gross Debt", 21, 39, 57, "pct"),
        ("Annual Share Repurchases ($M)", 22, 40, 58, "num"),
        ("Annual Dividend Growth Rate", 23, 41, 59, "pct"),
    ]
    drv_rows = []
    for lbl, r_b, r_base, r_u, kind in drv_specs:
        fmt = (lambda x: f_pct(x, 1)) if kind == "pct" else (lambda x: f_num(x, 0, "$"))
        drv_rows.append([
            lbl,
            fmt(v(ws_scen, r_b, 4)), fmt(v(ws_scen, r_b, 8)),
            fmt(v(ws_scen, r_base, 4)), fmt(v(ws_scen, r_base, 8)),
            fmt(v(ws_scen, r_u, 4)), fmt(v(ws_scen, r_u, 8)),
        ])
    drv_rows.append(["Perpetuity Terminal Growth Rate (g)", "2.50%", "2.50%", "3.00%", "3.00%", "3.25%", "3.25%"])
    drv_rows.append(["Terminal Exit EV / FY31E GAAP EBITDA", "16.5x", "16.5x", "18.5x", "18.5x", "20.5x", "20.5x"])

    add_styled_table(
        doc,
        ["Model Driver [ASSUMPTION]", "Bear FY27E", "Bear FY31E", "Base FY27E", "Base FY31E", "Bull FY27E", "Bull FY31E"],
        drv_rows,
        title="Table A1 - Scenario Operating & Valuation Driver Matrix (Scenarios Tab)",
        source="Internal draft model (AMT_Financial_Model_2026-11-30.xlsx, Scenarios tab) [ASSUMPTION].",
        col_widths=[2.64] + [0.75] * 6,
        bold_rows={11, 12},
        font_size=7.6,
        left_align_cols={0},
    )

    add_section_h2(doc, "A.2 Contractual Debt & Operating Lease Obligations (FY2025 Form 10-K)")
    mat_rows = [
        ["Long-Term Debt Principal Maturities", "$3,387.8", "$4,726.7", "$7,513.2", "$3,782.0", "$4,925.3", "$13,099.9", "$37,434.9"],
        ["Ground & Operating Lease Obligations", "$1,028.4", "$1,005.5", "$959.3", "$916.1", "$865.6", "$7,201.7", "$11,976.6"],
        ["Total Contractual Cash Obligations", "$4,416.2", "$5,732.2", "$8,472.5", "$4,698.1", "$5,790.9", "$20,301.6", "$49,411.5"],
    ]
    add_styled_table(
        doc,
        ["Contractual Obligation ($M, as of Dec 31, 2025)", "2026", "2027", "2028", "2029", "2030", "Thereafter", "Total"],
        mat_rows,
        title="Table A2 - Scheduled Debt Principal & Operating Lease Obligations ($M)",
        source="AMT FY2025 Form 10-K (Item 7, Material Cash Requirements, filed Feb 24, 2026). Pro forma for Nov 2026 $1.5B USD & €1.2B EUR bond offerings.",
        col_widths=[2.34, 0.66, 0.66, 0.66, 0.66, 0.66, 0.75, 0.75],
        bold_rows={0, 2},
        font_size=7.6,
        left_align_cols={0},
    )

    # Appendix B: Clickable Primary Data Sources
    add_section_h1(doc, "Appendix B: Data Sources & Primary Filings", page_break_before=True)
    add_body_p(
        doc,
        "All historical financial statements, segment disclosures, executive biographies, joint-venture ownership terms, and debt schedules in this draft "
        "are sourced directly from primary SEC EDGAR filings and verified market feeds as of November 27, 2026:",
        space_after=5,
    )
    sources = [
        ("American Tower Corporation FY2025 Form 10-K", "For the Fiscal Year Ended December 31, 2025 (filed February 24, 2026)", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000035/amt-20251231.htm"),
        ("American Tower Corporation Q3 2026 Form 10-Q", "For the Quarterly Period Ended September 30, 2026 (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000157/amt-20260930.htm"),
        ("American Tower Corporation Q3 2026 Earnings Release (Form 8-K, Ex. 99.1)", "Filed October 27, 2026 — FY2026 Guidance & CoreSite Updates", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000154/pressreleaseq32026.htm"),
        ("American Tower Corporation Q4 & FY2025 Earnings Release (Form 8-K, Ex. 99.1)", "Filed February 24, 2026 — Full-Year 2025 Reconciliations", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000032/pressreleaseq42025.htm"),
        ("American Tower Corporation 2026 Definitive Proxy Statement (DEF 14A)", "Filed April 8, 2026 — Governance, Executive Compensation & Ownership", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000088/amt-20260406.htm"),
        ("American Tower Corporation Form 8-K — Proposed $525M DISH/EchoStar Settlement", "Filed November 23, 2026 — FCC Spectrum Trust Lump-Sum Settlement", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000169/amt-20261123.htm"),
        ("American Tower Corporation Form 8-K — €1.20B Euro Senior Notes Offering", "Filed November 25, 2026 — 4.200% due 2031 / 4.500% due 2034", "https://www.sec.gov/Archives/edgar/data/1053507/000119312526478472/d114688d8k.htm"),
        ("American Tower Corporation Form 8-K — $1.50B USD Senior Notes Offering", "Filed November 13, 2026 — 5.300% 2031 / 5.560% 2033 / 5.750% 2036", "https://www.sec.gov/Archives/edgar/data/1053507/000119312526460610/d500777d8k.htm"),
        ("American Tower Corporation Form 8-K — Board Election & $1.79 Q3 Dividend", "Filed September 18, 2026 — Kristen M. Ludgate & Quarterly Distribution", "https://www.sec.gov/Archives/edgar/data/1053507/000105350726000145/exhibit9912026q3dividend.htm"),
    ]
    for idx, (title, desc, url) in enumerate(sources, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.22)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.5)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(9.0)
        r_num.font.bold = True
        r_num.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url, font_size=9.0)
        r_desc = p.add_run(f" — {desc}.")
        r_desc.font.name = "Calibri"
        r_desc.font.size = Pt(8.8)
        r_desc.font.color.rgb = DARK_RGB

    add_bullet_p(
        doc,
        "**Market Data & Peer Benchmarks:** Yahoo Finance (`yfinance`) market close data anchored on November 27, 2026 for AMT, CCI, SBAC, EQIX, DLR, "
        "CLNX.MC, INW.MI, UNIT, ^TNX, ^GSPC, and EURUSD=X (1.0972); peer Q3 2026 earnings releases for Crown Castle (Oct 21, 2026), Equinix (Oct 28, 2026), "
        "Digital Realty (Oct 29, 2026), SBA Communications (Nov 2, 2026), Cellnex (Nov 5, 2026), and INWIT 2026 Guidance (Mar 19, 2026). "
        "Institutional sell-side consensus feeds (FactSet / Bloomberg / S&P Capital IQ: subscription required) were not connected; all forward projections "
        "represent internal draft model estimates tagged [ASSUMPTION].",
        size=8.8,
    )

    # Appendix C: Mandatory Disclosures & Disclaimers
    add_section_h1(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    disc_items = [
        ("Draft Status Notice:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is staged exclusively for internal workflow review and must not be published or distributed externally without full human verification."),
        ("Not Investment Advice:", "This draft does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult qualified financial, legal, and tax advisors before making any investment decision."),
        ("Data Sources, GAAP/Non-GAAP Separation & Assumptions:", "Historical financial figures are sourced from American Tower Corporation's primary SEC EDGAR filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, and 2026 Form 8-Ks) and market close data as of November 27, 2026. GAAP metrics (EBIT, GAAP EBITDA post-SBC, Diluted EPS) and Non-GAAP REIT metrics (Management Adjusted EBITDA, Consolidated AFFO, Attributable AFFO) are explicitly separated and reconciled throughout. All forward financial projections, discount rates, and multiples represent illustrative internal draft assumptions ([ASSUMPTION]) subject to human analyst sign-off. Any unverified figure would be marked [UNSOURCED]."),
        ("Standardized Rating Scale:", "Buy = Expected 12-month price return ≥ +15.0%; Hold = Expected 12-month price return between -10.0% and +15.0%; Sell = Expected 12-month price return ≤ -10.0%. Ratings reflect risk-adjusted 12-month fundamental fair value relative to current market price and are subject to change without notice."),
    ]
    for hdr, body in disc_items:
        add_body_p(doc, f"**{hdr}** {body}", space_after=4.5, size=8.8)

    # Mandatory Analyst Review Sign-Off Box
    sign_rows = [
        ["Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date / Market Close Anchor:", "November 30, 2026 (Market Close: November 27, 2026)"],
        ["Workbook Reconciliation Status:", "AMT_Financial_Model_2026-11-30.xlsx (1,744 live formulas; 0 errors; LibreOffice-verified)"],
        ["Document Classification:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
    ]
    add_styled_table(
        doc,
        ["Internal Review Control Field", "Status / Placeholder"],
        sign_rows,
        title="Internal Analyst Review & Sign-Off Block",
        col_widths=[2.50, 4.64],
        bold_rows={4},
        highlight_rows={4},
        font_size=8.2,
        left_align_cols={0, 1},
    )


# =============================================================================
# Main Assembly Entrypoint
# =============================================================================
def main() -> None:
    doc = init_doc()
    build_page_1(doc)
    build_page_2_toc(doc)
    build_section_1_thesis(doc)
    build_section_2_company_101(doc)
    build_section_3_financials(doc)
    build_section_4_valuation(doc)
    build_appendices(doc)

    doc.save(str(OUT_DOCX))
    # Count words, tables, embedded images
    word_count = sum(len(p.text.split()) for p in doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                word_count += sum(len(p.text.split()) for p in cell.paragraphs)
    img_count = len(doc.inline_shapes)
    tbl_count = len(doc.tables)
    print(f"SUCCESS: Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")
    print(f"Stats: ~{word_count:,} words | {tbl_count} tables | {img_count} embedded charts")


if __name__ == "__main__":
    main()

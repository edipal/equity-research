#!/usr/bin/env python3
"""
Netflix, Inc. (NASDAQ: NFLX) — Institutional Initiating Coverage DOCX Assembler
Reads cached values strictly from NFLX_Financial_Model_2026-11-28.xlsx (data_only=True),
parses prose from NFLX_Research_Document_2026-11-28.md, and embeds all 20 300-DPI charts.
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, List, Optional, Tuple

import openpyxl
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/NFLX")
MODEL_PATH = ROOT / "models" / "NFLX_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = ROOT / "reports" / "NFLX_Research_Document_2026-11-28.md"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "NFLX_Initiation_Report_2026-11-28.docx"

# Institutional color palette (matching Excel model & Matplotlib charts)
NAVY_HEX = "1F4E79"
DARK_NAVY_HEX = "16365C"
SLATE_HEX = "2F5597"
LIGHT_BLUE_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FA"
BORDER_HEX = "CBD5E1"
DRAFT_BG_HEX = "FCE4D6"
DRAFT_RED_HEX = "C00000"
GREEN_HEX = "1E6B3A"
BUY_BG_HEX = "E2EFDA"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_NAVY_RGB = RGBColor(0x16, 0x36, 0x5C)
BODY_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x47, 0x55, 0x69)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# =============================================================================
# XML & FORMATTING HELPERS
# =============================================================================

def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top: int = 55, bottom: int = 55, left: int = 80, right: int = 80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = BORDER_HEX) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_box_borders(table, border_color: str = NAVY_HEX, sz: str = "10") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(paragraph, field_text: str, font_size: float = 8.5, color: RGBColor = MUTED_RGB) -> None:
    run1 = paragraph.add_run()
    run1.font.name = "Calibri"
    run1.font.size = Pt(font_size)
    run1.font.color.rgb = color
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run1._r.append(fld_begin)

    run2 = paragraph.add_run()
    run2.font.name = "Calibri"
    run2.font.size = Pt(font_size)
    run2.font.color.rgb = color
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_text} "
    run2._r.append(instr)

    run3 = paragraph.add_run()
    run3.font.name = "Calibri"
    run3.font.size = Pt(font_size)
    run3.font.color.rgb = color
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run3._r.append(fld_sep)

    run4 = paragraph.add_run()
    run4.font.name = "Calibri"
    run4.font.size = Pt(font_size)
    run4.font.color.rgb = color
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run4._r.append(fld_end)


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.5) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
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


def add_inline_formatted_text(paragraph, text: str, font_size: float = 10.0, color: RGBColor = BODY_RGB) -> None:
    """Parse markdown links, **bold**, *italic*, and `code` cleanly into native Word runs."""
    # Pattern splits markdown tokens cleanly
    token_re = re.compile(r"(\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(paragraph, lbl, url, font_size=font_size)
        elif tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = paragraph.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = paragraph.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_NAVY_RGB
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = color


def add_p_bottom_border(paragraph, color_hex: str = NAVY_HEX, sz: str = "12") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_section_h1(doc: Document, title: str, page_break: bool = True) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(15.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    add_p_bottom_border(p, NAVY_HEX, "12")


def add_section_h2(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(12.0)
        r.font.bold = True
        r.font.color.rgb = DARK_NAVY_RGB


def add_section_h3(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0x2F, 0x55, 0x97)


def add_body_p(doc: Document, text: str, space_after: float = 5.5, font_size: float = 9.8) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_inline_formatted_text(p, text, font_size=font_size, color=BODY_RGB)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "•", space_after: float = 3.5, font_size: float = 9.6) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_inline_formatted_text(p, text, font_size=font_size, color=BODY_RGB)


def add_callout_box(doc: Document, title: str, body: str, bg_hex: str = "F0F4F8", border_hex: str = NAVY_HEX) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=80, bottom=80, left=130, right=120)
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.8)
    rt.font.bold = True
    rt.font.color.rgb = NAVY_RGB
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.12
    add_inline_formatted_text(p2, body, font_size=9.3, color=BODY_RGB)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_styled_table(
    doc: Document,
    headers: List[str],
    rows: List[List[str]],
    col_widths: Optional[List[float]] = None,
    right_align_cols: Optional[set] = None,
    bold_rows: Optional[set] = None,
    highlight_rows: Optional[set] = None,
    italic_rows: Optional[set] = None,
    font_size: float = 8.2,
    caption: Optional[str] = None,
    source_note: Optional[str] = None,
) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(3)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.4)
        rc.font.bold = True
        rc.font.color.rgb = DARK_NAVY_RGB

    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    if col_widths is None:
        total_w = 6.9
        first_w = min(2.3, total_w * 0.34)
        rest_w = (total_w - first_w) / max(1, ncols - 1)
        col_widths = [first_w] + [rest_w] * (ncols - 1)

    right_align_cols = right_align_cols or set(range(1, ncols))
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    italic_rows = italic_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_bold = i in bold_rows
        is_hl = i in highlight_rows
        is_it = i in italic_rows
        bg = LIGHT_BLUE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val)
            # Clean any accidental markdown bold markers inside cell values
            cell_bold = is_bold
            if txt.startswith("**") and txt.endswith("**"):
                txt = txt[2:-2]
                cell_bold = True
            elif txt.startswith("*") and txt.endswith("*"):
                txt = txt[1:-1]
                is_it = True
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = cell_bold
            r.font.italic = is_it
            r.font.color.rgb = DARK_NAVY_RGB if (cell_bold or is_hl) else BODY_RGB

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(source_note)
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


class FigureCounter:
    def __init__(self) -> None:
        self.n = 0

    def embed(self, doc: Document, filename: str, title: str, source: str, width_in: float = 5.8) -> None:
        self.n += 1
        img_path = CHARTS_DIR / filename
        assert img_path.exists(), f"Missing chart file: {img_path}"
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(4)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.paragraph_format.keep_with_next = True
        run = p_img.add_run()
        run.add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after = Pt(6)
        r1 = p_cap.add_run(f"Figure {self.n}: {title}  ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.6)
        r1.font.bold = True
        r1.font.color.rgb = DARK_NAVY_RGB
        r2 = p_cap.add_run(f"Source: {source}")
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.0)
        r2.font.italic = True
        r2.font.color.rgb = MUTED_RGB


# =============================================================================
# NUMBER FORMATTERS
# =============================================================================

def fm(v: Any, decimals: int = 0) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    v = float(v)
    if abs(v) < 0.0005:
        return "$0" if decimals == 0 else f"$0.{'0'*decimals}"
    if v < 0:
        return f"(${abs(v):,.{decimals}f})"
    return f"${v:,.{decimals}f}"


def fp(v: Any, decimals: int = 1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v)*100:.{decimals}f}%"


def fx(v: Any, decimals: int = 1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v):.{decimals}f}x"


def fn(v: Any, decimals: int = 0) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    v = float(v)
    if v < 0:
        return f"({abs(v):,.{decimals}f})"
    return f"{v:,.{decimals}f}"


# =============================================================================
# MARKDOWN PARSER FOR COMPANY 101 (TASK 1 PROSE)
# =============================================================================

def parse_research_sections(md_path: Path) -> dict[int, Tuple[str, List[str]]]:
    """Split NFLX_Research_Document_2026-11-28.md into numbered sections 1..10."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[int, Tuple[str, List[str]]] = {}
    cur_num: Optional[int] = None
    cur_title = ""
    cur_buf: List[str] = []
    sec_re = re.compile(r"^##\s+(\d+)\.\s+(.*)$")
    for ln in lines:
        m = sec_re.match(ln)
        if m:
            if cur_num is not None:
                sections[cur_num] = (cur_title, cur_buf)
            cur_num = int(m.group(1))
            cur_title = m.group(2).strip()
            cur_buf = []
        elif cur_num is not None:
            if ln.strip() == "---":
                continue
            cur_buf.append(ln)
    if cur_num is not None:
        sections[cur_num] = (cur_title, cur_buf)
    return sections


def render_md_lines(doc: Document, lines: List[str]) -> None:
    """Render markdown headings (###/####), paragraphs, bullets, numbered items, and tables cleanly."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Stop before trailing draft footer
        if ln.startswith("*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY"):
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                headers = [c.strip().strip("*") for c in tbl_lines[0].strip("|").split("|")]
                align_row = [c.strip() for c in tbl_lines[1].strip("|").split("|")]
                right_cols = {idx for idx, a in enumerate(align_row) if a.endswith(":")}
                data_rows = []
                bold_rows = set()
                for r_idx, raw in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in raw.strip("|").split("|")]
                    if len(cells) < len(headers):
                        cells += [""] * (len(headers) - len(cells))
                    if any(c.startswith("**") and c.endswith("**") for c in cells[:2]) and ("Total" in cells[0] or "Maximum" in cells[0]):
                        bold_rows.add(r_idx)
                    # Strip markdown asterisks inside table cells cleanly
                    clean_cells = [re.sub(r"\*\*([^*]+)\*\*", r"\1", re.sub(r"\*([^*]+)\*", r"\1", c)).replace("`", "") for c in cells[:len(headers)]]
                    data_rows.append(clean_cells)
                # Check if next non-empty line is italic source caption
                src_note = None
                if i < n and lines[i].strip().startswith("*Source"):
                    src_note = lines[i].strip().strip("*")
                    i += 1
                # Compute sensible column widths totaling 6.9 inches
                ncols = len(headers)
                if ncols == 7:
                    widths = [2.10, 0.78, 0.78, 0.78, 0.86, 0.72, 0.88]
                elif ncols == 6:
                    widths = [1.25, 0.88, 0.82, 1.05, 0.75, 2.15]
                elif ncols == 5:
                    widths = [1.35, 1.15, 0.90, 1.75, 1.75]
                else:
                    widths = None
                add_styled_table(
                    doc,
                    headers=headers,
                    rows=data_rows,
                    col_widths=widths,
                    right_align_cols=right_cols,
                    bold_rows=bold_rows,
                    font_size=7.9,
                    source_note=src_note,
                )
            continue

        if ln.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(7)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(ln[5:].strip())
            r.font.name = "Calibri"
            r.font.size = Pt(10.2)
            r.font.bold = True
            r.font.color.rgb = DARK_NAVY_RGB
            i += 1
            continue

        if ln.startswith("### "):
            add_section_h3(doc, ln[4:].strip())
            i += 1
            continue

        if ln.startswith("* ") or ln.startswith("- "):
            add_bullet_p(doc, ln[2:].strip(), bullet_char="•")
            i += 1
            continue

        num_m = re.match(r"^(\d+)\.\s+(.*)$", ln)
        if num_m:
            add_bullet_p(doc, num_m.group(2).strip(), bullet_char=f"{num_m.group(1)}.")
            i += 1
            continue

        if ln.startswith("*Source"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*"))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue

        add_body_p(doc, ln)
        i += 1


# =============================================================================
# MAIN DOCUMENT BUILDER
# =============================================================================

def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Read key anchor figures directly from cached Excel workbook
    cur_px = float(ws_val["C15"].value)        # 60.93
    tgt_px = float(ws_val["C16"].value)        # 74.00
    upside = float(ws_val["C17"].value)        # 0.2145
    rating = str(ws_val["C18"].value)          # BUY
    street_pt = float(ws_val["C19"].value)     # 84.55
    mkt_cap = float(ws_dcf["C12"].value)       # 253469.14
    ev_cur = float(ws_dcf["C19"].value)        # 260378.58
    dil_sh = float(ws_dcf["C11"].value)        # 4160.01
    gross_debt = float(ws_dcf["C13"].value)    # 15132.39
    cash_st = float(ws_dcf["C16"].value)       # 8222.95
    wacc_val = float(ws_wacc["C29"].value)     # 0.10891
    ke_val = float(ws_wacc["C10"].value)       # 0.1127
    kd_at = float(ws_wacc["C17"].value)        # 0.045425
    dcf_pgr = float(ws_dcf["C60"].value)       # 62.374
    dcf_mult = float(ws_dcf["D60"].value)      # 85.357
    tv_pct = float(ws_dcf["C52"].value)        # 0.7297

    doc = Document()

    # Configure page margins (0.8" left/right -> 6.9" printable width; 0.7" top/bottom)
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.68)
    section.bottom_margin = Inches(0.68)
    section.left_margin = Inches(0.80)
    section.right_margin = Inches(0.80)
    section.different_first_page_header_footer = True

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.8)
    normal.font.color.rgb = BODY_RGB

    # Running Header (Pages 2+)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr1 = hp.add_run("Netflix, Inc. (NASDAQ: NFLX)  |  Initiating Coverage  |  ")
    hr1.font.name = "Calibri"
    hr1.font.size = Pt(8.2)
    hr1.font.color.rgb = MUTED_RGB
    hr2 = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY")
    hr2.font.name = "Calibri"
    hr2.font.size = Pt(8.2)
    hr2.font.bold = True
    hr2.font.color.rgb = RED_RGB
    add_p_bottom_border(hp, BORDER_HEX, "6")

    # Running Footer (Pages 2+)
    ftr = section.footer
    fp_p = ftr.paragraphs[0]
    fp_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fr1 = fp_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     November 28, 2026     |     Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(8.0)
    fr1.font.color.rgb = MUTED_RGB
    add_field(fp_p, "PAGE", font_size=8.0, color=MUTED_RGB)
    fr2 = fp_p.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(8.0)
    fr2.font.color.rgb = MUTED_RGB
    add_field(fp_p, "NUMPAGES", font_size=8.0, color=MUTED_RGB)

    # First-page minimal footer
    fp1 = section.first_page_footer.paragraphs[0]
    fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | See Appendix C for Important Disclosures & Analyst Review Status")
    fr_f1.font.name = "Calibri"
    fr_f1.font.size = Pt(7.8)
    fr_f1.font.italic = True
    fr_f1.font.color.rgb = MUTED_RGB

    figs = FigureCounter()

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Draft Warning Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner_tbl.autofit = False
    banner_tbl.columns[0].width = Inches(6.9)
    bcell = banner_tbl.cell(0, 0)
    bcell.width = Inches(6.9)
    set_cell_shading(bcell, DRAFT_BG_HEX)
    set_cell_margins(bcell, top=45, bottom=45, left=80, right=80)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(9.2)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead
    pm = doc.add_paragraph()
    pm.paragraph_format.space_before = Pt(6)
    pm.paragraph_format.space_after = Pt(2)
    rm1 = pm.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE  |  ")
    rm1.font.name = "Calibri"
    rm1.font.size = Pt(9.5)
    rm1.font.bold = True
    rm1.font.color.rgb = NAVY_RGB
    rm2 = pm.add_run("COMMUNICATION SERVICES — GLOBAL STREAMING & DIGITAL ADVERTISING")
    rm2.font.name = "Calibri"
    rm2.font.size = Pt(9.0)
    rm2.font.color.rgb = MUTED_RGB

    # Title
    pt = doc.add_paragraph()
    pt.paragraph_format.space_before = Pt(0)
    pt.paragraph_format.space_after = Pt(2)
    rt1 = pt.add_run("Netflix, Inc. (NASDAQ: NFLX)")
    rt1.font.name = "Calibri"
    rt1.font.size = Pt(21.0)
    rt1.font.bold = True
    rt1.font.color.rgb = DARK_NAVY_RGB

    psub = doc.add_paragraph()
    psub.paragraph_format.space_before = Pt(0)
    psub.paragraph_format.space_after = Pt(6)
    rsub = psub.add_run("Two-Year Valuation Trough Offers Compelling Entry Into Global Streaming's Premier Margin & Cash-Flow Compounder")
    rsub.font.name = "Calibri"
    rsub.font.size = Pt(11.2)
    rsub.font.italic = True
    rsub.font.color.rgb = NAVY_RGB
    add_p_bottom_border(psub, NAVY_HEX, "14")

    # Meta line
    pmeta = doc.add_paragraph()
    pmeta.paragraph_format.space_before = Pt(3)
    pmeta.paragraph_format.space_after = Pt(5)
    rm_a = pmeta.add_run("Date: November 28, 2026   |   Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]   |   All Per-Share Data 10-for-1 Split-Adjusted (Nov 17, 2025)")
    rm_a.font.name = "Calibri"
    rm_a.font.size = Pt(8.4)
    rm_a.font.color.rgb = MUTED_RGB

    # Rating & Market Snapshot Box (4-column compact institutional grid)
    snap_tbl = doc.add_table(rows=3, cols=4)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    snap_tbl.autofit = False
    set_box_borders(snap_tbl, NAVY_HEX, "10")
    snap_w = [1.55, 1.85, 1.75, 1.75]
    snap_data = [
        ("RATING", f"{rating}", "CURRENT PRICE (11/27/26)", f"${cur_px:.2f}"),
        ("12-MONTH TARGET", f"${tgt_px:.2f} (+{upside*100:.1f}%)", "52-WEEK RANGE", "$56.56 – $109.73"),
        ("DILUTED MKT CAP / EV", f"${mkt_cap/1000:.1f}B / ${ev_cur/1000:.1f}B", "CREDIT / SHARES (TSM)", f"S&P A / A3  |  {dil_sh/1000:.2f}B"),
    ]
    for r_i, (k1, v1, k2, v2) in enumerate(snap_data):
        row = snap_tbl.rows[r_i]
        set_row_cant_split(row)
        vals = [k1, v1, k2, v2]
        for c_i, txt in enumerate(vals):
            cell = row.cells[c_i]
            cell.width = Inches(snap_w[c_i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=40, bottom=40, left=65, right=65)
            if c_i in (0, 2):
                set_cell_shading(cell, "EDF2F7")
            elif r_i == 0 and c_i == 1:
                set_cell_shading(cell, BUY_BG_HEX)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(8.6 if c_i in (0, 2) else (10.5 if (r_i == 0 and c_i == 1) else 9.2))
            r.font.bold = True if (c_i in (0, 2) or r_i in (0, 1)) else False
            if r_i == 0 and c_i == 1:
                r.font.color.rgb = GREEN_RGB
            elif c_i in (0, 2):
                r.font.color.rgb = MUTED_RGB
            else:
                r.font.color.rgb = DARK_NAVY_RGB

    # Key Thesis Bullets on Page 1 (tightened so entire Page 1 + Summary Table fits on Page 1)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(4)
    p_th.paragraph_format.space_after = Pt(2)
    rth = p_th.add_run("INVESTMENT SUMMARY")
    rth.font.name = "Calibri"
    rth.font.size = Pt(9.2)
    rth.font.bold = True
    rth.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiate at BUY — $74.00 Target (+21.5% Upside):** Post ~43% 52W sell-off (WBD bid anxiety, $300M FY26 ad trim, 4.94% 10Y yield), NFLX trades at **16.0x FY27E GAAP EPS ($3.80)** and **13.5x FY27E EBITDA ($19.28B)** — a 17% P/E discount to peers despite ~10% growth & 36% ROIC.",
        "**Scale Leverage Drives 31.5% → 37.6% EBIT Margins:** Pure-play scale (>325M paid households) cut content amortization from 44.4% (FY22A) to 35.1% (FY26E); Q4'26 restructuring (~1,000 roles) & disciplined spend (~1.08x–1.04x) drive a **13.0% GAAP EBIT CAGR** (SBC expensed) [ASSUMPTION].",
        "**Ad Tier & 15-Country 2027 Expansion Catalyst:** Reaching >250M monthly active viewers & >60% of sign-ups, proprietary **Netflix Ads Suite** expands into 15 new countries in March 2027 alongside WWE/NFL/FIFA live events, scaling ads from $2.7B (FY26E) to **$7.7B** by FY31E [ASSUMPTION].",
        "**Fortress Cash Flow & ~20% Share Reduction:** Banking $2.80B WBD breakup fee & buying back $10.78B in 9M'26 ($22.3B left), Core FCF compounds from **$11.1B (FY26E) to $24.6B (FY31E)**, funding ~$85B in FY27E–FY31E buybacks & 19.6% Core EPS CAGR [ASSUMPTION].",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■", space_after=1.8, font_size=8.2)

    # Figure 1 (Stock Chart) on Page 1 — sized cleanly so Summary Table fits on Page 1
    figs.embed(
        doc,
        "chart_01_stock_price_performance.png",
        "Netflix (NFLX) 24-Month Split-Adjusted Share Price vs. $74.00 12-Month Target Price",
        "Digrin monthly closes (Nov 2024–Oct 2026); NASDAQ close Nov 27, 2026 ($60.93).",
        width_in=3.85,
    )

    # Page 1 Compact Financial Summary Table (FY2023A – FY2027E)
    cols_p1 = [4, 5, 6, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E
    hdr_p1 = ["Summary Financials ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    rows_p1 = [
        ["Total Revenue ($M)"] + [fm(ws_is.cell(6, c).value) for c in cols_p1],
        ["  YoY Revenue Growth %"] + [fp(ws_is.cell(7, c).value) for c in cols_p1],
        ["GAAP EBIT (Margin %)"] + [f"{fm(ws_is.cell(17, c).value)} ({fp(ws_is.cell(18, c).value)})" for c in cols_p1],
        ["Operating EBITDA ($M)"] + [fm(ws_is.cell(34, c).value) for c in cols_p1],
        ["GAAP Diluted EPS ($)"] + [fm(ws_is.cell(29, c).value, 2) for c in cols_p1],
        ["Core FCF (Ex-WBD Fee)"] + [fm(ws_cf.cell(36, c).value) for c in cols_p1],
        ["EV/EBITDA | P/E ($60.93)"] + [f"{fx(ev_cur / float(ws_is.cell(34, c).value))} | {fx(cur_px / float(ws_is.cell(29, c).value))}" for c in cols_p1],
    ]
    add_styled_table(
        doc,
        headers=hdr_p1,
        rows=rows_p1,
        col_widths=[1.95, 0.99, 0.99, 0.99, 0.99, 0.99],
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={0, 2, 4, 5},
        italic_rows={1},
        font_size=7.3,
        source_note="Source: Netflix FY23–FY25 10-K, Q3'26 10-Q, Base Case model [ASSUMPTION]. FY26E GAAP EPS incl. $2.8B WBD fee ($3.07 Core).",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & REPORT NAVIGATION
    # =========================================================================
    doc.add_page_break()
    p_toc_h = doc.add_paragraph()
    p_toc_h.paragraph_format.space_before = Pt(4)
    p_toc_h.paragraph_format.space_after = Pt(8)
    rtoc = p_toc_h.add_run("TABLE OF CONTENTS")
    rtoc.font.name = "Calibri"
    rtoc.font.size = Pt(15.0)
    rtoc.font.bold = True
    rtoc.font.color.rgb = NAVY_RGB
    add_p_bottom_border(p_toc_h, NAVY_HEX, "12")

    # Word Dynamic TOC Field (updates automatically in Microsoft Word / LibreOffice)
    p_toc_fld = doc.add_paragraph()
    p_toc_fld.paragraph_format.space_before = Pt(2)
    p_toc_fld.paragraph_format.space_after = Pt(6)
    add_field(p_toc_fld, 'TOC \\o "1-3" \\h \\z \\u', font_size=9.5, color=BODY_RGB)

    # Clean Static Report Structure Overview Table (ensures crisp visual TOC in PDF immediately)
    toc_rows = [
        ["Page 1", "Initiating Coverage Summary", "Rating Box, 4 Investment Thesis Pillars, Figure 1 Stock Chart, Summary Financial Table"],
        ["Section 1", "Investment Thesis, Scenarios & Catalysts", "Core Thesis Pillars, Bear/Base/Bull Scenarios (Figure 2), 12M Catalysts & Key Risks"],
        ["Section 2", "Company 101: Business & Industry Analysis", "Overview, History, DEF 14A Management Bios & Governance, Products/Ads, GTM, Industry, Comps, TAM & 10 Risks (Figures 3–7)"],
        ["Section 3", "Financial Analysis & Content Accounting", "Revenue Model, Income Statement, Content Spend vs. Amortization, Cash Flows, Buybacks & Balance Sheet (Figures 8–14)"],
        ["Section 4", "Valuation Analysis & Price Target", "Valuation Reconciliation, Football Field, WACC Build, DCF & 5×5 Sensitivities, 8-Peer Comps & Precedent M&A (Figures 15–20)"],
        ["Appendix A", "Extended Financial Model Tables", "Full 10-Year Historical & Projected Statements (FY2022A–FY2031E) from Audited Workbook"],
        ["Appendix B", "Data Sources & References", "Primary SEC EDGAR Filings (CIK 0001065280), Market Feeds, Credit Ratings & Industry Reports"],
        ["Appendix C", "Important Disclosures & Review Status", "Draft Notice, Rating Definitions, GAAP/Non-GAAP Policy, Stock Split Note & Analyst Sign-Off"],
    ]
    add_styled_table(
        doc,
        headers=["Section", "Title", "Key Analytical Contents"],
        rows=toc_rows,
        col_widths=[0.95, 2.25, 3.70],
        right_align_cols=set(),
        bold_rows=set(),
        font_size=8.6,
        caption="Report Navigation Guide (20 Figures | Audited 9-Tab Financial Model Linked)",
        source_note="Note: Dynamic Microsoft Word TOC field is embedded above (right-click -> Update Field in Word to refresh page numbers).",
    )

    add_callout_box(
        doc,
        "Model Integrity & Analytical Standards Disclosure",
        "All historical financials in this report are sourced directly from Netflix, Inc.'s SEC EDGAR filings (FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q, Q3 2026 Shareholder Letter, and 2026 DEF 14A Proxy). All share counts, EPS figures, and historical prices are 100% adjusted for Netflix's 10-for-1 forward stock split effective November 17, 2025. GAAP and Non-GAAP metrics are explicitly separated: Stock-Based Compensation (~1.1% of revenue) is retained as a real operating expense in GAAP EBIT and DCF UFCF, while Content Amortization is retained inside operating costs (excluded from Operating EBITDA) and explicitly reconciled against Cash Additions to Content Assets in Cash Flow and UFCF. Companion Excel workbook (NFLX_Financial_Model_2026-11-28.xlsx) passed automated formula audit (1,368 live formulas, 0 errors, 0 uncached) and institutional DCF validation (PASS).",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCENARIOS & CATALYSTS
    # =========================================================================
    add_section_h1(doc, "1. INVESTMENT THESIS, SCENARIO ANALYSIS & KEY CATALYSTS", page_break=True)

    add_body_p(
        doc,
        "We initiate coverage of **Netflix, Inc. (NASDAQ: NFLX)** with a **BUY** rating and a **12-month Target Price of $74.00**, representing **+21.5% implied upside** from the November 27, 2026 closing price of **$60.93** (and a conservative 12.5% discount to the Street consensus mean target price of $84.55 across 51 covering analysts per S&P Global Market Intelligence). Following a ~43% 52-week drawdown from its post-split high of $109.73, the market is pricing Netflix at **16.0x FY2027E GAAP Diluted EPS ($3.80)** and **13.5x FY2027E Operating EBITDA ($19.28B)** — near a two-year trough that undervalues Netflix's durable 9%–11% revenue compounding, 33%–38% GAAP operating margin trajectory, nascent high-margin advertising scale-up, and massive capital return engine."
    )

    add_section_h2(doc, "1.1 Four Core Pillars of Our BUY Thesis")
    thesis_pillars = [
        "**Pillar 1 — Global Scale & Content Amortization Leverage Drive Structural Margin Expansion:** With >325 million paid households and $51.1B in FY2026E revenue (100% pure-play streaming), Netflix amortizes a ~$19–$26B annual content slate across a far larger subscriber base than any pure-play SVOD rival. Content amortization fell from 44.4% of revenue in FY2022A to 36.3% in FY2025A and is projected to decline to 32.0% by FY2031E [ASSUMPTION], expanding GAAP operating margin (with SBC fully expensed) from **31.5% in FY2026E to 37.6% in FY2031E** (+610 bps).",
        "**Pillar 2 — Advertising Tier & In-House Ad Tech Inflection (2027 Catalyst):** While Netflix's Q3 2026 trim to FY2026 ad revenue guidance ($2.7B vs. $3.0B prior) sparked near-term disappointment, underlying reach surged past **250 million global monthly active viewers** (>60% of sign-ups across initial ad markets). Completion of Netflix's proprietary **Netflix Ads Suite**, programmatic DSP integrations (Amazon, Trade Desk, Google DV360), live sports ad inventory (WWE, NFL, FIFA Women's World Cup), and March 2027 expansion into **15 new countries** position ad revenue to scale from $2.7B (5.3% of sales) in FY2026E to **$7.66B (9.7% of sales)** by FY2031E at ~65%–75% incremental margins [ASSUMPTION].",
        "**Pillar 3 — Disciplined Content Cash Conversion & Aggressive Buyback Compounding:** Unlike legacy studios carrying heavy linear-TV debt, Netflix operates at just **0.43x Net Debt / Operating EBITDA** (S&P A / Moody's A3) after walking away from the Warner Bros. Discovery bidding war in February 2026 with a **$2.80 billion cash termination fee**. With cash content additions managed tightly at 1.10x amortization in FY2026E tapering to 1.04x by FY2031E [ASSUMPTION], Core Free Cash Flow expands from **$11.11B in FY2026E to $24.62B in FY2031E** — funding ~$85B in cumulative FY2027E–FY2031E buybacks that retire ~20% of diluted shares and propel GAAP Diluted EPS from $3.07 (Core FY26E) to **$7.52 by FY2031E (19.6% Core EPS CAGR)**.",
        "**Pillar 4 — Asymmetric Valuation Reset Against Elevated Rates:** Today's 4.94% 10-year Treasury yield penalizes long-duration equities via a lofty 10.89% WACC, yet even under that punitive discount rate our Perpetuity Growth DCF ($62.37, implying just 10.2x FY31E EBITDA) fully underpins the current $60.93 stock price. Meanwhile, Exit Multiple DCF ($85.36 at 16.0x FY31E EBITDA) and Trading Comps ($74.38 on FY27E EV/EBITDA; $73.53 on FY27E P/E) point cleanly to our **$74.00 Base Target**, creating an asymmetric **2.2:1 Base-to-Bear** and **5.2:1 Bull-to-Bear** risk/reward skew.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, bullet_char="■")

    add_section_h2(doc, "1.2 Bear / Base / Bull Scenario Framework")
    scen_headers = ["Scenario", "Prob.", "FY26E–31E Rev CAGR", "FY31E EBIT Margin", "DCF Avg ($/sh)", "Target ($/sh)", "Wtd. Value", "Key Scenario Drivers"]
    scen_rows = [
        ["Bear Case (Case = 1)", fp(ws_val["B23"].value, 0), fp(ws_val["C23"].value), fp(ws_val["D23"].value), fm(ws_val["E23"].value, 2), fm(ws_val["F23"].value, 2), fm(ws_val["G23"].value, 2), "Ad-tech lag persists; YouTube erodes viewing share; sports inflation"],
        ["Base Case (Case = 2)", fp(ws_val["B24"].value, 0), fp(ws_val["C24"].value), fp(ws_val["D24"].value), fm(ws_val["E24"].value, 2), fm(ws_val["F24"].value, 2), fm(ws_val["G24"].value, 2), "9–11% growth tapering to 7.6%; Ads reach $7.7B; 37.6% EBIT margin"],
        ["Bull Case (Case = 3)", fp(ws_val["B25"].value, 0), fp(ws_val["C25"].value), fp(ws_val["D25"].value), fm(ws_val["E25"].value, 2), fm(ws_val["F25"].value, 2), fm(ws_val["G25"].value, 2), "15 new ad markets + CPM surge + live sports pricing -> 41.2% margin"],
        ["Prob.-Weighted Value", fp(ws_val["B26"].value, 0), "—", "—", "—", fm(ws_val["F26"].value, 2), fm(ws_val["G26"].value, 2), "Closely corroborates $74.00 Blended 12M Target (+21.5% upside)"],
    ]
    add_styled_table(
        doc,
        headers=scen_headers,
        rows=scen_rows,
        col_widths=[1.15, 0.45, 0.72, 0.68, 0.68, 0.68, 0.64, 1.90],
        right_align_cols={1, 2, 3, 4, 5, 6},
        bold_rows={1, 3},
        highlight_rows={3},
        font_size=7.6,
        caption="Table 1: Multi-Scenario Financial & Valuation Matrix (Linked to Scenarios!C4 Live Toggle)",
        source_note="Source: Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
    )

    figs.embed(
        doc,
        "chart_14_scenario_revenue_ebit_comparison.png",
        "Bear / Base / Bull Case Comparison — FY2031E Revenue, GAAP EBIT Margin & Scenario Target Prices",
        "Internal financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
        width_in=5.8,
    )

    add_section_h2(doc, "1.3 Key 12-Month Catalysts & Primary Thesis Risks")
    add_bullet_p(doc, "**Q4 2026 Live Event Tentpoles (Nov–Dec 2026):** NFL Thanksgiving Eve (Nov 25) and Christmas Day doubleheader (Dec 25) plus *Tyson Fury vs. Anthony Joshua* live boxing (Dec 11) test live-event sign-up velocity and premium ad CPM monetization.")
    add_bullet_p(doc, "**Q4 2026 Earnings & FY2027 Guidance (Late January 2027):** Key reset event establishing normalized post-WBD-fee FY2027E FCF (~$14.5B est.), post-restructuring FY2027E EBIT margin (~33%+), and FY2027 advertising revenue acceleration.")
    add_bullet_p(doc, "**15-Country Ad-Tier Rollout (March 2027) & 2027 Upfronts (May 2027):** First international ad-tier wave across 9 EMEA markets, Colombia, Peru, and New Zealand plus Upfront commitments validate Netflix Ads Suite execution.")
    add_bullet_p(doc, "**FIFA Women's World Cup 2027 (Summer 2027):** Exclusive U.S./Canada broadcast creates a multi-week live-sports advertising and retention catalyst.")
    add_bullet_p(doc, "**Key Risks to Monitor:** (1) Persistent ad-tech monetization delays below $3.5B in FY27E; (2) continued U.S. TV share loss to YouTube (15.8% vs. NFLX 7.7% per Nielsen Aug 2026) and flat viewing hours per household; (3) higher-for-longer 10Y Treasury yields (>5.5% compresses PGR DCF toward ~$57/sh); and (4) sports-rights inflation or renewed mega-M&A ambitions. See Section 2.9 for our full 10-point risk assessment.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (FULL TASK 1 PROSE + IN-CONTEXT CHARTS)
    # =========================================================================
    add_section_h1(doc, "2. COMPANY 101: BUSINESS OVERVIEW, STRATEGY & INDUSTRY LANDSCAPE", page_break=True)
    sections = parse_research_sections(RESEARCH_MD)

    # Render Task 1 Sections 1 through 9 with contextual chart insertions
    sec_chart_hooks = {
        1: ("chart_05_regional_growth_comparison.png", "Quarterly FX-Neutral Regional Revenue Growth Trajectory (Q3 2025 – Q3 2026)", "Netflix Q3 2025 – Q3 2026 Shareholder Letters & Form 10-Q filings (Oct 2026)."),
        3: ("chart_27_ownership_structure.png", "Netflix Shareholder Ownership Structure (One-Share, One-Vote Common Stock)", "Netflix 2026 Proxy Statement (DEF 14A, filed April 16, 2026) & S&P Global Market Intelligence."),
        4: ("chart_03_revenue_by_product_stacked_area.png", "Revenue by Monetization Stream — Core Subscriptions vs. Advertising Ramp (FY2022A–FY2031E)", "Netflix FY2022–FY2025 10-K, Q3 2026 Shareholder Letter ($2.7B FY26E ads), internal model [ASSUMPTION]."),
        7: ("chart_17_nielsen_tv_viewing_share.png", "U.S. Television Viewing Share by Streaming Platform (Nielsen The Gauge 2026)", "Nielsen The Gauge (May & August 2026 U.S. TV viewing reports)."),
        8: ("chart_15_global_streaming_tam.png", "Global Video Streaming Market TAM (2025–2031E) & Implied Netflix Revenue Share", "Mordor Intelligence (Sep 2026, 10.85% CAGR) & internal Netflix Base Case revenue model [ASSUMPTION]."),
    }

    for sec_num in range(1, 10):
        if sec_num not in sections:
            continue
        sec_title, sec_lines = sections[sec_num]
        add_section_h2(doc, f"2.{sec_num} {sec_title.title()}")
        render_md_lines(doc, sec_lines)
        if sec_num in sec_chart_hooks:
            fname, ctitle, csrc = sec_chart_hooks[sec_num]
            figs.embed(doc, fname, ctitle, csrc, width_in=5.65)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & CONTENT ACCOUNTING
    # =========================================================================
    add_section_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & CONTENT ACCOUNTING", page_break=True)

    add_body_p(
        doc,
        "Our 3-statement financial model (`NFLX_Financial_Model_2026-11-28.xlsx`) spans four historical fiscal years (`FY2022A–FY2025A`), trailing-twelve-month actuals through September 30, 2026 (`LTM Q3'26A`), full-year `FY2026E` (anchored tightly to Q3 2026 guidance), and a five-year forward projection horizon (`FY2027E–FY2031E`). All historical figures tie to SEC EDGAR XBRL filings, all per-share metrics are 10-for-1 split-adjusted, and Balance Sheet checks equal **$0.00 in every period** across Bear, Base, and Bull cases."
    )

    # 3.1 Revenue Model & Regional Dynamics
    add_section_h2(doc, "3.1 Revenue Drivers, Regional Mix & Advertising Inflection")
    add_body_p(
        doc,
        "We forecast consolidated revenue expanding from **$45.18B in FY2025A** and **$51.12B in FY2026E (+13.1% YoY, matching management's $51.1B guide)** to **$79.10B by FY2031E** — a **9.1% 5-year CAGR** [ASSUMPTION]. Growth moderates gracefully from 10.9% in FY2027E to 7.6% by FY2031E as mature UCAN settles into mid-to-high single-digit pricing-and-ads compounding (6.4% by FY31E), while APAC (11.0%–14.4%) and LATAM (8.8%–17.4%) lead volume growth. Critically, high-margin advertising revenue expands from ~$1.50B in FY2025A and **$2.70B in FY2026E (5.3% of revenue)** to **$7.66B in FY2031E (9.7% of revenue)** following March 2027's 15-country ad-tier launch [ASSUMPTION]."
    )

    # Compact Forecast Table: FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY29E, FY31E (8 data cols -> readable)
    c_main = [4, 5, 6, 8, 9, 10, 11, 13]
    hdr_yrs = [str(ws_rev.cell(5, c).value) for c in c_main]

    rev_rows = [
        ["UCAN ($M)"] + [fm(ws_rev.cell(6, c).value) for c in c_main],
        ["EMEA ($M)"] + [fm(ws_rev.cell(9, c).value) for c in c_main],
        ["LATAM ($M)"] + [fm(ws_rev.cell(12, c).value) for c in c_main],
        ["APAC ($M)"] + [fm(ws_rev.cell(15, c).value) for c in c_main],
        ["Legacy DVD ($M)"] + [fm(ws_rev.cell(18, c).value) for c in c_main],
        ["Total Revenue ($M)"] + [fm(ws_rev.cell(19, c).value) for c in c_main],
        ["  YoY Growth %"] + [fp(ws_rev.cell(20, c).value) for c in c_main],
        ["Memo: Subscription & Other ($M)"] + [fm(ws_rev.cell(25, c).value) for c in c_main],
        ["Memo: Advertising Revenue ($M)"] + [fm(ws_rev.cell(26, c).value) for c in c_main],
        ["  Advertising % of Revenue"] + [fp(ws_rev.cell(27, c).value) for c in c_main],
    ]
    add_styled_table(
        doc,
        headers=["Revenue Segment ($M)"] + hdr_yrs,
        rows=rev_rows,
        col_widths=[1.86] + [0.63] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={5, 8},
        highlight_rows={5},
        italic_rows={6, 9},
        font_size=7.3,
        caption="Table 2: Consolidated Revenue Model by Geography & Monetization Stream (FY2023A–FY2031E)",
        source_note="Source: Netflix FY2023–FY2025 Form 10-K, Q3 2026 Shareholder Letter, internal Base Case model (Revenue Model tab) [ASSUMPTION].",
    )

    figs.embed(doc, "chart_02_revenue_and_growth.png", "Consolidated Revenue ($B) and YoY Growth Trajectory (FY2022A–FY2031E)", "Netflix FY2022–FY2025 10-K, Q3 2026 guidance, internal Base Case model [ASSUMPTION].", width_in=5.65)
    figs.embed(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Streaming Revenue Mix by Geography — UCAN, EMEA, LATAM & APAC (FY2022A–FY2031E)", "Netflix FY2022–FY2025 10-K & internal Base Case Revenue Model [ASSUMPTION].", width_in=5.65)

    # 3.2 Profitability, Margins & GAAP SBC Discipline
    add_section_h2(doc, "3.2 Margin Expansion, Operating Leverage & GAAP Earnings Profile")
    add_body_p(
        doc,
        "Netflix's operating leverage is propelled by two structural forces: (1) **content amortization leverage** (amortization declines from 36.3% of sales in FY2025A and 35.1% in FY2026E to 32.0% by FY2031E as global programming costs scale sub-linearly with revenue), and (2) **disciplined OpEx scaling** (Sales & Marketing, Tech & Dev, and G&A decline cumulatively by ~220 bps as a % of revenue through FY2031E, aided by Q4 2026's ~1,000-role workforce streamlining). We retain **Stock-Based Compensation (~1.1% of revenue, $562M–$870M/yr) strictly as a real GAAP expense** inside EBIT and Net Income. Note that FY2026E GAAP Net Income ($15.15B, $3.59 Diluted EPS) includes the one-time $2.80B pre-tax WBD termination fee ($2.21B after-tax, or $0.52/share); excluding that fee, Core Diluted EPS expands cleanly from **$3.07 in FY2026E to $3.80 in FY2027E (+23.9%)** and **$7.52 by FY2031E**."
    )

    is_rows = [
        ["Total Revenues"] + [fm(ws_is.cell(6, c).value) for c in c_main],
        ["  Amortization of Content Assets"] + [fm(ws_is.cell(8, c).value) for c in c_main],
        ["  Other Cost of Revenues"] + [fm(ws_is.cell(9, c).value) for c in c_main],
        ["Gross Profit"] + [fm(ws_is.cell(11, c).value) for c in c_main],
        ["  Gross Margin %"] + [fp(ws_is.cell(12, c).value) for c in c_main],
        ["Sales & Marketing"] + [fm(ws_is.cell(13, c).value) for c in c_main],
        ["Technology & Development"] + [fm(ws_is.cell(14, c).value) for c in c_main],
        ["General & Administrative"] + [fm(ws_is.cell(15, c).value) for c in c_main],
        ["Operating Income (GAAP EBIT)"] + [fm(ws_is.cell(17, c).value) for c in c_main],
        ["  GAAP EBIT Margin %"] + [fp(ws_is.cell(18, c).value) for c in c_main],
        ["Interest & Other Income / (Exp.)"] + [fm(float(ws_is.cell(19, c).value) + float(ws_is.cell(20, c).value)) for c in c_main],
        ["Provision for Income Taxes"] + [fm(ws_is.cell(22, c).value) for c in c_main],
        ["GAAP Net Income"] + [fm(ws_is.cell(24, c).value) for c in c_main],
        ["Diluted Shares (M, Split-Adj.)"] + [fn(ws_is.cell(27, c).value, 0) for c in c_main],
        ["GAAP Diluted EPS ($)"] + [fm(ws_is.cell(29, c).value, 2) for c in c_main],
        ["Core Diluted EPS (Excl. WBD Fee)"] + [fm(ws_is.cell(38, c).value, 2) for c in c_main],
        ["Operating EBITDA (Excl. Content Amort.)"] + [fm(ws_is.cell(34, c).value) for c in c_main],
        ["  Operating EBITDA Margin %"] + [fp(ws_is.cell(35, c).value) for c in c_main],
    ]
    add_styled_table(
        doc,
        headers=["Income Statement ($M, ex. EPS)"] + hdr_yrs,
        rows=is_rows,
        col_widths=[1.86] + [0.63] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={0, 3, 8, 12, 14, 15, 16},
        highlight_rows={8, 14},
        italic_rows={4, 9, 17},
        font_size=7.2,
        caption="Table 3: Consolidated Income Statement — US GAAP Basis (FY2023A–FY2031E; Full FY22A–FY31E in Appendix A)",
        source_note="Source: Netflix FY2023–FY2025 10-K, Q3 2026 10-Q, internal Base Case model (Income Statement tab) [ASSUMPTION]. SBC fully expensed in GAAP EBIT.",
    )

    figs.embed(doc, "chart_10_gross_and_ebit_margin_expansion.png", "Gross, Operating EBITDA & GAAP EBIT Margin Expansion (FY2022A–FY2031E)", "Netflix FY2022–FY2025 10-K, Q3 2026 31.5% FY26E guide, internal Base Case model [ASSUMPTION].", width_in=5.65)
    figs.embed(doc, "chart_11_ebitda_and_opex_leverage.png", "Operating Cost Structure (% of Revenue) — Content Amortization & OpEx Leverage", "Netflix FY2022–FY2025 10-K & internal Base Case Income Statement [ASSUMPTION].", width_in=5.65)

    # 3.3 Cash Flow Statement & Content Accounting Reconciliation
    add_section_h2(doc, "3.3 Content Accounting Reconciliation, Free Cash Flow & Buyback Engine")
    add_body_p(
        doc,
        "A defining feature of institutional streaming analysis is distinguishing **P&L Content Amortization** from **Cash Additions to Content Assets**. Under US GAAP, Netflix capitalizes produced and licensed programming onto its balance sheet ($34.61B net content assets as of September 30, 2026) and amortizes it over viewing lives (~90% within 4 years) inside Cost of Revenues. On the Cash Flow Statement, non-cash Content Amortization is added back while full **Cash Additions to Content Assets** are deducted inside Operating Cash Flow (`CFO`). During growth phases, Netflix targets a **~1.1x cash content spend-to-amortization ratio** ($19.74B cash additions vs. $17.94B amortization in FY2026E), creating a real **$1.44B net content cash reinvestment drag** (after content liability changes). In our projections, we model this ratio tapering gradually from **1.10x (FY26E) to 1.04x (FY31E)** [ASSUMPTION], deducting full net content reinvestment inside both FCF and DCF UFCF."
    )

    cf_rows = [
        ["GAAP Net Income"] + [fm(ws_cf.cell(6, c).value) for c in c_main],
        ["(+) Amortization of Content Assets"] + [fm(ws_cf.cell(7, c).value) for c in c_main],
        ["(-) Cash Additions to Content Assets"] + [fm(ws_cf.cell(8, c).value) for c in c_main],
        ["(+/-) Change in Content Liabilities"] + [fm(ws_cf.cell(9, c).value) for c in c_main],
        ["(+) PP&E D&A & SBC & Other Non-Cash"] + [fm(float(ws_cf.cell(10, c).value) + float(ws_cf.cell(11, c).value) + float(ws_cf.cell(12, c).value)) for c in c_main],
        ["(+/-) Change in Non-Content NWC"] + [fm(ws_cf.cell(13, c).value) for c in c_main],
        ["Cash Flow from Operations (CFO)"] + [fm(ws_cf.cell(14, c).value) for c in c_main],
        ["(-) Capital Expenditures (PP&E)"] + [fm(ws_cf.cell(18, c).value) for c in c_main],
        ["(-) Acquisitions & Other Investing"] + [fm(float(ws_cf.cell(19, c).value) + float(ws_cf.cell(20, c).value)) for c in c_main],
        ["(-) Common Stock Repurchases"] + [fm(ws_cf.cell(25, c).value) for c in c_main],
        ["Non-GAAP Free Cash Flow (CFO - CapEx)"] + [fm(ws_cf.cell(34, c).value) for c in c_main],
        ["Core FCF (Excl. WBD Fee After-Tax)"] + [fm(ws_cf.cell(36, c).value) for c in c_main],
        ["  Cash Content Spend / Amort. Ratio"] + [fx(ws_cf.cell(37, c).value, 2) for c in c_main],
        ["  Net Content Cash Reinvestment ($M)"] + [fm(ws_cf.cell(38, c).value) for c in c_main],
    ]
    add_styled_table(
        doc,
        headers=["Cash Flow & Content Bridge ($M)"] + hdr_yrs,
        rows=cf_rows,
        col_widths=[1.86] + [0.63] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={6, 10, 11},
        highlight_rows={10, 11},
        italic_rows={12, 13},
        font_size=7.2,
        caption="Table 4: Consolidated Cash Flow Statement & Explicit Content Spend Reconciliation (FY2023A–FY2031E)",
        source_note="Source: Netflix FY2023–FY2025 10-K, Q3 2026 10-Q, internal Base Case model (Cash Flow Statement tab) [ASSUMPTION]. FY26E CapEx includes ~$380M Radford Studio purchase; Acquisitions includes $586M InterPositive.",
    )

    figs.embed(doc, "chart_12_content_spend_vs_amortization.png", "Cash Additions to Content Assets vs. Content Amortization & Spend Ratio (FY2022A–FY2031E)", "Netflix FY2022–FY2025 Form 10-K, Q3 2026 Shareholder Letter (~1.1x target), internal Base Case model [ASSUMPTION].", width_in=5.65)
    figs.embed(doc, "chart_13_fcf_and_buybacks.png", "Core Free Cash Flow, Share Repurchases & Diluted Share Count Reduction (FY2022A–FY2031E)", "Netflix Form 10-K / Q3 2026 Form 10-Q & internal Base Case model [ASSUMPTION].", width_in=5.65)

    # 3.4 Balance Sheet & Credit Profile
    add_section_h2(doc, "3.4 Balance Sheet Strength, Credit Ratings & Debt Maturity Profile")
    add_body_p(
        doc,
        "Netflix maintains an investment-grade balance sheet rated **A (Stable)** by S&P Global (affirmed July 20, 2026) and **A3 (Stable)** by Moody's. As of September 30, 2026, Cash & Short-Term Investments stood at **$8.22B** against **$15.13B** in carrying gross financial debt (excluding ~$2.5B of ASC 842 operating lease liabilities, whose rent is expensed in operating cash flows), yielding conservative **0.95x Gross Debt / Operating EBITDA** and **0.43x Net Debt / Operating EBITDA**. Management maintains a ~$15B gross debt target via well-laddered fixed-rate senior unsecured notes (~4.72% weighted average coupon) maturing through 2054, backed by a $3.0B undrawn revolving credit facility."
    )

    bs_rows = [
        ["Cash & Short-Term Investments"] + [fm(ws_bs.cell(41, c).value) for c in c_main],
        ["Total Current Assets"] + [fm(ws_bs.cell(9, c).value) for c in c_main],
        ["Content Assets, Net"] + [fm(ws_bs.cell(10, c).value) for c in c_main],
        ["Property & Equipment, Net"] + [fm(ws_bs.cell(11, c).value) for c in c_main],
        ["Total Assets"] + [fm(ws_bs.cell(13, c).value) for c in c_main],
        ["Total Current Liabilities"] + [fm(ws_bs.cell(25, c).value) for c in c_main],
        ["Total Gross Financial Debt (ST + LT)"] + [fm(ws_bs.cell(42, c).value) for c in c_main],
        ["Total Liabilities"] + [fm(ws_bs.cell(29, c).value) for c in c_main],
        ["Total Stockholders' Equity"] + [fm(ws_bs.cell(35, c).value) for c in c_main],
        ["Balance Sheet Check (A - L&E)"] + [fm(ws_bs.cell(38, c).value) for c in c_main],
        ["Net Financial Debt / (Net Cash)"] + [fm(ws_bs.cell(43, c).value) for c in c_main],
        ["Net Debt / Operating EBITDA"] + [fx(ws_bs.cell(45, c).value, 2) for c in c_main],
    ]
    add_styled_table(
        doc,
        headers=["Balance Sheet & Leverage ($M)"] + hdr_yrs,
        rows=bs_rows,
        col_widths=[1.86] + [0.63] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={4, 7, 8, 9},
        highlight_rows={4, 8},
        italic_rows={10, 11},
        font_size=7.2,
        caption="Table 5: Consolidated Balance Sheet Summary & Leverage Metrics (FY2023A–FY2031E; Balance Check = $0 Every Period)",
        source_note="Source: Netflix FY2023–FY2025 10-K, Q3 2026 10-Q, internal Base Case model (Balance Sheet tab) [ASSUMPTION].",
    )

    figs.embed(doc, "chart_26_debt_maturity_profile.png", "Netflix Senior Unsecured Notes Maturity Profile ($15.34B Principal; S&P A / Moody's A3)", "Netflix Q3 2026 Form 10-Q Note 6 (filed Oct 21, 2026); S&P Global Ratings (Jul 20, 2026).", width_in=5.65)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & 12-MONTH TARGET PRICE
    # =========================================================================
    add_section_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", page_break=True)

    add_body_p(
        doc,
        "We triangulate Netflix's 12-month intrinsic and relative equity value across four active methodologies — **DCF Perpetuity Growth (30%)**, **DCF Exit Multiple (30%)**, **Trading Comps FY2027E EV/EBITDA (20%)**, and **Trading Comps FY2027E P/E (20%)** — cross-checked against Precedent Media/CTV M&A transactions (0% weight) and Netflix's 52-week trading range. Blending these four pillars yields an unrounded value of **$73.90/share**, which we round to a **12-month Target Price of $74.00 (+21.5% upside vs. $60.93 -> BUY)**."
    )

    # Multi-Methodology Reconciliation Table (live from Valuation Summary)
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fp(ws_val.cell(r, 5).value, 0),
            fm(ws_val.cell(r, 2).value, 2),
            fm(ws_val.cell(r, 3).value, 2),
            fm(ws_val.cell(r, 4).value, 2),
            fm(ws_val.cell(r, 6).value, 2),
            f"{float(ws_val.cell(r, 7).value)*100:+.1f}%",
        ])
    add_styled_table(
        doc,
        headers=["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Wtd. Base", "vs. $60.93"],
        rows=val_rows,
        col_widths=[2.45, 0.55, 0.78, 0.78, 0.78, 0.78, 0.78],
        right_align_cols={1, 2, 3, 4, 5, 6},
        bold_rows={0, 1, 2, 3, 6},
        highlight_rows={6},
        italic_rows={4, 5},
        font_size=7.7,
        caption="Table 6: Multi-Methodology Valuation Reconciliation & Blended 12-Month Target Price ($74.00 Rounded)",
        source_note="Source: Internal draft financial model (Valuation Summary tab), SEC filings, S&P Global Market Intelligence (Nov 28, 2026) [ASSUMPTION].",
    )

    figs.embed(doc, "chart_32_valuation_football_field.png", "Netflix (NFLX) Valuation Football Field Across DCF, Trading Comps, Precedents & 52-Week Range", "Internal Valuation Summary tab; Current Price $60.93 (Nov 27, 2026) vs. $74.00 12M Target.", width_in=5.85)

    # 4.1 WACC Build
    add_section_h2(doc, "4.1 Weighted Average Cost of Capital (Gross-Capitalization Build)")
    add_body_p(
        doc,
        "We construct WACC strictly on a **3-tranche gross-capitalization basis (E + D + P)** to prevent net-debt distortion. Anchored on the **4.94% 10-year U.S. Treasury yield** (Nov 27, 2026), a **Blume-adjusted equity beta of 1.41** (smoothing S&P Global's 1.61 raw 5Y monthly beta toward 1.00), and a **4.50% implied US ERP**, Netflix's CAPM Cost of Equity equals **11.27%**. Pairing an A/A3 marginal pre-tax cost of debt of **5.75%** (4.54% after-tax at the 21% federal statutory rate) across gross weights of **94.37% equity / 5.63% debt / 0.00% preferred** produces a conservative **WACC of 10.89%**."
    )

    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury Yield, Nov 27, 2026)", fp(ws_wacc["C6"].value, 2), "U.S. Treasury / FRED / Trading Economics"],
        ["Raw 5Y Monthly Beta -> Blume-Adjusted Equity Beta", f"{float(ws_wacc['C7'].value):.2f} -> {float(ws_wacc['C8'].value):.2f}", "S&P Global (1.61 raw); Blume 2/3*raw + 1/3*1.0 [ASSUMPTION]"],
        ["Implied US Equity Risk Premium (ERP)", fp(ws_wacc["C9"].value, 2), "Damodaran Implied US ERP [ASSUMPTION]"],
        ["Cost of Equity (CAPM: Rf + Beta_adj * ERP)", fp(ke_val, 2), "4.94% + 1.41 * 4.50%"],
        ["Pre-Tax Marginal Cost of Debt (Rf + 81bps IG Spread)", fp(ws_wacc["C15"].value, 2), "S&P A / Moody's A3; cross-checked vs. Jul '26 5.25% notes"],
        ["After-Tax Cost of Debt (at 21.0% Statutory Tax Rate)", fp(kd_at, 2), "5.75% * (1 - 21.0%); Preferred Stock = 0.00%"],
        ["Gross Capitalization Weights (E / D / P)", f"{fp(ws_wacc['C25'].value, 2)} / {fp(ws_wacc['C26'].value, 2)} / 0.00%", f"Diluted Mkt Cap ${mkt_cap:,.0f}M; Gross Fin. Debt ${gross_debt:,.0f}M"],
        ["Weighted Average Cost of Capital (WACC)", fp(wacc_val, 2), "Strict 3-tranche gross weights (Sum check = 100.00%)"],
    ]
    add_styled_table(
        doc,
        headers=["WACC Component", "Value", "Source / Institutional Basis"],
        rows=wacc_rows,
        col_widths=[2.70, 1.25, 2.95],
        right_align_cols={1},
        bold_rows={3, 5, 7},
        highlight_rows={7},
        font_size=7.9,
        caption="Table 7: Gross-Capitalization WACC Build (WACC = 10.89%)",
        source_note="Source: Internal draft financial model (WACC tab), Q3 2026 Form 10-Q, FRED & S&P Global (Nov 27–28, 2026).",
    )

    # 4.2 DCF Analysis & Explicit UFCF Schedule
    add_section_h2(doc, "4.2 Discounted Cash Flow (DCF) Model & Content Cash-Flow Rigor")
    add_body_p(
        doc,
        "Because 11 months of FY2026 have elapsed and FY2026 cash flows contain the one-time $2.80B WBD termination fee, we roll our 5-year explicit DCF forecast forward to **FY2027E–FY2031E**, discounted using **mid-year cash-flow convention (t - 0.5)** from our September 30, 2026 balance-sheet anchor. Crucially, our UFCF explicitly retains SBC as a real operating cost inside GAAP EBIT and **deducts full Cash Additions to Content Assets net of Content Amortization and Content Liability changes** ($0.6B–$1.2B/yr of net cash reinvestment). Under Perpetuity Growth (`g = 3.00%`, mid-year TV discounted at `(1+WACC)^4.5`), implied equity value equals **$62.37/share**; under our Exit Multiple cross-check (`16.0x` FY2031E Operating EBITDA, EOY TV discounted at `(1+WACC)^5.0`), implied value equals **$85.36/share** — an average intrinsic DCF anchor of **$73.87/share**."
    )

    dcf_cols = [3, 4, 5, 6, 7]  # FY27E..FY31E in DCF tab
    ufcf_rows = [
        ["Total Revenue"] + [fm(ws_dcf.cell(23, c).value) for c in dcf_cols],
        ["Operating Income (GAAP EBIT, incl. SBC)"] + [fm(ws_dcf.cell(25, c).value) for c in dcf_cols],
        ["(-) Cash Taxes on EBIT (16.5% Rate)"] + [fm(ws_dcf.cell(28, c).value) for c in dcf_cols],
        ["Net Operating Profit After Tax (NOPAT)"] + [fm(ws_dcf.cell(29, c).value) for c in dcf_cols],
        ["(+) PP&E & Intangibles D&A"] + [fm(ws_dcf.cell(30, c).value) for c in dcf_cols],
        ["(+) Amortization of Content Assets"] + [fm(ws_dcf.cell(31, c).value) for c in dcf_cols],
        ["(-) Cash Additions to Content Assets"] + [fm(ws_dcf.cell(32, c).value) for c in dcf_cols],
        ["(+/-) Change in Content Liabilities"] + [fm(ws_dcf.cell(33, c).value) for c in dcf_cols],
        ["(-) Capital Expenditures (PP&E)"] + [fm(ws_dcf.cell(34, c).value) for c in dcf_cols],
        ["(+/-) Change in Non-Content NWC"] + [fm(ws_dcf.cell(35, c).value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fm(ws_dcf.cell(36, c).value) for c in dcf_cols],
        ["  UFCF Margin (% of Revenue)"] + [fp(ws_dcf.cell(37, c).value) for c in dcf_cols],
        ["  Mid-Year Discount Factor (WACC 10.89%)"] + [f"{float(ws_dcf.cell(40, c).value):.4f}" for c in dcf_cols],
        ["Present Value of Explicit UFCF"] + [fm(ws_dcf.cell(41, c).value) for c in dcf_cols],
    ]
    add_styled_table(
        doc,
        headers=["Base Case Explicit UFCF ($M)"] + ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"],
        rows=ufcf_rows,
        col_widths=[2.65, 0.85, 0.85, 0.85, 0.85, 0.85],
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={1, 3, 10, 13},
        highlight_rows={10, 13},
        italic_rows={11, 12},
        font_size=7.6,
        caption="Table 8: 5-Year Forward Explicit UFCF Schedule with Full Cash Content Reinvestment (FY2027E–FY2031E)",
        source_note="Source: Internal draft financial model (DCF tab, Rows 23–41) [ASSUMPTION]. Sum of PV of Explicit UFCFs = $71,996M.",
    )

    bridge_rows = [
        ["Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", fm(ws_dcf["C47"].value), fm(ws_dcf["D47"].value), "Mid-year discounting (t = 0.5 to 4.5)"],
        ["Terminal Parameter (g / Exit EV/EBITDA)", fp(ws_dcf["C45"].value, 2), fx(ws_dcf["D46"].value, 1), "g = 3.00% (<=3.5% cap); 16.0x vs. 16.4x platform peers"],
        ["Undiscounted Terminal Value", fm(ws_dcf["C48"].value), fm(ws_dcf["D48"].value), "PGR mid-year vs. EOY exit multiple"],
        ["Present Value of Terminal Value", fm(ws_dcf["C50"].value), fm(ws_dcf["D50"].value), f"DF: {float(ws_dcf['C49'].value):.4f} (4.5y) vs. {float(ws_dcf['D49'].value):.4f} (5.0y)"],
        ["Implied Enterprise Value (EV)", fm(ws_dcf["C51"].value), fm(ws_dcf["D51"].value), f"TV % of EV: {fp(tv_pct)} (PGR) / {fp(ws_dcf['D52'].value)} (Mult)"],
        ["Less: Total Gross Financial Debt (9/30/26)", fm(ws_dcf["C53"].value), fm(ws_dcf["D53"].value), "Excl. ~$2.5B ASC 842 leases (rent expensed in UFCF)"],
        ["Plus: Cash & Short-Term Investments (9/30/26)", fm(ws_dcf["C56"].value), fm(ws_dcf["D56"].value), "$8,194M Cash + $29M ST Inv.; $0 Pref / $0 NCI"],
        ["Implied Equity Value", fm(ws_dcf["C58"].value), fm(ws_dcf["D58"].value), f"Divided by {dil_sh:,.1f}M TSM Diluted Shares"],
        ["Implied Value per Diluted Share ($/sh)", fm(dcf_pgr, 2), fm(dcf_mult, 2), f"Average DCF Value = ${(dcf_pgr+dcf_mult)/2:.2f}/sh (+{((dcf_pgr+dcf_mult)/2/cur_px-1)*100:.1f}%)"],
        ["Implied Exit EV / FY2031E Operating EBITDA", fx(ws_dcf["C62"].value), fx(ws_dcf["D62"].value), "PGR implies steep compression to 10.2x legacy media"],
    ]
    add_styled_table(
        doc,
        headers=["DCF Bridge Component ($M, ex. per share)", "Perpetuity (30%)", "Exit Mult. (30%)", "Convention & Cross-Check Notes"],
        rows=bridge_rows,
        col_widths=[2.35, 1.05, 1.05, 2.45],
        right_align_cols={1, 2},
        bold_rows={4, 7, 8},
        highlight_rows={8},
        italic_rows={9},
        font_size=7.5,
        caption="Table 9: DCF Enterprise-to-Equity Valuation Bridge (Perpetuity Growth vs. Exit Multiple)",
        source_note="Source: Internal draft financial model (DCF tab, Rows 44–64) & Q3 2026 Form 10-Q.",
    )

    add_callout_box(
        doc,
        "Mandatory Terminal Value Diagnostic Disclosure (73.0% of EV)",
        f"Under our primary Perpetuity Growth DCF, Present Value of Terminal Value equals {tv_pct*100:.1f}% of Enterprise Value — slightly above the 50%–70% mature-company diagnostic benchmark flagged by validate_dcf.py (1 warning, 0 errors). Rather than tuning WACC or terminal growth to silence the diagnostic, we retain our fundamental 10.89% WACC and 3.00% terminal growth rate. The 73.0% proportion reflects Netflix's ~14% explicit UFCF CAGR as advertising scales and content cash intensity moderates from 1.08x to 1.04x. Because 10.89% WACC compresses Perpetuity Growth to an implied 10.2x FY31E Exit EBITDA ($62.37/sh), equal-weighting Perpetuity Growth (30%) and Exit Multiple ($85.36/sh at 16.0x, 30%) produces a balanced $73.87/sh intrinsic anchor.",
    )

    figs.embed(doc, "chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall (Primary Perpetuity Growth Method)", "Internal DCF tab & Q3 2026 Form 10-Q Balance Sheet (Sep 30, 2026).", width_in=5.65)

    # 5x5 Sensitivity Tables (pulled directly from DCF!B67:G72 and DCF!B76:G81)
    add_section_h2(doc, "4.3 DCF 5×5 Live-Formula Sensitivity Analysis")
    sens1_hdr = ["WACC \\ Terminal g"] + [fp(ws_dcf.cell(67, c).value, 2) for c in range(3, 8)]
    sens1_rows = []
    for r in range(68, 73):
        lbl = fp(ws_dcf.cell(r, 2).value, 2) + (" (Base)" if r == 70 else "")
        sens1_rows.append([lbl] + [fm(ws_dcf.cell(r, c).value, 2) for c in range(3, 8)])
    add_styled_table(
        doc,
        headers=sens1_hdr,
        rows=sens1_rows,
        col_widths=[1.65] + [1.05] * 5,
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={2},
        highlight_rows={2},
        font_size=7.9,
        caption="Table 10A: Perpetuity Growth 5×5 Sensitivity Matrix — WACC vs. Terminal Growth Rate (DCF!B67:G72)",
        source_note="Source: Internal draft financial model (DCF tab, live SUMPRODUCT formula grid; center cell $62.37 ties exactly to DCF!C60).",
    )

    sens2_hdr = ["WACC \\ Exit Multiple"] + [fx(ws_dcf.cell(76, c).value, 1) for c in range(3, 8)]
    sens2_rows = []
    for r in range(77, 82):
        lbl = fp(ws_dcf.cell(r, 2).value, 2) + (" (Base)" if r == 79 else "")
        sens2_rows.append([lbl] + [fm(ws_dcf.cell(r, c).value, 2) for c in range(3, 8)])
    add_styled_table(
        doc,
        headers=sens2_hdr,
        rows=sens2_rows,
        col_widths=[1.65] + [1.05] * 5,
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={2},
        highlight_rows={2},
        font_size=7.9,
        caption="Table 10B: Exit Multiple Cross-Check 5×5 Sensitivity Matrix — WACC vs. FY2031E Exit EV/EBITDA (DCF!B76:G81)",
        source_note="Source: Internal draft financial model (DCF tab, live SUMPRODUCT formula grid; center cell $85.36 ties exactly to DCF!D60).",
    )

    figs.embed(doc, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 5×5 Heatmap — Perpetuity Growth Method (WACC vs. Terminal Growth Rate)", "Internal DCF model (DCF!B67:G72); Center Cell = $62.37 at 10.89% WACC, 3.00% g [ASSUMPTION].", width_in=5.35)
    figs.embed(doc, "chart_33_dcf_exit_multiple_heatmap.png", "DCF Cross-Check 5×5 Sensitivity Heatmap — Exit Multiple Method (WACC vs. FY31E EV/EBITDA)", "Internal DCF model (DCF!B76:G81); Center Cell = $85.36 at 10.89% WACC, 16.0x Exit [ASSUMPTION].", width_in=5.35)

    # 4.4 Comparable Companies & Precedent M&A Cross-Check
    add_section_h2(doc, "4.4 Comparable Companies Analysis & Precedent M&A Cross-Check")
    add_body_p(
        doc,
        "We benchmark Netflix against **8 public streaming, media, and global digital-advertising platform peers** as of November 25–28, 2026 (`DIS`, `SPOT`, `GOOGL`, `AMZN`, `META`, `CMCSA`, `FOXA`, `SKYD`; note Roku was acquired by Fox Corp. and delisted November 6, 2026, so it is captured in Precedent M&A). Netflix's **32.1% LTM Operating EBITDA margin** (expanding to 34.0% in FY2027E) significantly exceeds the peer median (23.9%) and sits squarely beside top-quartile global digital platforms (`GOOGL`, `META`, `AMZN`, `SPOT`). Applying the peer **75th percentile EV/EBITDA (16.4x)** to Netflix's FY2027E Operating EBITDA ($19.28B) yields **$74.38/share**, while re-rating NFLX from **16.0x** merely to the **19.4x peer median Forward P/E** yields **$73.53/share**."
    )

    comp_rows = []
    for r in list(range(6, 19)) + [20]:
        name = str(ws_comp.cell(r, 1).value)
        tkr = ws_comp.cell(r, 2).value or ""
        px = fm(ws_comp.cell(r, 3).value, 2) if r < 14 or r == 20 else "—"
        mc = fm(ws_comp.cell(r, 4).value)
        ev_v = fm(ws_comp.cell(r, 6).value)
        rev_v = fm(ws_comp.cell(r, 7).value)
        mgn = fp(ws_comp.cell(r, 10).value)
        ev_r = fx(ws_comp.cell(r, 11).value)
        ev_nr = fx(ws_comp.cell(r, 12).value)
        ev_eb = fx(ws_comp.cell(r, 13).value)
        fpe = fx(ws_comp.cell(r, 14).value) if isinstance(ws_comp.cell(r, 14).value, (int, float)) else str(ws_comp.cell(r, 14).value or "NM")
        comp_rows.append([name, tkr, px, mc, ev_v, rev_v, mgn, ev_r, ev_nr, ev_eb, fpe])

    add_styled_table(
        doc,
        headers=["Company", "Ticker", "Price", "Mkt Cap", "EV ($M)", "LTM Rev", "EBITDA %", "EV/LTM R", "EV/NTM R", "EV/EBITDA", "Fwd P/E"],
        rows=comp_rows,
        col_widths=[1.42, 0.45, 0.55, 0.65, 0.65, 0.62, 0.54, 0.50, 0.50, 0.54, 0.48],
        right_align_cols={2, 3, 4, 5, 6, 7, 8, 9, 10},
        bold_rows={8, 9, 10, 11, 12, 13},
        highlight_rows={10, 13},
        font_size=6.8,
        caption="Table 11: Public Streaming, Media & Digital Platform Comparable Companies (As of Nov 25–28, 2026)",
        source_note="Source: S&P Global Market Intelligence / Stock Analysis (Nov 25–28, 2026); NFLX live-linked from model (Comparable Companies tab). SKYD Fwd P/E NM.",
    )

    # Precedent M&A Cross-Check Table
    prec_rows = []
    for r in range(30, 36):
        prec_rows.append([
            str(ws_comp.cell(r, 1).value or ""),
            str(ws_comp.cell(r, 2).value or ""),
            str(ws_comp.cell(r, 3).value or "—"),
            fm(ws_comp.cell(r, 4).value) if isinstance(ws_comp.cell(r, 4).value, (int, float)) else "—",
            fx(ws_comp.cell(r, 5).value) if (r < 35 and isinstance(ws_comp.cell(r, 5).value, (int, float))) else (fm(ws_comp.cell(r, 5).value, 2) if r == 35 else "—"),
            str(ws_comp.cell(r, 7).value or ""),
        ])
    add_styled_table(
        doc,
        headers=["Date", "Target", "Acquirer", "EV ($M)", "EV/EBITDA / $/sh", "Strategic Context"],
        rows=prec_rows,
        col_widths=[0.65, 1.35, 1.15, 0.72, 0.85, 2.18],
        right_align_cols={3, 4},
        bold_rows={4, 5},
        highlight_rows={5},
        font_size=7.2,
        caption="Table 12: Precedent Media & CTV M&A Transactions Cross-Check (0% Target Weight)",
        source_note="Source: Public filings & Stock Analysis (Nov 2026). Precedent median 17.8x LTM EBITDA implies $66.62/sh (0% weight; NFLX is not a takeover target).",
    )

    figs.embed(doc, "chart_30_comps_margin_vs_multiple.png", "Peer Benchmarking: LTM Operating EBITDA Margin vs. EV / Operating EBITDA Multiple", "S&P Global Market Intelligence / Stock Analysis (Nov 25–28, 2026); Comparable Companies tab.", width_in=5.65)
    figs.embed(doc, "chart_31_peer_valuation_multiples.png", "Forward P/E Comparison Across Streaming & Digital Platform Peers (NFLX 17% Discount)", "S&P Global Market Intelligence (Nov 25–28, 2026); NFLX FY27E P/E from Base Case model.", width_in=5.65)

    # =========================================================================
    # APPENDIX A: EXTENDED 10-YEAR FINANCIAL MODEL SCHEDULES (FY2022A–FY2031E)
    # =========================================================================
    add_section_h1(doc, "APPENDIX A: EXTENDED HISTORICAL & PROJECTED FINANCIAL STATEMENTS", page_break=True)
    add_body_p(
        doc,
        "The summary tables below present the full 10-year annual series (`FY2022A–FY2031E`) plus `LTM Q3'26A` extracted directly from the audited, LibreOffice-recalculated Excel workbook (`NFLX_Financial_Model_2026-11-28.xlsx`). Full formula-linked schedules (including quarterly details, working capital, debt rollforward, and dynamic `Scenarios!C4` case switching) reside in the companion `.xlsx` file."
    )

    # Split 10 annual periods cleanly into Historical/LTM (FY22A–LTM Q3'26A) + Forecast (FY26E–FY31E)
    c_hist = [3, 4, 5, 6, 7]
    c_proj = [8, 9, 10, 11, 12, 13]
    hdr_hist = [str(ws_is.cell(5, c).value) for c in c_hist]
    hdr_proj = [str(ws_is.cell(5, c).value) for c in c_proj]

    app_metrics = [
        ("Total Revenues ($M)", ws_is, 6, "m"),
        ("  YoY Revenue Growth %", ws_is, 7, "p"),
        ("Amortization of Content Assets ($M)", ws_is, 8, "m"),
        ("Gross Profit ($M)", ws_is, 11, "m"),
        ("  Gross Margin %", ws_is, 12, "p"),
        ("Operating Income (GAAP EBIT, $M)", ws_is, 17, "m"),
        ("  GAAP EBIT Margin %", ws_is, 18, "p"),
        ("Operating EBITDA ($M)", ws_is, 34, "m"),
        ("GAAP Net Income ($M)", ws_is, 24, "m"),
        ("GAAP Diluted EPS ($)", ws_is, 29, "m2"),
        ("Core Diluted EPS (Excl. WBD Fee, $)", ws_is, 38, "m2"),
        ("Cash Flow from Operations (CFO, $M)", ws_cf, 14, "m"),
        ("Cash Additions to Content Assets ($M)", ws_cf, 8, "m"),
        ("Capital Expenditures (PP&E, $M)", ws_cf, 18, "m"),
        ("Non-GAAP Free Cash Flow ($M)", ws_cf, 34, "m"),
        ("Core Free Cash Flow ($M)", ws_cf, 36, "m"),
        ("Common Stock Repurchases ($M)", ws_cf, 25, "m"),
        ("Cash & ST Investments ($M)", ws_bs, 41, "m"),
        ("Content Assets, Net ($M)", ws_bs, 10, "m"),
        ("Total Gross Financial Debt ($M)", ws_bs, 42, "m"),
        ("Total Stockholders' Equity ($M)", ws_bs, 35, "m"),
        ("Balance Sheet Check (Must = $0)", ws_bs, 38, "m"),
    ]

    def fmt_app(val: Any, kind: str) -> str:
        if kind == "m":
            return fm(val, 0)
        if kind == "m2":
            return fm(val, 2)
        if kind == "p":
            return fp(val, 1)
        return str(val)

    hist_rows = [[lbl] + [fmt_app(ws.cell(r, c).value, k) for c in c_hist] for lbl, ws, r, k in app_metrics]
    add_styled_table(
        doc,
        headers=["Financial Metric (Historical & LTM)"] + hdr_hist,
        rows=hist_rows,
        col_widths=[2.65] + [0.85] * 5,
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={0, 5, 8, 9, 11, 14, 15, 20, 21},
        highlight_rows={5, 15, 21},
        italic_rows={1, 4, 6},
        font_size=7.3,
        caption="Table A-1: Audited Historical Financial Summary (FY2022A – LTM Q3 2026A)",
        source_note="Source: Netflix FY2022–FY2025 Form 10-K & Q3 2026 Form 10-Q (SEC EDGAR CIK 0001065280). All per-share figures 10-for-1 split-adjusted.",
    )

    proj_rows = [[lbl] + [fmt_app(ws.cell(r, c).value, k) for c in c_proj] for lbl, ws, r, k in app_metrics]
    add_styled_table(
        doc,
        headers=["Financial Metric (Base Case Forecast)"] + hdr_proj,
        rows=proj_rows,
        col_widths=[2.40] + [0.75] * 6,
        right_align_cols={1, 2, 3, 4, 5, 6},
        bold_rows={0, 5, 8, 9, 11, 14, 15, 20, 21},
        highlight_rows={5, 15, 21},
        italic_rows={1, 4, 6},
        font_size=7.2,
        caption="Table A-2: Base Case Projected Financial Summary (FY2026E – FY2031E) [ASSUMPTION]",
        source_note="Source: Internal draft financial model (NFLX_Financial_Model_2026-11-28.xlsx, Base Case = 2). Balance Sheet check = $0 in every period.",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (WITH CLICKABLE HYPERLINKS)
    # =========================================================================
    add_section_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES", page_break=True)
    if 10 in sections:
        _, ref_lines = sections[10]
        render_md_lines(doc, ref_lines)

    # =========================================================================
    # APPENDIX C: IMPORTANT DISCLOSURES & ANALYST REVIEW SIGN-OFF
    # =========================================================================
    add_section_h1(doc, "APPENDIX C: IMPORTANT DISCLOSURES, METHODOLOGY & REVIEW SIGN-OFF", page_break=False)

    disclosures = [
        "**Draft Research Status (Not Investment Advice):** This report is staged strictly as an internal draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) for human analyst review and verification. It does not constitute investment advice, a solicitation, an offer, or a personal recommendation to buy, sell, or hold any security. Past performance is not indicative of future results.",
        "**Standardized Rating Scale:** Ratings across this research platform are defined quantitatively based on implied 12-month total return to Target Price: **BUY** (>= +15.0% implied return), **HOLD** (-10.0% to +15.0% implied return), and **SELL** (<= -10.0% implied return). At $74.00 Target Price vs. $60.93 closing price on November 27, 2026 (+21.5% implied return), Netflix is rated **BUY**.",
        "**10-for-1 Stock Split Consistency:** On October 30, 2025, Netflix announced a 10-for-1 forward stock split effective November 17, 2025 (Form 8-K). All historical and projected share counts, EPS figures, option exercise prices, and trading prices throughout this report and companion Excel model are presented on a 100% split-adjusted basis.",
        "**GAAP vs. Non-GAAP Accounting Policy:** All Income Statement figures follow US GAAP unless explicitly labeled Non-GAAP. Stock-Based Compensation (~1.1% of revenue) is retained as a real operating expense in GAAP EBIT, GAAP Net Income, and DCF Unlevered Free Cash Flow (never added back). Operating EBITDA adds back only PP&E/intangibles D&A (excluding Content Amortization), and Free Cash Flow / UFCF explicitly deduct full Cash Additions to Content Assets net of Content Amortization and Content Liability changes. Core Net Income, Core EPS, and Core FCF explicitly isolate and exclude the non-recurring FY2026 $2.80B pre-tax ($2.21B after-tax) Warner Bros. Discovery termination fee.",
        "**Data Verification & Assumption Tagging:** All historical data is verified against primary SEC EDGAR filings (CIK `0001065280`) and S&P Global Market Intelligence market feeds as of November 27–28, 2026. All forward projections, scenario parameters, WACC inputs, and TAM penetration estimates represent internal draft analyst assumptions tagged `[ASSUMPTION]`.",
    ]
    for d in disclosures:
        add_bullet_p(doc, d, bullet_char="▪", font_size=8.8, space_after=4.0)

    # Review Sign-Off Box
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory / Research Director Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Completion Timestamp", "November 28, 2026"],
        ["Companion Model Audit Status", "PASS — recalc_xlsx.py (1,368 formulas, 0 errors, 0 uncached) & validate_dcf.py (PASS, 0 errors, 1 TV% disclosure)"],
    ]
    add_styled_table(
        doc,
        headers=["Sign-Off Field", "Status / Details"],
        rows=sign_rows,
        col_widths=[2.35, 4.55],
        right_align_cols=set(),
        bold_rows={0, 1},
        font_size=8.4,
        caption="Internal Review & Quality Assurance Sign-Off",
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Successfully built {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB) with {figs.n} sequential figures.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage Report Draft (.docx)
for The Cigna Group (NYSE: CI | SEC CIK: 0001739940).
Report Date: 2026-11-30 | Market Data Anchor: 2026-11-27 Close ($272.12).

Reads live cached values directly from the LibreOffice-recalculated
CI_Financial_Model_2026-11-30.xlsx, converts Task 1 & Task 3 markdown cleanly to
native Word styles (zero raw markdown tokens), embeds all 22 300-DPI charts at
<= 5.95" width with sequential Figure 1-22 captions and dated source lines, and
includes clickable SEC EDGAR hyperlinks and mandatory Disclosures & Disclaimers.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CI_DIR = REPO_ROOT / "research" / "companies" / "CI"
MODEL_PATH = CI_DIR / "models" / "CI_Financial_Model_2026-11-30.xlsx"
RES_MD = CI_DIR / "reports" / "CI_Research_Document_2026-11-30.md"
VAL_MD = CI_DIR / "reports" / "CI_Valuation_Analysis_2026-11-30.md"
THESIS_MD = CI_DIR / "thesis.md"
CHARTS_DIR = CI_DIR / "reports" / "charts"
DOCX_OUT = CI_DIR / "reports" / "CI_Initiation_Report_2026-11-30.docx"

# Institutional Palette
NAVY_HEX = "1F4E79"
DARK_NAVY_HEX = "153754"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
GREY_HEX = "F2F2F2"
DRAFT_BG_HEX = "FCE4D6"
BUY_BG_HEX = "E2EFDA"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x38)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# Formatting & XML Helpers
# ---------------------------------------------------------------------------

def fmt_num(v: Any, decimals: int = 0, prefix: str = "", suffix: str = "") -> str:
    if v is None or v == "" or v == "N/D":
        return "N/D" if v == "N/D" else "—"
    if isinstance(v, str):
        return v
    n = float(v)
    if abs(n) < 1e-9:
        n = 0.0
    if n < 0:
        core = f"{abs(n):,.{decimals}f}"
        return f"({prefix}{core}{suffix})"
    core = f"{n:,.{decimals}f}"
    return f"{prefix}{core}{suffix}"


def fmt_pct(v: Any, decimals: int = 1, signed: bool = False) -> str:
    if v is None or v == "" or v == "N/D":
        return "—"
    if isinstance(v, str):
        return v
    n = float(v) * 100.0
    if signed:
        return f"{n:+.{decimals}f}%"
    return f"{n:.{decimals}f}%"


def fmt_mult(v: Any, decimals: int = 1) -> str:
    if v is None or v == "" or v == "N/D":
        return "—"
    if isinstance(v, str):
        return v
    return f"{float(v):.{decimals}f}x"


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        val, sz, color = spec
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_table_borders(table, border_color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_table_no_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def apply_fixed_column_widths(table, col_widths_in: list[float]) -> None:
    """Enforce exact column widths in both Word and LibreOffice via tblW, tblLayout=fixed, tblGrid, and tcW."""
    twips = [int(round(w * 1440)) for w in col_widths_in]
    total_w = sum(twips)
    tbl = table._tbl
    tblPr = tbl.tblPr
    for tag in ("w:tblW", "w:tblLayout"):
        existing = tblPr.find(qn(tag))
        if existing is not None:
            tblPr.remove(existing)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_w))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblGrid = tbl.find(qn("w:tblGrid"))
    if tblGrid is not None:
        tbl.remove(tblGrid)
    new_grid = OxmlElement("w:tblGrid")
    for w in twips:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        new_grid.append(gc)
    tblPr.addnext(new_grid)

    for row in table.rows:
        for idx, w in enumerate(twips):
            if idx >= len(row.cells):
                break
            tcPr = row.cells[idx]._tc.get_or_add_tcPr()
            existing_tcW = tcPr.find(qn("w:tcW"))
            if existing_tcW is not None:
                tcPr.remove(existing_tcW)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(w))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 8.5) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def strip_md_inline(text: str) -> str:
    """Strip any stray markdown symbols from table cell strings."""
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1", text)
    text = text.replace("`", "")
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    text = re.sub(r"\*([^*]+)\*", r"\1", text)
    return text.strip()


def add_formatted_runs(
    p, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_bold: bool = False
) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into native Word runs."""
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1", text)
    text = text.replace("`", "")
    # Handle bold+italic ***text***, **bold**, and *italic*
    token_re = re.compile(r"(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = token_re.split(text)
    for part in parts:
        if not part:
            continue
        bold = base_bold
        italic = False
        clean = part
        if part.startswith("***") and part.endswith("***") and len(part) > 6:
            bold = True
            italic = True
            clean = part[3:-3]
        elif part.startswith("**") and part.endswith("**") and len(part) > 4:
            bold = True
            clean = part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            italic = True
            clean = part[1:-1]
        # Strip any leftover solitary * or # artifacts
        clean = clean.replace("**", "")
        r = p.add_run(clean)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = bold
        r.italic = italic


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.keep_with_next = True
    clean_text = strip_md_inline(text)
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(clean_text)
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>'
        )
        pPr.append(pBdr)
    elif level == 2:
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(clean_text)
        r.font.name = "Calibri"
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(clean_text)
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_p(
    doc: Document, text: str, space_after: float = 4.5, size: float = 9.5, italic: bool = False
) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if italic:
        r = p.add_run(strip_md_inline(text))
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.italic = True
        r.font.color.rgb = MUTED_RGB
    else:
        add_formatted_runs(p, text, base_size=size)


def add_bullet_p(
    doc: Document,
    text: str,
    bullet: str = "• ",
    size: float = 9.2,
    space_after: float = 3.0,
    left_indent_in: float = 0.22,
) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(left_indent_in)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_callout_box(doc: Document, title: str, body: str, fill_hex: str = SUBHDR_HEX) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.0)
    shade_cell(cell, fill_hex)
    set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
    set_cell_borders(
        cell,
        left=("single", 18, NAVY_HEX),
        top=("single", 4, "BFBFBF"),
        bottom=("single", 4, "BFBFBF"),
        right=("single", 4, "BFBFBF"),
    )
    set_row_cant_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.font.bold = True
    rt.font.color.rgb = NAVY_RGB
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.10
    add_formatted_runs(p2, body, base_size=9.0)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_chart(
    doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95
) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    p_src = doc.add_paragraph()
    p_src.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    subhdr_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
    pad_v: int = 35,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    subhdr_rows = subhdr_rows or set()

    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.bold = True
        rc.font.color.rgb = NAVY_RGB

    ncols = len(headers)
    table = doc.add_table(rows=1 + len(rows), cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    if col_widths is None:
        first_w = 2.2 if ncols >= 6 else 2.6
        rem_w = (7.0 - first_w) / max(ncols - 1, 1)
        col_widths = [first_w] + [rem_w] * (ncols - 1)
    apply_fixed_column_widths(table, col_widths)

    # Header row
    hdr_row = table.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        cell.width = Inches(col_widths[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v + 10, bottom=pad_v + 10, left=50, right=50)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_inline(h_text))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for r_idx, row_vals in enumerate(rows):
        row = table.rows[r_idx + 1]
        set_row_cant_split(row)
        is_hl = r_idx in highlight_rows
        is_sub = r_idx in subhdr_rows
        is_bold = r_idx in bold_rows or is_hl or is_sub
        fill = TOTAL_HEX if is_hl else (SUBHDR_HEX if is_sub else (ZEBRA_HEX if r_idx % 2 == 1 else None))
        for c_idx in range(ncols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.width = Inches(col_widths[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if fill:
                shade_cell(cell, fill)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=50, right=50)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(strip_md_inline(str(val)))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.color.rgb = NAVY_RGB if (is_hl or is_sub) else DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(1.5)
        ps.paragraph_format.space_after = Pt(5.5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = MUTED_RGB


# ---------------------------------------------------------------------------
# Markdown Section Parser (clean verbatim prose + inline tables)
# ---------------------------------------------------------------------------

def extract_md_sections(md_text: str) -> dict[str, str]:
    """Split a markdown document by level-2 headings (## Title) into an ordered dict."""
    sections: dict[str, str] = {}
    current_key = "_preamble"
    buf: list[str] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            sections[current_key] = "\n".join(buf).strip()
            current_key = line[3:].strip()
            buf = []
        else:
            buf.append(line)
    sections[current_key] = "\n".join(buf).strip()
    return sections


def render_markdown_block(doc: Document, md_block: str, heading_offset: int = 0) -> None:
    """Render a markdown block cleanly to native python-docx paragraphs, bullets, headings, and tables."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        raw = lines[i]
        s = raw.strip()
        if not s or s == "---":
            i += 1
            continue

        # Sub-headings
        if s.startswith("### "):
            add_heading(doc, s[4:].strip(), level=min(3, 3 + heading_offset))
            i += 1
            continue
        if s.startswith("#### "):
            add_heading(doc, s[5:].strip(), level=3)
            i += 1
            continue

        # Markdown table
        if s.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            header_cells = [c.strip() for c in s.strip("|").split("|")]
            i += 2
            table_rows: list[list[str]] = []
            bold_idx: set[int] = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if raw_cells and raw_cells[0].startswith("**"):
                    bold_idx.add(len(table_rows))
                table_rows.append([strip_md_inline(c) for c in raw_cells])
                i += 1
            # Check for italic source note immediately following table
            src_note = None
            if i < len(lines) and lines[i].strip() == "":
                i += 1
            if i < len(lines) and lines[i].strip().startswith("*") and "Source" in lines[i]:
                src_note = strip_md_inline(lines[i].strip()).replace("Sources: ", "").replace("Source: ", "")
                i += 1
            ncols = len(header_cells)
            # Determine sensible column widths
            if ncols == 6 and "Ticker" in header_cells[0]:
                widths = [1.25, 1.35, 0.72, 0.85, 1.33, 1.50]
                right_from = 2
            elif ncols == 6:
                widths = [2.40, 0.92, 0.92, 0.92, 0.92, 0.92]
                right_from = 1
            else:
                widths = None
                right_from = 1
            add_styled_table(
                doc,
                header_cells,
                table_rows,
                col_widths=widths,
                right_align_from=right_from,
                bold_rows=bold_idx,
                font_size=7.9,
                source=src_note,
            )
            continue

        # Numbered list item ("1. **Title:** ...")
        m_num = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m_num:
            num, content = m_num.group(1), m_num.group(2)
            add_bullet_p(doc, content, bullet=f"{num}. ", size=9.2, space_after=3.5, left_indent_in=0.25)
            i += 1
            continue

        # Indented sub-bullet ("   - ...")
        if re.match(r"^\s{2,}-\s+", raw):
            content = re.sub(r"^\s+-\s+", "", raw)
            add_bullet_p(doc, content, bullet="▪ ", size=9.0, space_after=2.5, left_indent_in=0.40)
            i += 1
            continue

        # Top-level bullet ("- ...")
        if s.startswith("- "):
            add_bullet_p(doc, s[2:].strip(), bullet="• ", size=9.2, space_after=3.2)
            i += 1
            continue

        # Italic source or footnote line
        if s.startswith("*") and s.endswith("*") and not s.startswith("**"):
            add_body_p(doc, s[1:-1], space_after=4.0, size=8.3, italic=True)
            i += 1
            continue

        # Regular paragraph
        add_body_p(doc, s, space_after=4.5, size=9.4)
        i += 1


# ---------------------------------------------------------------------------
# Excel Data Loader
# ---------------------------------------------------------------------------

def load_model() -> dict[str, Any]:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return {name: wb[name] for name in wb.sheetnames}


def get_row(ws, row_idx: int, start_col: int, end_col: int) -> list[Any]:
    return [ws.cell(row_idx, c).value for c in range(start_col, end_col + 1)]


# ---------------------------------------------------------------------------
# Page 1: Institutional Initiating Coverage Tear Sheet (Fits strictly on P1)
# ---------------------------------------------------------------------------

def build_page_1(doc: Document, sheets: dict[str, Any]) -> None:
    ws_is = sheets["Income Statement"]
    ws_cf = sheets["Cash Flow Statement"]
    ws_rev = sheets["Revenue Model"]
    ws_dcf = sheets["DCF"]
    ws_vs = sheets["Valuation Summary"]

    spot = float(ws_vs.cell(5, 6).value)          # 272.12
    target_rd = float(ws_vs.cell(6, 3).value)     # 384
    target_un = float(ws_vs.cell(7, 3).value)     # 383.93
    upside = float(ws_vs.cell(8, 3).value)        # 0.4111
    div_yield = float(ws_vs.cell(9, 3).value)     # 0.0229
    tot_ret = float(ws_vs.cell(9, 6).value)       # 0.4341
    mkt_cap = float(ws_vs.cell(7, 6).value)       # 72018.82
    ev = float(ws_vs.cell(8, 6).value)            # 102299.82
    rng_52w = str(ws_vs.cell(6, 6).value)         # $257.85 – $318.05
    rating = str(ws_vs.cell(5, 3).value).upper()  # BUY

    # 1. Draft Notice Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    c0 = b_tbl.cell(0, 0)
    c0.width = Inches(7.0)
    shade_cell(c0, DRAFT_BG_HEX)
    set_cell_margins(c0, top=28, bottom=28, left=60, right=60)
    set_cell_borders(c0, top=("single", 6, RED_HEX), bottom=("single", 6, RED_HEX))
    p_b = c0.paragraphs[0]
    p_b.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_b.paragraph_format.space_before = Pt(0)
    p_b.paragraph_format.space_after = Pt(0)
    rb = p_b.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rb.font.name = "Calibri"
    rb.font.size = Pt(8.5)
    rb.font.bold = True
    rb.font.color.rgb = RED_RGB

    # 2. Institutional Title Bar
    t_tbl = doc.add_table(rows=1, cols=2)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_tbl.autofit = False
    set_table_no_borders(t_tbl)
    apply_fixed_column_widths(t_tbl, [4.7, 2.3])
    tc_l, tc_r = t_tbl.cell(0, 0), t_tbl.cell(0, 1)
    shade_cell(tc_l, NAVY_HEX)
    shade_cell(tc_r, NAVY_HEX)
    set_cell_margins(tc_l, top=55, bottom=55, left=80, right=60)
    set_cell_margins(tc_r, top=55, bottom=55, left=60, right=80)

    pl = tc_l.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0)
    pl.paragraph_format.space_after = Pt(1)
    r1 = pl.add_run("INITIATING COVERAGE")
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.5)
    r1.font.bold = True
    r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    pl2 = tc_l.add_paragraph()
    pl2.paragraph_format.space_before = Pt(0)
    pl2.paragraph_format.space_after = Pt(0)
    r2 = pl2.add_run("The Cigna Group (NYSE: CI)")
    r2.font.name = "Calibri"
    r2.font.size = Pt(16.0)
    r2.font.bold = True
    r2.font.color.rgb = WHITE_RGB

    pr = tc_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0)
    pr.paragraph_format.space_after = Pt(1)
    rr1 = pr.add_run("Health Care Services & PBMs")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(8.8)
    rr1.font.bold = True
    rr1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    pr2 = tc_r.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr2.paragraph_format.space_before = Pt(0)
    pr2.paragraph_format.space_after = Pt(0)
    rr2 = pr2.add_run("November 30, 2026\nMarket Data: Nov 27, 2026")
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(8.2)
    rr2.font.color.rgb = WHITE_RGB

    # Tiny spacer
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(0)
    sp0.paragraph_format.space_after = Pt(2)

    # 3. Two-Column Top Panel: Rating Box + Analyst Review Block (Left 2.55") | Figure 1 Stock Chart (Right 4.45")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    set_table_no_borders(top_tbl)
    apply_fixed_column_widths(top_tbl, [2.55, 4.45])
    left_c, right_c = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    set_cell_margins(left_c, top=10, bottom=10, left=0, right=45)
    set_cell_margins(right_c, top=10, bottom=10, left=35, right=0)

    # Nested Rating Box inside left_c (total 2.48")
    rbox = left_c.add_table(rows=10, cols=2)
    rbox.autofit = False
    set_table_borders(rbox, border_color="D9D9D9")
    apply_fixed_column_widths(rbox, [1.14, 1.34])
    left_c.paragraphs[0].paragraph_format.space_before = Pt(0)
    left_c.paragraphs[0].paragraph_format.space_after = Pt(0)
    left_c.paragraphs[0].paragraph_format.line_spacing = 0.1

    eps_26 = float(ws_is.cell(47, 8).value)
    eps_27 = float(ws_is.cell(47, 9).value)
    ebitda_ltm = float(ws_is.cell(20, 7).value)

    rating_rows = [
        ("Rating", rating),
        ("Price (2026-11-27)", f"${spot:,.2f}"),
        ("12M Price Target", f"${target_rd:,.2f} ({upside*100:+.1f}%)"),
        ("12M Total Return", f"{tot_ret*100:+.1f}% ({div_yield*100:.2f}% Div)"),
        ("52-Week Range", rng_52w),
        ("Market Cap (TSM)", f"${mkt_cap/1000:,.1f}B (${mkt_cap:,.0f}M)"),
        ("EV (Ex-Stat. Cash)", f"${ev/1000:,.1f}B (${ev:,.0f}M)"),
        ("P/E (FY26E / FY27E)", f"{spot/eps_26:.1f}x / {spot/eps_27:.1f}x"),
        ("EV / LTM EBITDA", f"{ev/ebitda_ltm:.1f}x"),
        ("Bear / Bull Targets", "$229 (-16%) / $498 (+83%)"),
    ]
    for idx, (k, v) in enumerate(rating_rows):
        row = rbox.rows[idx]
        set_row_cant_split(row)
        ck, cv = row.cells[0], row.cells[1]
        set_cell_margins(ck, top=16, bottom=16, left=30, right=15)
        set_cell_margins(cv, top=16, bottom=16, left=15, right=30)
        if idx == 0:
            shade_cell(ck, BUY_BG_HEX)
            shade_cell(cv, BUY_BG_HEX)
        elif idx % 2 == 1:
            shade_cell(ck, ZEBRA_HEX)
            shade_cell(cv, ZEBRA_HEX)
        pk = ck.paragraphs[0]
        pk.paragraph_format.space_before = Pt(0)
        pk.paragraph_format.space_after = Pt(0)
        rk = pk.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.3)
        rk.font.bold = (idx in (0, 2))
        rk.font.color.rgb = NAVY_RGB if idx == 0 else DARK_RGB

        pv = cv.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pv.paragraph_format.space_before = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.3 if idx > 0 else 8.4)
        rv.font.bold = (idx in (0, 1, 2))
        rv.font.color.rgb = GREEN_RGB if idx == 0 else (NAVY_RGB if idx == 2 else DARK_RGB)

    # Analyst Review Block below Rating Box
    p_an = left_c.add_paragraph()
    p_an.paragraph_format.space_before = Pt(4)
    p_an.paragraph_format.space_after = Pt(0)
    p_an.paragraph_format.line_spacing = 1.04
    r_an1 = p_an.add_run("Analyst Review:\n")
    r_an1.font.name = "Calibri"
    r_an1.font.size = Pt(7.2)
    r_an1.font.bold = True
    r_an1.font.color.rgb = NAVY_RGB
    r_an2 = p_an.add_run("[ANALYST NAME — REVIEW REQUIRED]\nReview Date: [DATE] | Status: DRAFT")
    r_an2.font.name = "Calibri"
    r_an2.font.size = Pt(7.0)
    r_an2.font.color.rgb = MUTED_RGB

    # Right Cell: Figure 1 Stock Price Performance Chart (fits cleanly inside 4.35" inner width)
    p_f1 = right_c.paragraphs[0]
    p_f1.paragraph_format.space_before = Pt(0)
    p_f1.paragraph_format.space_after = Pt(2)
    rf1 = p_f1.add_run("Figure 1 - The Cigna Group 24M Relative Stock Price Performance (CI vs. XLV & S&P 500)")
    rf1.font.name = "Calibri"
    rf1.font.size = Pt(8.1)
    rf1.font.bold = True
    rf1.font.color.rgb = NAVY_RGB

    p_img1 = right_c.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.paragraph_format.space_before = Pt(0)
    p_img1.paragraph_format.space_after = Pt(1.5)
    p_img1.add_run().add_picture(
        str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.25)
    )

    p_src1 = right_c.add_paragraph()
    p_src1.paragraph_format.space_before = Pt(0)
    p_src1.paragraph_format.space_after = Pt(0)
    rs1 = p_src1.add_run("Source: Yahoo Finance (CI, XLV, ^GSPC) as of 2026-11-27 market close.")
    rs1.font.name = "Calibri"
    rs1.font.size = Pt(7.0)
    rs1.font.italic = True
    rs1.font.color.rgb = MUTED_RGB

    # 4. Thesis Headline Section Bar
    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(2)
    sp1.paragraph_format.space_after = Pt(2)
    hb = doc.add_table(rows=1, cols=1)
    hb.alignment = WD_TABLE_ALIGNMENT.CENTER
    hb.autofit = False
    apply_fixed_column_widths(hb, [7.0])
    hc = hb.cell(0, 0)
    shade_cell(hc, SUBHDR_HEX)
    set_cell_margins(hc, top=26, bottom=26, left=65, right=65)
    set_cell_borders(hc, left=("single", 18, NAVY_HEX), bottom=("single", 6, NAVY_HEX))
    ph = hc.paragraphs[0]
    ph.paragraph_format.space_before = Pt(0)
    ph.paragraph_format.space_after = Pt(0)
    rh = ph.add_run(
        "INITIATING COVERAGE — BUY | MISPRICED SPECIALTY PHARMACY & COMMERCIAL HEALTH COMPOUNDER AT 9.1x TROUGH EPS"
    )
    rh.font.name = "Calibri"
    rh.font.size = Pt(8.4)
    rh.font.bold = True
    rh.font.color.rgb = NAVY_RGB

    # 5. Four Quantified ■ Bullets (crisp, balanced 1-page fit)
    p1_bullets = [
        "**Initiating Coverage at Buy with a $384.00 12-Month Target (+41.1% Price Upside; +43.4% Total Return).** "
        "At $272.12 (2026-11-27 close), The Cigna Group (NYSE: CI) trades at 8.8x FY26E / 9.1x FY27E Adjusted EPS ($30.89 / $30.01) and 8.1x LTM GAAP EBITDA ($12,669M) — a ~35% Forward P/E discount to Core MCO/PBM peers (14.0x median). Our $384.00 target blends 50% Perpetuity DCF ($445.12 at 8.47% WACC, 2.25% g), 25% Forward P/E (10.5x FY27E Adj. EPS = $315.08), and 25% NTM EV/EBITDA (9.25x FY27E EBITDA = $330.41) [ASSUMPTION].",

        "**Specialty & Biosimilar Mix Shift Cushions the 2026–2028 PBM Rebate-Free Reset.** "
        "While proactive renewals and Cigna's October 2025 rebate-free PBM model cut Pharmacy Benefit Services (PBS) pre-tax profit -25% YoY in 9M 2026 ($1,768M), Specialty & Care Services (Accredo, CuraScript SD, Quallent biosimilars, $3.5B Shields preferred stake) surged +19% YoY to $3,190M — now generating 64.3% of Evernorth pre-tax profit (Q3 2026 10-Q). Even modeling an FY27E–FY28E trough ($6.0B–$6.2B), Specialty drives Evernorth recovery to $6.9B by FY30E [ASSUMPTION].",

        "**Cleanest Commercial Risk Profile in Managed Care — Zero MA, Zero Medicaid, Zero ACA IFP Post-2026.** "
        "Following the March 2025 HCSC Medicare divestiture ($3.0B proceeds) and the January 1, 2027 ACA IFP exit, Cigna enters FY27 free of government rate-setting risk. With 80.0% of its 18.45M medical lives in self-funded ASO plans and Stop-Loss premiums growing +12.7% YoY ($7.6B FY25), Cigna Healthcare tightens MCR from 84.2% (FY26E) to 83.5% (FY30E) and expands profit from $4.71B to $6.23B [ASSUMPTION].",

        "**Fortress Cash Generation, Strict Statutory Float Accounting & Key Risks.** "
        "Cigna generates $8.4B–$10.8B annual Levered FCF (11.6% FY26E yield), funding $22.2B in FY26E–FY30E buybacks (~31% of market cap) and a 2.29% dividend. Our EV bridge strictly excludes $6.1B regulated subsidiary cash/STI and $19.0B statutory investments (crediting only $1,200M parent cash per Q3 2026 10-Q p. 41) and deducts ~$720M/yr Ascent NCI cash distributions from UFCF. Downside risks: ERISA PBS compression (<1.0%), stop-loss MCR >85.5%, or mega-client attrition (Bear $229, -15.8%).",
    ]
    for btxt in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.15)
        p.paragraph_format.first_line_indent = Inches(-0.13)
        p.paragraph_format.space_before = Pt(2.0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.05
        rb_sq = p.add_run("■ ")
        rb_sq.font.name = "Calibri"
        rb_sq.font.size = Pt(7.6)
        rb_sq.font.color.rgb = NAVY_RGB
        add_formatted_runs(p, btxt, base_size=7.8)

    # 6. Bottom Financial & Valuation Summary Table (FY2024A–FY2028E live from Excel — strictly single-line rows!)
    cols = [5, 6, 8, 9, 10]
    hdrs = ["Financial & Valuation Summary ($M, /sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]

    revs = [ws_is.cell(10, c).value for c in cols]
    rev_g = [ws_is.cell(11, c).value for c in cols]
    ebits = [ws_is.cell(17, c).value for c in cols]
    ebitdas = [ws_is.cell(20, c).value for c in cols]
    ebitda_m = [ws_is.cell(21, c).value for c in cols]
    gaap_eps = [ws_is.cell(37, c).value for c in cols]
    adj_eps = [ws_is.cell(47, c).value for c in cols]
    fcf = [ws_cf.cell(19, c).value for c in cols]
    mcr = [ws_rev.cell(48, c).value for c in cols]

    summary_rows = [
        ["Consolidated GAAP Revenue ($M)"] + [fmt_num(x, 0, "$") for x in revs],
        ["  Revenue YoY Growth (%)"] + [fmt_pct(x, 1) for x in rev_g],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_num(x, 0, "$") for x in ebits],
        ["GAAP EBITDA (SBC Expensed, $M)"] + [fmt_num(x, 0, "$") for x in ebitdas],
        ["  GAAP EBITDA Margin (%)"] + [fmt_pct(x, 1) for x in ebitda_m],
        ["GAAP Diluted EPS ($)"] + [fmt_num(x, 2, "$") for x in gaap_eps],
        ["Adjusted Diluted EPS (Non-GAAP, $)"] + [fmt_num(x, 2, "$") for x in adj_eps],
        ["Levered Free Cash Flow (CFO - CapEx, $M)"] + [fmt_num(x, 0, "$") for x in fcf],
        ["Cigna Healthcare Medical Care Ratio (%)"] + [fmt_pct(x, 1) for x in mcr],
        ["P/E — Adjusted Diluted EPS (x @ $272.12)"] + [fmt_mult(spot / x, 1) for x in adj_eps],
        ["EV / GAAP EBITDA (x @ $102.3B EV)"] + [fmt_mult(ev / x, 1) for x in ebitdas],
    ]

    add_styled_table(
        doc,
        hdrs,
        summary_rows,
        col_widths=[3.05, 0.79, 0.79, 0.79, 0.79, 0.79],
        right_align_from=1,
        bold_rows={0, 3, 6, 7},
        highlight_rows={9, 10},
        font_size=7.4,
        pad_v=16,
        source="FY2025 10-K (2026-02-26), Q3 2026 10-Q (2026-11-05), CI_Financial_Model_2026-11-30.xlsx (Base Case). A = Actual; E = Estimate [ASSUMPTION].",
    )


# ---------------------------------------------------------------------------
# Page 2: Table of Contents
# ---------------------------------------------------------------------------

def build_page_2_toc(doc: Document) -> None:
    add_heading(doc, "Table of Contents", level=1)
    doc.paragraphs[-1].paragraph_format.page_break_before = True

    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4)
    p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    add_body_p(
        doc,
        "Note: Word automatic Table of Contents fields populate dynamically when opened in Microsoft Word or updated via LibreOffice. For immediate navigation across this draft initiation package, the complete structural roadmap and visual index are summarized below.",
        size=8.4,
        italic=True,
    )

    roadmap_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet", "Rating Box (Buy / $384 Target), Figure 1 Stock Chart, 4 Core Bullets, Summary Financials"],
        ["Section 1", "Investment Thesis & Risks", "Core Thesis, 4 Quantified Pillars, Disconfirming Evidence, Catalysts, 12 Risks (4 Categories)"],
        ["Section 2", "Company 101: Business & Industry", "Overview, History, Management/Governance, Products, Customers/GTM, Industry, Comps, TAM"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY21A–LTM Q3 26A Performance, FY26E–FY30E Assumptions [ASSUMPTION], Bear/Base/Bull Scenarios"],
        ["Section 4", "Valuation Analysis", "EV Bridge (Ex-Statutory Cash), Gross-Debt WACC (8.47%), DCF + 5x5 Sensitivity, 9-Peer Comps, Football Field"],
        ["Appendix A", "Extended Financial Statements", "Full 11-Period Income Statement, Balance Sheet (Check = 0.00), and Cash Flow Statement"],
        ["Appendix B", "Data Sources & References", "Primary SEC EDGAR Filings (10-K, 10-Q, 8-K, DEF 14A), XBRL API & Market Benchmarks (Hyperlinked)"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory Draft Notice, Non-Advice Disclaimer, Methodology Disclosures & Analyst Sign-Off"],
    ]
    add_styled_table(
        doc,
        ["Section", "Report Module", "Core Analytical Scope & Deliverables"],
        roadmap_rows,
        col_widths=[1.00, 2.15, 3.85],
        right_align_from=99,
        bold_rows={0, 1, 2, 3, 4},
        font_size=8.3,
        caption="Report Navigation & Structural Roadmap",
    )

    # Complete Figure Index Table (Figures 1–22)
    fig_rows = [
        ["Fig. 1", "24M Relative Stock Price Performance (CI vs. XLV & S&P 500)", "Page 1"],
        ["Fig. 2", "Evernorth Profit Mix Shift (PBS vs. Specialty & Care Services)", "Section 1"],
        ["Fig. 3", "Corporate Transformation Milestones Timeline (2018–2026)", "Section 2.2"],
        ["Fig. 4", "Cigna Healthcare Revenue Mix Transformation (Post-HCSC & IFP Exit)", "Section 2.4"],
        ["Fig. 5", "Cigna Healthcare Medical Lives & ASO Self-Funded Mix", "Section 2.5"],
        ["Fig. 6", "TAM / SAM Addressable Market vs. Cigna FY2025 Segment Scale", "Section 2.8"],
        ["Fig. 7", "Consolidated GAAP Revenue & YoY Growth Trajectory (FY2021A–FY2030E)", "Section 3.1"],
        ["Fig. 8", "Segment Revenue Mix Stacked Area (FY2023A–FY2030E)", "Section 3.1"],
        ["Fig. 9", "Consolidated Revenue by Geography Stacked Bar (FY2021A–FY2030E)", "Section 3.1"],
        ["Fig. 10", "Cigna Healthcare Medical Care Ratio (MCR) Trajectory (FY2021A–FY2030E)", "Section 3.1"],
        ["Fig. 11", "Consolidated GAAP EBIT & EBITDA Margin Profile", "Section 3.1"],
        ["Fig. 12", "GAAP vs. Non-GAAP Adjusted Diluted EPS Bridge", "Section 3.1"],
        ["Fig. 13", "Operating Cash Flow, CapEx & Levered Free Cash Flow", "Section 3.2"],
        ["Fig. 14", "Capital Return & Diluted Share Count Contraction", "Section 3.2"],
        ["Fig. 15", "Unrestricted Parent Cash vs. Regulated Statutory Float", "Section 3.2"],
        ["Fig. 16", "Senior Debt Maturity Ladder & Debt-to-Capitalization Ratio", "Section 3.2"],
        ["Fig. 17", "Bear / Base / Bull Adjusted Diluted EPS Trajectories", "Section 3.4"],
        ["Fig. 18", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Section 4.3"],
        ["Fig. 19", "DCF 5x5 Sensitivity Heatmap (WACC x Terminal Growth g)", "Section 4.3"],
        ["Fig. 20", "Comparable Companies Scatter: EBITDA Margin vs. EV/EBITDA", "Section 4.4"],
        ["Fig. 21", "Forward P/E Peer Comparison Bar Chart (CI vs. 9 Peers)", "Section 4.4"],
        ["Fig. 22", "Valuation Football Field (6 Benchmarks + Spot & $384 Target)", "Section 4.5"],
    ]
    add_styled_table(
        doc,
        ["Figure", "Chart Title (All 22 Charts Embedded at 300 DPI)", "Location"],
        fig_rows,
        col_widths=[0.85, 5.15, 1.00],
        right_align_from=2,
        font_size=7.6,
        pad_v=20,
        caption="Index of Embedded Institutional Figures (22 Charts)",
        source="CI_Financial_Model_2026-11-30.xlsx, SEC EDGAR filings, Yahoo Finance (2026-11-27 close).",
    )

    doc.add_page_break()


# ---------------------------------------------------------------------------
# Section 1: Investment Thesis & Risks
# ---------------------------------------------------------------------------

def build_section_1_thesis_and_risks(
    doc: Document, thesis_secs: dict[str, str], res_secs: dict[str, str]
) -> None:
    add_heading(doc, "1. Investment Thesis & Key Risks", level=1)

    add_heading(doc, "1.1 Core Investment Thesis", level=2)
    add_callout_box(
        doc,
        "RECOMMENDATION: BUY | 12-MONTH PRICE TARGET: $384.00 (+41.1% PRICE / +43.4% TOTAL RETURN)",
        "The Cigna Group (NYSE: CI) is a mispriced, capital-light specialty pharmacy and pure-play commercial health services compounder trading at trough PBM-panic multiples (8.8x FY2026E / 9.1x FY2027E Adjusted Diluted EPS; 8.1x LTM GAAP EBITDA). We initiate coverage with a Buy rating and $384.00 12-month target as Specialty & Care Services (64.3% of Evernorth pre-tax profit in 9M 2026, +19% YoY), pure-play commercial ASO/stop-loss underwriting (zero MA, Medicaid, or post-2026 ACA IFP), and $8.4B–$10.8B annual Levered FCF outweigh the transitional 2026–2028 Pharmacy Benefit Services rebate-free margin reset.",
        fill_hex=SUBHDR_HEX,
    )

    if "Core Thesis Statement" in thesis_secs:
        render_markdown_block(doc, thesis_secs["Core Thesis Statement"])

    add_heading(doc, "1.2 Four Quantified Investment Pillars", level=2)
    if "Key Investment Pillars" in thesis_secs:
        render_markdown_block(doc, thesis_secs["Key Investment Pillars"])

    add_chart(
        doc,
        "chart_05_evernorth_profit_mix_shift.png",
        "Figure 2 - Evernorth Pre-Tax Adjusted Operating Income Mix Shift: Specialty & Care Services vs. Pharmacy Benefit Services (FY2023A–FY2030E)",
        "The Cigna Group FY2025 10-K (Note 23), Q3 2026 10-Q (Note 15), CI_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).",
    )

    add_heading(doc, "1.3 Disconfirming Evidence & Thesis Killers", level=2)
    if "Disconfirming Evidence & Thesis Killers (Monitor Quarterly)" in thesis_secs:
        render_markdown_block(doc, thesis_secs["Disconfirming Evidence & Thesis Killers (Monitor Quarterly)"])

    add_heading(doc, "1.4 Upcoming Milestones & Catalysts (Next 12–24 Months)", level=2)
    if "Key Milestones & Upcoming Catalysts" in thesis_secs:
        render_markdown_block(doc, thesis_secs["Key Milestones & Upcoming Catalysts"])

    add_heading(doc, "1.5 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", level=2)
    if "9. Risk Assessment" in res_secs:
        render_markdown_block(doc, res_secs["9. Risk Assessment"])


# ---------------------------------------------------------------------------
# Section 2: Company 101 (Verbatim Task 1 Prose + Inline Charts)
# ---------------------------------------------------------------------------

def build_section_2_company_101(doc: Document, res_secs: dict[str, str]) -> None:
    doc.add_page_break()
    add_heading(doc, "2. Company 101: Business Overview, Strategy & Industry Landscape", level=1)

    add_heading(doc, "2.1 Company Overview & Franchise Scale", level=2)
    render_markdown_block(doc, res_secs.get("1. Company Overview", ""))

    add_heading(doc, "2.2 Company History & Corporate Transformation", level=2)
    render_markdown_block(doc, res_secs.get("2. Company History", ""))
    add_chart(
        doc,
        "chart_06_corporate_milestones_timeline.png",
        "Figure 3 - The Cigna Group Corporate Transformation Milestones Timeline (2018–2026)",
        "The Cigna Group FY2023–FY2025 Form 10-K filings, Q3 2026 Form 10-Q, Form 8-K filings (2018–2026).",
    )

    add_heading(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_markdown_block(doc, res_secs.get("3. Management Team & Corporate Governance", ""))

    add_heading(doc, "2.4 Products, Services & Segment Architecture", level=2)
    render_markdown_block(doc, res_secs.get("4. Products & Services", ""))
    add_chart(
        doc,
        "chart_07_cigna_healthcare_premium_mix.png",
        "Figure 4 - Cigna Healthcare Revenue Mix Transformation Post-HCSC Medicare Divestiture & ACA IFP Exit (FY2023A–FY2030E)",
        "The Cigna Group FY2025 Form 10-K (Note 23), Q3 2026 Form 10-Q, CI_Financial_Model_2026-11-30.xlsx (Revenue Model [ASSUMPTION]).",
    )

    add_heading(doc, "2.5 Customers, Distribution & Go-to-Market Flywheel", level=2)
    render_markdown_block(doc, res_secs.get("5. Customers & Go-to-Market", ""))
    add_chart(
        doc,
        "chart_08_medical_customer_aso_mix.png",
        "Figure 5 - Cigna Healthcare Medical Customers (ASO Self-Funded vs. Insured) & Self-Funded Mix (FY2021A–FY2030E)",
        "The Cigna Group FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q (p. 39), CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )

    add_heading(doc, "2.6 Industry Overview & Federal PBM Regulatory Watershed", level=2)
    render_markdown_block(doc, res_secs.get("6. Industry Overview", ""))

    add_heading(doc, "2.7 Competitive Landscape & Moat Assessment", level=2)
    render_markdown_block(doc, res_secs.get("7. Competitive Landscape", ""))

    add_heading(doc, "2.8 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_markdown_block(doc, res_secs.get("8. Market Opportunity (TAM)", ""))
    add_chart(
        doc,
        "chart_15_tam_addressable_market.png",
        "Figure 6 - U.S. Pharmacy/Specialty & Commercial Health Addressable Market (TAM/SAM) vs. Cigna FY2025 Segment Scale",
        "CMS National Health Expenditure projections, The Cigna Group FY2025 Form 10-K, internal sizing [ASSUMPTION].",
    )


# ---------------------------------------------------------------------------
# Section 3: Financial Analysis, Projection Assumptions & Scenarios
# ---------------------------------------------------------------------------

def build_section_3_financials(doc: Document, sheets: dict[str, Any]) -> None:
    doc.add_page_break()
    ws_rev = sheets["Revenue Model"]
    ws_is = sheets["Income Statement"]
    ws_cf = sheets["Cash Flow Statement"]
    ws_bs = sheets["Balance Sheet"]
    ws_sc = sheets["Scenarios"]
    ws_vs = sheets["Valuation Summary"]

    add_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    # 3.1 Historical & Projected Revenue + Profitability
    add_heading(doc, "3.1 Revenue Trajectory, Segment Mix & Geographic Footprint", level=2)
    add_body_p(
        doc,
        "The Cigna Group has compounded consolidated GAAP revenue at an impressive **12.1% 4-year CAGR** from $174,069 million in FY2021A to **$274,900 million in FY2025A** (and **$286,317 million LTM Q3 2026A**), propelled by the landmark 2024 onboarding of Centene's ~20 million pharmacy members (+26.6% YoY consolidated revenue jump in FY2024) and robust specialty biologic/biosimilar demand in Accredo and CuraScript SD (FY2025 Form 10-K, filed 2026-02-26; Q3 2026 Form 10-Q, filed 2026-11-05). Over our 5-year explicit forecast horizon (**FY2026E–FY2030E**), we project consolidated GAAP revenue to expand at a **5.42% CAGR** from **$289,652 million in FY2026E** to **$357,781 million in FY2030E** [ASSUMPTION], temporarily absorbing the January 1, 2027 exit of $3.15 billion in ACA Individual & Family Plans (IFP) premiums before accelerating to ~5.6%–5.8% annual organic growth in FY2028E–FY2030E.",
    )

    add_chart(
        doc,
        "chart_02_revenue_growth_trajectory.png",
        "Figure 7 - Consolidated GAAP Revenue ($B) & YoY Growth Rate Trajectory (FY2021A–FY2030E)",
        "The Cigna Group FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, CI_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).",
    )

    # Segment & Geographic Revenue Table (FY2023A–FY2030E — 8 data cols: 4,5,6,8,9,10,11,12)
    rev_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    rev_hdrs = ["Segment & Geographic Revenue ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_spec = [
        (6, "Evernorth — Pharmacy Benefit Services", "usd"),
        (8, "Evernorth — Specialty & Care Services", "usd"),
        (10, "Total Evernorth Health Services (Adj.)", "usd"),
        (12, "Cigna Healthcare — Employer Insured", "usd"),
        (13, "Cigna Healthcare — Stop-Loss Insurance", "usd"),
        (14, "Cigna Healthcare — Medicare Advantage", "usd"),
        (15, "Cigna Healthcare — ACA Individual (IFP)", "usd"),
        (16, "Cigna Healthcare — U.S. Other & ASO Fees", "usd"),
        (17, "Cigna Healthcare — International Health", "usd"),
        (18, "Total Cigna Healthcare (Adj.)", "usd"),
        (20, "Other Operations (COLI & Run-off)", "usd"),
        (21, "Corporate & Intersegment Eliminations", "usd"),
        (24, "Consolidated GAAP Total Revenues", "usd"),
        (25, "  Consolidated YoY Growth (%)", "pct"),
        (37, "United States (~98.0% Share)", "usd"),
        (38, "International Markets (~2.0% Share)", "usd"),
    ]
    rev_rows = []
    for r_i, lbl, kind in rev_spec:
        vals = [ws_rev.cell(r_i, c).value for c in rev_cols]
        if kind == "usd":
            rev_rows.append([lbl] + [fmt_num(x, 0, "$") for x in vals])
        else:
            rev_rows.append([lbl] + [fmt_pct(x, 1) for x in vals])

    add_styled_table(
        doc,
        rev_hdrs,
        rev_rows,
        col_widths=[2.36] + [0.58] * 8,
        right_align_from=1,
        bold_rows={2, 9, 12},
        highlight_rows={12},
        subhdr_rows={2, 9},
        font_size=7.3,
        pad_v=22,
        caption="Table 1 - Segment Adjusted & Consolidated Geographic Revenue Model (FY2023A–FY2030E)",
        source="The Cigna Group FY2025 Form 10-K (Note 23), Q3 2026 Form 10-Q, CI_Financial_Model_2026-11-30.xlsx (Revenue Model [ASSUMPTION]).",
    )

    add_chart(
        doc,
        "chart_03_revenue_by_product_stacked_area.png",
        "Figure 8 - Revenue Mix by Segment Stacked Area (FY2023A–FY2030E)",
        "CI_Financial_Model_2026-11-30.xlsx (Revenue Model tab); FY2025 Form 10-K Note 23. Forward periods [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 9 - Consolidated GAAP Revenue by Geography: U.S. (98%) vs. International (2%) (FY2021A–FY2030E)",
        "The Cigna Group FY2025 Form 10-K (Note 23, p. 109), CI_Financial_Model_2026-11-30.xlsx (Revenue Model [ASSUMPTION]).",
    )

    # Profitability, MCR, Margins & GAAP vs. Non-GAAP EPS
    add_heading(doc, "3.2 Margin Profile, Commercial MCR & GAAP vs. Non-GAAP Reconciliation", level=2)
    add_body_p(
        doc,
        "A rigorous separation of GAAP and Non-GAAP profitability is essential when evaluating Cigna. On a **US GAAP basis**, Stock-Based Compensation ($291M in FY2025A; $310M–$370M projected) and non-acquisition depreciation are strictly expensed inside SG&A and operating costs, while acquisition-related intangible amortization ($1,743M in FY2025A, stepping down steadily to $1,020M by FY2030E per Note 19 amortization schedule) depresses GAAP EBIT relative to underlying cash generation. GAAP Operating Income (EBIT) reached **$9,200 million** in FY2025A (`3.35%` margin) and **$9,775 million** in LTM Q3 2026A (`3.41%` margin), while GAAP EBITDA totaled **$11,975 million** in FY2025A (`4.36%` margin) and **$12,669 million** LTM (`4.42%` margin). In FY2026E–FY2027E, consolidated GAAP EBIT margin hovers at `3.42%–3.33%` as Evernorth's PBS rebate-free reset compresses pharmacy margin before Specialty growth, post-IFP MCR improvement (`84.2%` -> `83.5%`), and SG&A leverage expand GAAP EBIT margin to **`3.62%` (`$12,967M`) by FY2030E** [ASSUMPTION].",
    )
    add_body_p(
        doc,
        "On Cigna's headline **Non-GAAP Adjusted Income from Operations** basis (which excludes after-tax net investment gains/losses — notably FY2024's `$2.53B` after-tax VillageMD write-off — acquired intangible amortization, and special restructuring items such as the Strategic Optimization program and IFP exit costs), Adjusted Diluted EPS grew consistently from **$20.48 (FY2021A)** to **$29.84 (FY2025A)** and **$31.64 (LTM Q3 2026A)**. We model **FY2026E Adjusted Diluted EPS of $30.89** (comfortably ahead of management's raised `>= $30.60` guidance), dipping modestly to a transitional trough of **$30.01 (-2.9% YoY) in FY2027E** at peak PBS rebate-free repricing, before re-accelerating to **$32.18 (+7.2%) in FY2028E**, **$36.68 (+14.0%) in FY2029E**, and **$41.74 (+13.8%) in FY2030E** — returning cleanly to management's long-term `10%–14%` EPS compounding corridor [ASSUMPTION].",
    )

    # Condensed IS Table (FY2023A–FY2030E)
    is_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    is_hdrs = ["Income Statement & Non-GAAP Bridge ($M, /sh)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_spec = [
        (10, "Total GAAP Revenues", "usd"),
        (12, "Pharmacy & other service costs", "usd"),
        (13, "Medical costs & other benefit expenses", "usd"),
        (14, "SG&A expenses (incl. SBC)", "usd"),
        (15, "Amortization of acquired intangibles", "usd"),
        (17, "GAAP Operating Income (EBIT)", "usd"),
        (18, "  GAAP EBIT Margin (%)", "pct"),
        (20, "Memo: GAAP EBITDA (SBC Expensed)", "usd"),
        (21, "  GAAP EBITDA Margin (%)", "pct"),
        (23, "Interest expense and other", "usd"),
        (27, "Income Tax Expense", "usd"),
        (30, "Less: Net Income Attributable to NCI", "usd"),
        (31, "Shareholders' Net Income (GAAP)", "usd"),
        (35, "Weighted-Average Diluted Shares (M)", "num1"),
        (37, "GAAP Diluted EPS ($)", "eps"),
        (46, "Adjusted Income from Operations (Non-GAAP)", "usd"),
        (47, "Adjusted Diluted EPS (Non-GAAP, $)", "eps"),
        (48, "  Adjusted Diluted EPS YoY Growth (%)", "pct"),
    ]
    is_rows = []
    for r_i, lbl, kind in is_spec:
        vals = [ws_is.cell(r_i, c).value for c in is_cols]
        if kind == "usd":
            is_rows.append([lbl] + [fmt_num(x, 0, "$") for x in vals])
        elif kind == "pct":
            is_rows.append([lbl] + [fmt_pct(x, 1) for x in vals])
        elif kind == "num1":
            is_rows.append([lbl] + [fmt_num(x, 1) for x in vals])
        else:
            is_rows.append([lbl] + [fmt_num(x, 2, "$") for x in vals])

    add_styled_table(
        doc,
        is_hdrs,
        is_rows,
        col_widths=[2.36] + [0.58] * 8,
        right_align_from=1,
        bold_rows={0, 5, 7, 12, 14, 15, 16},
        highlight_rows={5, 16},
        font_size=7.3,
        pad_v=21,
        caption="Table 2 - Consolidated Income Statement & GAAP-to-Non-GAAP Earnings Bridge (FY2023A–FY2030E)",
        source="The Cigna Group FY2025 10-K, Q3 2026 10-Q, CI_Financial_Model_2026-11-30.xlsx (Income Statement [ASSUMPTION]). Full FY21A–FY30E in Appendix A.",
    )

    add_chart(
        doc,
        "chart_09_cigna_healthcare_mcr_trend.png",
        "Figure 10 - Cigna Healthcare Medical Care Ratio (MCR %) Trajectory (FY2021A–FY2030E)",
        "The Cigna Group FY2023–FY2025 10-K, Q3 2026 Earnings Release, CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_10_ebit_ebitda_margin_profile.png",
        "Figure 11 - Consolidated GAAP Operating Income (EBIT) & EBITDA Margin Trajectory (FY2021A–FY2030E)",
        "CI_Financial_Model_2026-11-30.xlsx (Income Statement tab); SBC strictly expensed. Forward periods [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_11_gaap_vs_adjusted_eps_bridge.png",
        "Figure 12 - GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS Trajectory & Bridge (FY2021A–FY2030E)",
        "The Cigna Group FY2023–FY2025 10-K, Q3 2026 Earnings Release, CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )

    # 3.3 Cash Flow, Capital Return & Balance Sheet / Statutory Float Discipline
    add_heading(doc, "3.3 Cash Flow Generation, Buyback Engine & Statutory Balance Sheet Rigor", level=2)
    add_body_p(
        doc,
        "Cigna's capital-light health services architecture converts earnings into free cash flow with remarkable consistency. Capital expenditures averaged just `0.44%–0.81%` of revenue over FY2021A–FY2025A (`$1,212M` in FY2025A), allowing Operating Cash Flow (`$9,601M` FY2025A; `$9,430M` LTM Q3 2026A) to translate into **$8,389 million** of FY2025A Levered Free Cash Flow (`CFO - CapEx`). We project Levered FCF to expand steadily from **$8,363 million in FY2026E** (`11.6%` FCF yield at spot) to **$10,811 million by FY2030E** (`6.6%` 5-year CAGR) [ASSUMPTION]. This cash generation funds **`$22.2 billion` in projected FY2026E–FY2030E share repurchases** (`$2.5B` FY26E stepping up to `$4.2B–$5.5B/yr` in FY27E–FY30E) — retiring roughly `~17%` of current diluted shares (`261.8M` FY26E down to `217.8M` FY30E) — alongside `$8.35 billion` in cumulative common dividends (`$6.24/sh` FY26E rising `~6%` annually to `$7.86/sh` FY30E) and `$2.3 billion` in net debt reduction.",
    )

    add_chart(
        doc,
        "chart_12_fcf_and_cash_conversion.png",
        "Figure 13 - Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow Trajectory (FY2021A–FY2030E)",
        "The Cigna Group FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, CI_Financial_Model_2026-11-30.xlsx (Cash Flow Statement [ASSUMPTION]).",
    )
    add_chart(
        doc,
        "chart_13_capital_return_and_share_shrink.png",
        "Figure 14 - Shareholder Capital Return (Buybacks & Dividends) and Weighted-Average Diluted Share Contraction (FY2021A–FY2030E)",
        "The Cigna Group FY2023–FY2025 Form 10-K, CI_Financial_Model_2026-11-30.xlsx (CF & IS tabs [ASSUMPTION]).",
    )

    # Cash Flow & Credit Summary Table (FY2023A–FY2030E)
    cf_spec = [
        (12, "Operating Cash Flow (CFO)", "usd"),
        (15, "Capital Expenditures (PP&E & Software)", "usd"),
        (19, "Levered Free Cash Flow (CFO - CapEx)", "usd"),
        (20, "  Levered FCF Margin (% of Revenue)", "pct"),
        (24, "Share Repurchases", "usd"),
        (25, "Common Dividends Paid", "usd"),
        (27, "Noncontrolling Interest Distributions & Other", "usd"),
        (30, "Ending Consolidated Cash & Equivalents", "usd"),
    ]
    cf_rows = []
    for r_i, lbl, kind in cf_spec:
        vals = [ws_cf.cell(r_i, c).value for c in is_cols]
        if kind == "usd":
            cf_rows.append([lbl] + [fmt_num(x, 0, "$") for x in vals])
        else:
            cf_rows.append([lbl] + [fmt_pct(x, 1) for x in vals])
    # Add Gross Debt, Debt/Cap, Parent Cash from BS
    for r_i, lbl, kind in [
        (49, "Total Gross Debt (ST + LT)", "usd"),
        (50, "Debt-to-Capitalization Ratio (%)", "pct"),
        (51, "Total Gross Debt / GAAP EBITDA (x)", "mult"),
        (52, "Unrestricted Parent Cash (EV Bridge Basis)", "usd"),
        (46, "Balance Sheet Check (Assets - L&E = 0.00)", "usd"),
    ]:
        vals = [ws_bs.cell(r_i, c).value for c in is_cols]
        if kind == "usd":
            cf_rows.append([lbl] + [fmt_num(x, 0, "$") for x in vals])
        elif kind == "pct":
            cf_rows.append([lbl] + [fmt_pct(x, 1) for x in vals])
        else:
            cf_rows.append([lbl] + [fmt_mult(x, 2) for x in vals])

    add_styled_table(
        doc,
        ["Cash Flow, Capital Return & Credit Metrics ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        cf_rows,
        col_widths=[2.36] + [0.58] * 8,
        right_align_from=1,
        bold_rows={0, 2, 8, 12},
        highlight_rows={2, 12},
        font_size=7.3,
        pad_v=21,
        caption="Table 3 - Cash Flow, Capital Return & Balance Sheet Credit Highlights (FY2023A–FY2030E)",
        source="CI_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Sheet balances to $0.00 across all 11 periods & all 3 scenarios.",
    )

    add_body_p(
        doc,
        "**Regulated Statutory Float vs. Unrestricted Parent Cash:** As of September 30, 2026, Cigna held $6,186 million in consolidated cash & equivalents and $1,109 million in short-term investments ($7,295M total), plus $19,043 million in long-term investments backing $15,646 million of insurance liabilities and $13.0 billion of regulated statutory surplus (minimum required $4.5B; FY2025 10-K Note 20). Per Q3 2026 Form 10-Q (Item 2 Liquidity, p. 41), **only $1,200 million ($1.2B) was held at the parent company or non-regulated subsidiaries**. We strictly exclude the remaining $6,095 million of regulated cash/short-term investments and all $19,043 million of statutory long-term investments from our EV bridge, while modeling steady deleveraging from **41.8% Debt-to-Capitalization (2.46x Gross Debt/EBITDA) at Q3 2026** down to **37.7% Debt-to-Capitalization (1.93x Gross Debt/EBITDA) by FY2030E** [ASSUMPTION].",
    )

    add_chart(
        doc,
        "chart_16_statutory_vs_parent_cash.png",
        "Figure 15 - Unrestricted Parent Cash ($1.2B) vs. Regulated Insurance Subsidiary Cash & Statutory Investments (Q3 2026A)",
        "The Cigna Group Q3 2026 Form 10-Q (Consolidated Balance Sheet & Item 2 Liquidity, p. 41) & FY2025 Form 10-K (Note 20).",
    )
    add_chart(
        doc,
        "chart_17_debt_maturity_and_leverage.png",
        "Figure 16 - Senior Notes Maturity Ladder & Consolidated Debt-to-Capitalization Trajectory (FY2021A–FY2030E)",
        "The Cigna Group FY2025 Form 10-K (Note 7), Q3 2026 Form 10-Q, CI_Financial_Model_2026-11-30.xlsx (Balance Sheet [ASSUMPTION]).",
    )

    # 3.4 Projection Assumptions Table
    add_heading(doc, "3.4 Explicit 5-Year Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(
        doc,
        "All forward projections are governed by a single workbook-wide scenario selector (`Scenarios!Case`: `1 = Bear`, `2 = Base`, `3 = Bull`) ensuring zero hardcoded overrides across statements or valuation tabs. Table 4 details our explicit Base Case (`Case = 2`) operating drivers and underlying rationale:",
    )

    base_driver_rows = []
    for r_i in range(41, 55):
        lbl = ws_sc.cell(r_i, 1).value
        vals = [ws_sc.cell(r_i, c).value for c in range(3, 8)]
        rat = ws_sc.cell(r_i, 8).value or ""
        if r_i == 52:
            fvals = [fmt_num(x, 0, "$") for x in vals]
        elif r_i == 54:
            fvals = [fmt_mult(vals[0], 1), "—", "—", "—", "—"]
        elif r_i == 53:
            fvals = [fmt_pct(vals[0], 2), "—", "—", "—", "—"]
        elif r_i == 47:
            fvals = [fmt_pct(x, 2) for x in vals]
        else:
            fvals = [fmt_pct(x, 1) for x in vals]
        base_driver_rows.append([lbl] + fvals + [rat])

    add_styled_table(
        doc,
        ["Base Case Model Driver [ASSUMPTION]", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "Primary Driver Rationale"],
        base_driver_rows,
        col_widths=[2.15, 0.54, 0.54, 0.54, 0.54, 0.54, 2.15],
        right_align_from=1,
        bold_rows={6, 7, 11, 12, 13},
        font_size=7.0,
        pad_v=20,
        caption="Table 4 - Explicit 5-Year Base Case Operating & Valuation Drivers (FY2026E–FY2030E)",
        source="CI_Financial_Model_2026-11-30.xlsx (Scenarios tab, Case = 2 Base Case). All forward inputs [ASSUMPTION].",
    )

    # 3.5 Bear / Base / Bull Scenario Analysis
    add_heading(doc, "3.5 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(
        doc,
        "To frame the asymmetric risk-reward around federal PBM reform and commercial underwriting cycles, we model three fully linked end-to-end financial and valuation scenarios (`Balance Sheet Check = $0.00` verified across all three scenarios via LibreOffice recalculation):",
    )
    add_bullet_p(
        doc,
        "**Bear Case (Case = 1 | 25% Probability | Blended Target $229.00, -15.8% vs. Spot — Sell):** Models prolonged Pharmacy Benefit Services margin collapse under ERISA 100% rebate pass-through (pharmacy cost ratio widening to `100.40%` vs. `100.00%` Base), subdued Specialty growth (`2.5%–4.5%`), commercial stop-loss/employer MCR spiking to `85.2%–85.5%`, reduced buybacks (`$13.5B` cumulative), lower terminal growth (`g = 1.75%`), and compressed valuation multiples (`7.5x` Exit EBITDA). Consolidated revenue compounds at `2.74%` CAGR with FY2027E Adjusted EPS falling to `$21.45` and FY2030E GAAP EBIT margin dropping to `2.74%`.",
    )
    add_bullet_p(
        doc,
        "**Base Case (Case = 2 | 50% Probability | Blended Target $384.00, +41.1% vs. Spot — Buy):** Models a realistic 2026–2028 PBS transition trough (`$6.0B–$6.2B` Evernorth pre-tax profit in FY27E–FY28E) cushioned by `+7.0%–7.5%` Specialty & Care Services expansion (Quallent biosimilars + Shields hospital specialty), clean post-IFP Cigna Healthcare MCR tightening (`84.2%` -> `83.5%`), `$22.2B` FY26E–FY30E share repurchases, `2.25%` terminal growth, and conservative PBM-discounted target multiples (`10.5x` Fwd P/E, `9.25x` EV/EBITDA). Consolidated revenue grows at `5.42%` CAGR with FY2027E Adjusted EPS of `$30.01` accelerating to `$41.74` by FY2030E.",
    )
    add_bullet_p(
        doc,
        "**Bull Case (Case = 3 | 25% Probability | Blended Target $498.00, +83.0% vs. Spot — Buy):** Models smooth PMPM administrative fee replacement preserving PBS margins (`99.64%` pharmacy cost ratio), accelerated `8.5%–9.5%` Specialty & Care growth from Stelara/next-wave biosimilars and Shields hospital wins, commercial MCR tightening to `82.6%`, `$26.8B` in 5-year share repurchases, and `2.75%` terminal growth (`9.5x` Exit EBITDA). Consolidated revenue compounds at `6.88%` CAGR with FY2027E Adjusted EPS reaching `$34.98` and FY2030E GAAP EBIT margin expanding to `4.15%`.",
    )

    sc_rows = []
    for r_i, eps27, rating_lbl in [(23, "$21.45", "Sell"), (24, "$30.01", "Buy"), (25, "$34.98", "Buy")]:
        sc_rows.append([
            str(ws_vs.cell(r_i, 1).value),
            fmt_pct(ws_vs.cell(r_i, 2).value, 0),
            fmt_pct(ws_vs.cell(r_i, 3).value, 2),
            fmt_pct(ws_vs.cell(r_i, 4).value, 2),
            eps27,
            fmt_num(ws_vs.cell(r_i, 5).value, 2, "$"),
            fmt_num(ws_vs.cell(r_i, 6).value, 2, "$"),
            fmt_pct((float(ws_vs.cell(r_i, 5).value) / 272.12) - 1.0, 1, signed=True),
            rating_lbl,
        ])
    pw_val = float(ws_vs.cell(26, 5).value)
    sc_rows.append([
        "Probability-Weighted Expected Value",
        "100%",
        "—",
        "—",
        "—",
        fmt_num(pw_val, 2, "$"),
        fmt_num(pw_val, 2, "$"),
        fmt_pct((pw_val / 272.12) - 1.0, 1, signed=True),
        "Buy",
    ])

    add_styled_table(
        doc,
        ["Scenario", "Prob.", "Rev CAGR", "FY30 EBIT%", "FY27 Adj EPS", "Blended Target", "Wtd Contrib.", "Return vs Spot", "Rating"],
        sc_rows,
        col_widths=[1.48, 0.48, 0.66, 0.72, 0.78, 0.80, 0.74, 0.78, 0.56],
        right_align_from=1,
        bold_rows={1, 3},
        highlight_rows={3},
        font_size=7.4,
        pad_v=24,
        caption="Table 5 - Bear / Base / Bull Scenario Output & Probability-Weighted Expected Value",
        source="CI_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs). Spot = $272.12 (2026-11-27 close). [ASSUMPTION].",
    )

    add_chart(
        doc,
        "chart_14_scenario_revenue_and_eps.png",
        "Figure 17 - Bear / Base / Bull Adjusted Diluted EPS Trajectories (FY2025A–FY2030E)",
        "CI_Financial_Model_2026-11-30.xlsx (Scenarios tab — Bear Case 1, Base Case 2, Bull Case 3 [ASSUMPTION]).",
    )


# ---------------------------------------------------------------------------
# Section 4: Valuation Analysis (DCF, WACC, Sensitivity, 9-Peer Comps, Football Field)
# ---------------------------------------------------------------------------

def build_section_4_valuation(
    doc: Document, sheets: dict[str, Any], val_secs: dict[str, str]
) -> None:
    doc.add_page_break()
    ws_wacc = sheets["WACC"]
    ws_dcf = sheets["DCF"]
    ws_cc = sheets["Comparable Companies"]
    ws_vs = sheets["Valuation Summary"]

    add_heading(doc, "4. Valuation Analysis & Price Target Methodology", level=1)

    # 4.1 Executive Valuation Summary
    add_heading(doc, "4.1 Executive Valuation Summary & Blended 12-Month Target ($384.00)", level=2)
    add_body_p(
        doc,
        "We initiate coverage of **The Cigna Group (NYSE: CI)** with a **Buy** rating and a **12-Month Price Target of $384.00** (unrounded **$383.93**), representing **+41.1% implied price upside** (**+43.4% total return** including the `$6.24` annualized common dividend) from the `2026-11-27` NYSE closing price of `$272.12`. Our price target triangulates three institutional methodologies weighted `50%` Perpetuity DCF (`$445.12`), `25%` Forward P/E Trading Comps (`$315.08`), and `25%` NTM EV/EBITDA Trading Comps (`$330.41`), cross-checked against Exit Multiple DCF (`$342.85`, `0%` weight) and our Bear/Base/Bull Probability-Weighted Expected Value (`$373.63`).",
    )

    vs_rows = []
    spot = float(ws_vs.cell(5, 6).value)
    for r_i in range(14, 19):
        base_v = float(ws_vs.cell(r_i, 3).value)
        vs_rows.append([
            str(ws_vs.cell(r_i, 1).value),
            fmt_pct(ws_vs.cell(r_i, 5).value, 1),
            fmt_num(ws_vs.cell(r_i, 2).value, 2, "$"),
            fmt_num(base_v, 2, "$"),
            fmt_num(ws_vs.cell(r_i, 4).value, 2, "$"),
            fmt_num(ws_vs.cell(r_i, 6).value, 2, "$"),
            fmt_pct((base_v / spot) - 1.0, 1, signed=True),
        ])

    add_styled_table(
        doc,
        ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Wtd Base ($)", "Implied Return"],
        vs_rows,
        col_widths=[2.50, 0.62, 0.74, 0.76, 0.74, 0.80, 0.84],
        right_align_from=1,
        bold_rows={0, 4},
        highlight_rows={4},
        font_size=7.6,
        pad_v=24,
        caption="Table 6 - Blended 12-Month Price Target Reconciliation (Spot = $272.12 as of 2026-11-27)",
        source="CI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Rounded to nearest $1 = $384.00. Forward weights & multiples [ASSUMPTION].",
    )

    # 4.2 Capital Structure & EV Bridge
    add_heading(doc, "4.2 Capital Structure, Statutory Float Exclusion & EV-to-Equity Bridge", level=2)
    add_body_p(
        doc,
        "Consistent with institutional managed-care valuation standards, we strictly prevent artificial inflation of equity value by excluding **$6,095 million** in regulated insurance subsidiary cash and short-term investments and **$19,043 million** in regulated long-term investments from our Enterprise-to-Equity bridge. Only the **$1,200 million** held by the parent company and non-regulated subsidiaries (Q3 2026 Form 10-Q, Item 2 Liquidity, p. 41) is credited as unrestricted cash. Diluted shares (`264.66M`) are computed strictly via the Treasury Stock Method (`263.503M` Q3 2026 cover-page basic shares + `0.595M` unvested RSUs/target SPSs + `0.560M` net ITM options from `5.202M` options at `$242.81` WAEP). ASC 842 operating lease rent remains expensed in GAAP SG&A/UFCF so operating lease liabilities are not double-counted in gross debt, and Stock-Based Compensation (`$310M–$370M/yr`) is retained as a real economic expense.",
    )

    cap_rows = [
        ["Current Share Price (NYSE: CI Close 2026-11-27)", "$272.12", "Yahoo Finance (2026-11-27 close)"],
        ["Basic Shares Outstanding (M)", "263.50M", "Q3 2026 Form 10-Q Cover Page (263,502,561 sh)"],
        ["Plus: Unvested RSUs, Deferred & Target SPSs ($0 strike)", "0.60M", "FY2025 Form 10-K Item 12 & Note 18 (595k units)"],
        ["Plus: Net Dilutive ITM Stock Options (TSM)", "0.56M", "5.202M options @ $242.81 WAEP (FY25 10-K Note 18)"],
        ["Fully Diluted Shares Outstanding (TSM, M)", "264.66M", "Treasury Stock Method"],
        ["Current Market Capitalization (E)", "$72,018.8M", "$272.12 x 264.66M TSM Diluted Shares"],
        ["Plus: Total Gross Debt (D = $2,293M ST + $28,849M LT)", "$31,142.0M", "Q3 2026 Form 10-Q Consolidated Balance Sheet"],
        ["Plus: Preferred Stock (P)", "$0.0M", "Q3 2026 Form 10-Q Consolidated Balance Sheet"],
        ["Plus: Non-Controlling Interest (Book Basis)", "$339.0M", "Q3 2026 Form 10-Q Consolidated Balance Sheet"],
        ["Less: Unrestricted Parent & Non-Regulated Cash ONLY", "($1,200.0M)", "Q3 2026 10-Q p. 41 ($6,095M reg. cash/STI EXCLUDED)"],
        ["Current Enterprise Value (Institutional Basis)", "$102,299.8M", "Market Cap + Gross Debt + Pref + NCI - Parent Cash"],
    ]
    add_styled_table(
        doc,
        ["Capital Structure & EV Bridge Component", "Amount", "Primary Source / Institutional Basis"],
        cap_rows,
        col_widths=[2.95, 1.15, 2.90],
        right_align_from=1,
        bold_rows={4, 5, 10},
        highlight_rows={5, 10},
        font_size=7.7,
        pad_v=22,
        caption="Table 7 - Institutional Capital Structure & Enterprise-to-Equity Bridge (As of 2026-11-27)",
        source="The Cigna Group Q3 2026 Form 10-Q (filed 2026-11-05), FY2025 Form 10-K (Note 18), CI_Financial_Model_2026-11-30.xlsx (DCF tab).",
    )

    # 4.3 DCF Analysis (WACC, Explicit UFCF, TV Diagnostic, Waterfall, 5x5 Sensitivity)
    add_heading(doc, "4.3 Discounted Cash Flow (DCF) Analysis", level=2)
    add_body_p(
        doc,
        "**Gross-Capitalization WACC Build (8.47%):** Following institutional gross-capitalization (`E + D + P`) weighting (excluding NCI from parent WACC weights while deducting NCI in the equity bridge and deducting ongoing Ascent GPO minority cash distributions from explicit UFCF), we derive a **WACC of 8.47%** (`8.468%`) anchored to the `2026-11-27` 10-Year U.S. Treasury yield (`4.94%`), an institutional `5.50%` Equity Risk Premium, and a fundamental `0.95` equity beta (explicitly rejecting raw 5-year historical beta of `0.25`, which understates PBM regulatory and leverage risk).",
    )

    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury ^TNX)", "Rf", fmt_pct(ws_wacc.cell(6, 3).value, 2), "US 10Y Treasury close 4.936% on 2026-11-27"],
        ["Equity Risk Premium (US Large-Cap)", "ERP", fmt_pct(ws_wacc.cell(7, 3).value, 2), "Institutional US ERP (Kroll/Damodaran) [ASSUMPTION]"],
        ["Adjusted Fundamental Equity Beta", "β", fmt_num(ws_wacc.cell(8, 3).value, 2), "Fundamental PBM/leverage-adjusted beta [ASSUMPTION]"],
        ["Cost of Equity (CAPM = Rf + β x ERP)", "Ke", fmt_pct(ws_wacc.cell(9, 3).value, 2), "4.94% + 0.95 x 5.50% = 10.17%"],
        ["Pre-Tax Cost of Debt (10Y Senior Unsecured)", "Kd", fmt_pct(ws_wacc.cell(12, 3).value, 2), "4.94% UST + ~96 bps BBB+/Baa1 spread [ASSUMPTION]"],
        ["Marginal Corporate Tax Rate", "t", fmt_pct(ws_wacc.cell(13, 3).value, 2), "21.0% federal + ~2.0% state statutory (10-K Note 21)"],
        ["After-Tax Cost of Debt = Kd x (1 - t)", "Kd(at)", fmt_pct(ws_wacc.cell(14, 3).value, 2), "5.90% x (1 - 23.0%) = 4.54%"],
        ["Equity Weight (E / [E + D + P])", "We", fmt_pct(ws_wacc.cell(22, 3).value, 2), "$72,018.8M / $103,160.8M Gross Cap"],
        ["Gross Debt Weight (D / [E + D + P])", "Wd", fmt_pct(ws_wacc.cell(23, 3).value, 2), "$31,142.0M / $103,160.8M (Preferred = 0.00%)"],
        ["Weighted Average Cost of Capital (WACC)", "WACC", fmt_pct(ws_wacc.cell(30, 3).value, 2), "69.81% x 10.17% + 30.19% x 4.54% = 8.47%"],
    ]
    add_styled_table(
        doc,
        ["WACC Component", "Symbol", "Value", "Primary Source & Institutional Rationale"],
        wacc_rows,
        col_widths=[2.40, 0.65, 0.80, 3.15],
        right_align_from=2,
        bold_rows={3, 6, 9},
        highlight_rows={9},
        font_size=7.6,
        pad_v=21,
        caption="Table 8 - Gross-Capitalization WACC Build (WACC = 8.47%)",
        source="CI_Financial_Model_2026-11-30.xlsx (WACC tab), Yahoo Finance (^TNX 2026-11-27), Q3 2026 Form 10-Q.",
    )

    # Explicit UFCF Table
    ufcf_rows = []
    ufcf_spec = [
        (23, "Consolidated GAAP Revenue", "usd"),
        (24, "GAAP Operating Income (EBIT — SBC Expensed)", "usd"),
        (25, "  GAAP EBIT Margin (%)", "pct"),
        (26, "Less: Cash Taxes on EBIT (23.0% Marginal Rate)", "usd"),
        (27, "Net Operating Profit After Tax (NOPAT)", "usd"),
        (28, "Plus: Total Depreciation & Amortization", "usd"),
        (29, "Memo: GAAP EBITDA (EBIT + D&A)", "usd"),
        (30, "Less: Capital Expenditures (PP&E & Software)", "usd"),
        (31, "Less: ΔNWC, Statutory/Tax-Credit Reinv. & NCI Dist.", "usd"),
        (32, "Unlevered Free Cash Flow (UFCF)", "usd"),
        (34, "Mid-Year Discount Period (t - 0.5)", "num1"),
        (35, "Discount Factor (WACC = 8.47%)", "num4"),
        (36, "Present Value of Explicit UFCF ($M)", "usd"),
    ]
    for r_i, lbl, kind in ufcf_spec:
        vals = [ws_dcf.cell(r_i, c).value for c in range(2, 8)]
        if kind == "usd":
            ufcf_rows.append([lbl] + [fmt_num(x, 0, "$") for x in vals])
        elif kind == "pct":
            ufcf_rows.append([lbl] + [fmt_pct(x, 1) for x in vals])
        elif kind == "num1":
            ufcf_rows.append([lbl] + [fmt_num(x, 1) for x in vals])
        else:
            ufcf_rows.append([lbl] + [fmt_num(x, 4) for x in vals])

    add_styled_table(
        doc,
        ["Base Case Explicit UFCF Schedule ($M)", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        ufcf_rows,
        col_widths=[2.74] + [0.71] * 6,
        right_align_from=1,
        bold_rows={1, 4, 6, 9, 12},
        highlight_rows={9, 12},
        font_size=7.5,
        pad_v=21,
        caption="Table 9 - Explicit 5-Year Unlevered Free Cash Flow (UFCF) & Mid-Year Discounting Schedule",
        source="CI_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case). Row 31 explicitly deducts ~$720M/yr Ascent NCI cash distributions [ASSUMPTION].",
    )

    add_body_p(
        doc,
        "**Terminal Value, Diagnostic Disclosure (TV% of EV = 76.0%) & Exit Multiple Cross-Check:** Discounting explicit FY2026E–FY2030E UFCF at mid-year (`0.5` to `4.5` years) produces **$35,604.8 million** in PV of explicit cash flows. Under our primary **Perpetuity Growth Method (`g = 2.25%`, strictly `<= 3.5%` GDP ceiling and `< WACC`, mid-year `N - 0.5 = 4.5` discounting)**, undiscounted terminal value equals `$162,156.8 million` (implying `10.75x` FY2030E EBITDA — consistent with Core MCO/PBM peer median `10.9x`), discounting to `$112,481.4 million` in PV and yielding **$148,086.2 million in Implied EV**. Bridging cleanly to equity (`-$31,142M` Gross Debt, `-$339M` NCI, `+$1,200M` Unrestricted Parent Cash) yields **$117,805.2 million in Implied Equity Value, or $445.12 per diluted share (+63.6% vs. spot)**.",
    )
    add_callout_box(
        doc,
        "TERMINAL VALUE DIAGNOSTIC DISCLOSURE (TV % OF EV = 76.0% vs. 50%–70% MATURE BENCHMARK)",
        "Terminal value accounts for 76.0% of Enterprise Value under the Perpetuity Growth method (70.6% under Exit Multiple), modestly above the 50%–70% mature-company diagnostic range. Rather than artificially tuning WACC or terminal growth to clear this informational diagnostic, we retain our fundamental assumptions (8.47% WACC, 2.25% g) and note that the elevated TV weight reflects the modeled 2026–2028 PBS rebate-free margin trough suppressing Years 1–3 cash flows ahead of post-reform Specialty & Commercial normalization in Years 4–5. Cross-checking via an 8.5x Exit EBITDA Multiple discounted strictly at end-of-year (N = 5.0) yields $342.85/share (+26.0% upside), reinforcing significant intrinsic undervaluation.",
        fill_hex=GREY_HEX,
    )

    add_chart(
        doc,
        "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 18 - DCF Enterprise-to-Equity Value Bridge Waterfall ($B & Implied Value Per Diluted Share)",
        "CI_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case: 8.47% WACC, 2.25% g, $1.2B Parent Cash Only).",
    )

    # 5x5 Sensitivity Table
    sens_hdrs = ["WACC \\ Terminal Growth (g)", "1.25%", "1.75%", "2.25% (Base)", "2.75%", "3.25%"]
    sens_rows = []
    for r_i in range(59, 64):
        w_lbl = f"{ws_dcf.cell(r_i, 1).value} ({float(ws_dcf.cell(r_i, 2).value)*100:.2f}%)"
        vals = [fmt_num(ws_dcf.cell(r_i, c).value, 2, "$") for c in range(3, 8)]
        sens_rows.append([w_lbl] + vals)

    add_styled_table(
        doc,
        sens_hdrs,
        sens_rows,
        col_widths=[2.00, 1.00, 1.00, 1.00, 1.00, 1.00],
        right_align_from=1,
        bold_rows={2},
        highlight_rows={2},
        font_size=7.9,
        pad_v=24,
        caption="Table 10 - Live-Formula 5x5 DCF Sensitivity Matrix (WACC x Terminal Growth g, $/Diluted Share)",
        source="CI_Financial_Model_2026-11-30.xlsx (DCF!C59:G63 live SUMPRODUCT matrix; center cell $445.12 reconciles $0.00 to Base DCF). Even at 9.47% WACC / 1.25% g, implied value is $322.67 (+18.6% vs. spot).",
    )

    add_chart(
        doc,
        "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 19 - DCF 5x5 Valuation Sensitivity Heatmap (WACC +/-100 bps vs. Terminal Growth g +/-100 bps, $/Share)",
        "CI_Financial_Model_2026-11-30.xlsx (DCF!C59:G63 live sensitivity grid, centered at 8.47% WACC & 2.25% g).",
    )

    # 4.4 Comparable Company Analysis (9 Peers + Mandatory Stat Summary)
    add_heading(doc, "4.4 Comparable Company Analysis (9 Public Peers)", level=2)
    add_body_p(
        doc,
        "We benchmark Cigna against **9 public healthcare peers** spanning Diversified Managed Care/PBMs (`UNH`, `ELV`, `CVS`), Government-Focused MCOs (`HUM`, `CNC`, `MOH`), and Specialty Pharmaceutical Distributors (`MCK`, `COR`, `CAH`), synchronized to `2026-11-27` closing market prices. Despite delivering a superior **`4.4%` LTM GAAP EBITDA margin** (more than double the `2.0%` all-peer median and above `ELV`'s `4.3%` and `CVS`'s `4.1%`) alongside zero Medicare Advantage, Medicaid, or post-2026 ACA IFP risk, Cigna trades at just **`8.1x` LTM EV/EBITDA** (vs. `10.9x` Core 6 MCO/PBM median and `12.5x` all-peer median) and **`9.1x` Forward P/E** on our trough FY2027E Adjusted EPS (`8.8x` FY2026E Adj. EPS vs. `14.0x` Core MCO/PBM median and `16.3x` all-peer median).",
    )

    cc_hdrs = ["Company", "Ticker", "Price", "Mkt Cap ($M)", "EV ($M)", "LTM Rev ($M)", "EBITDA %", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    cc_rows = []
    # Subject CI (row 6), 9 peers (rows 8-16), stats (rows 18-23)
    for r_i in [6] + list(range(8, 17)) + list(range(18, 24)):
        name = str(ws_cc.cell(r_i, 1).value)
        if name.startswith("Median — Core 6"):
            name = "Median — Core 6 MCO/PBM Peers"
        tkr = str(ws_cc.cell(r_i, 2).value or "—")
        pr = fmt_num(ws_cc.cell(r_i, 4).value, 2, "$") if r_i <= 16 else "—"
        mc = fmt_num(ws_cc.cell(r_i, 5).value, 0, "$") if r_i <= 16 else "—"
        ev_v = fmt_num(ws_cc.cell(r_i, 6).value, 0, "$") if r_i <= 16 else "—"
        rev_v = fmt_num(ws_cc.cell(r_i, 7).value, 0, "$") if r_i <= 16 else "—"
        ebm = fmt_pct(ws_cc.cell(r_i, 9).value, 1)
        evr = fmt_mult(ws_cc.cell(r_i, 12).value, 1)
        eve = fmt_mult(ws_cc.cell(r_i, 13).value, 1)
        fpe = fmt_mult(ws_cc.cell(r_i, 14).value, 1)
        cc_rows.append([name, tkr, pr, mc, ev_v, rev_v, ebm, evr, eve, fpe])

    add_styled_table(
        doc,
        cc_hdrs,
        cc_rows,
        col_widths=[1.72, 0.48, 0.58, 0.72, 0.72, 0.74, 0.54, 0.46, 0.54, 0.50],
        right_align_from=2,
        bold_rows={0, 12, 15},
        highlight_rows={0, 12, 15},
        subhdr_rows={10, 11, 13, 14},
        font_size=7.0,
        pad_v=19,
        caption="Table 11 - Public Comparable Company Trading Multiples & Statistical Summary (As of 2026-11-27 Close)",
        source="CI_Financial_Model_2026-11-30.xlsx (Comparable Companies tab), Yahoo Finance 2026-11-27 close & LTM/consensus financials. CI Fwd P/E based on trough FY2027E Adj. EPS ($30.01).",
    )

    add_body_p(
        doc,
        "**Target Multiple Selection (`[ASSUMPTION]`):** To respect lingering ERISA rebate-free transition uncertainty rather than assuming immediate parity with peers, we apply a conservative **`10.5x` Base Forward P/E** (`9.0x` Low / `12.0x` High — a `~25%` discount to Core MCO/PBM peers at `14.0x` and `~36%` discount to all 9 peers at `16.3x`) to trough FY2027E Adjusted EPS (`$30.01`), deriving **`$315.08/share`** (`$270.06–$360.09`). Similarly, we apply **`9.25x` Base NTM EV/EBITDA** (`8.0x–10.5x`, sitting between `ELV` at `8.9x` and `CVS` at `9.6x` and well below the `10.9x` Core MCO/PBM median) to FY2027E GAAP EBITDA (`$12,727M`) bridged via `$30,281M` Net Debt + NCI (`$1.2B` parent cash only), deriving **`$330.41/share`** (`$270.30–$390.52`). Precedent M&A transactions receive **`0%` weight** given entrenched federal antitrust barriers in managed care and PBMs.",
    )

    add_chart(
        doc,
        "chart_30_comps_ebitda_margin_vs_multiple.png",
        "Figure 20 - Comparable Companies Regression: LTM GAAP EBITDA Margin (%) vs. EV / LTM EBITDA Multiple",
        "CI_Financial_Model_2026-11-30.xlsx (Comparable Companies tab), Yahoo Finance (2026-11-27 close).",
    )
    add_chart(
        doc,
        "chart_31_peer_forward_pe_comparison.png",
        "Figure 21 - Forward P/E Multiple Comparison: The Cigna Group vs. 9 Managed Care, PBM & Specialty Distribution Peers",
        "CI_Financial_Model_2026-11-30.xlsx (Comparable Companies tab), Yahoo Finance (2026-11-27 close).",
    )

    # 4.5 Valuation Football Field, Catalysts & Risks to Target
    add_heading(doc, "4.5 Valuation Football Field, Catalysts & Risks to Price Target", level=2)
    add_chart(
        doc,
        "chart_32_valuation_football_field.png",
        "Figure 22 - The Cigna Group Valuation Football Field Across Six Benchmarks vs. Spot ($272.12) & 12M Target ($384.00)",
        "CI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), Yahoo Finance 52-week range & 25-analyst consensus as of 2026-11-27.",
    )

    ff_rows = []
    for r_i in range(31, 37):
        ff_rows.append([
            str(ws_vs.cell(r_i, 1).value),
            fmt_num(ws_vs.cell(r_i, 2).value, 2, "$"),
            fmt_num(ws_vs.cell(r_i, 3).value, 2, "$"),
            fmt_num(ws_vs.cell(r_i, 4).value, 2, "$"),
            fmt_num(ws_vs.cell(r_i, 5).value, 2, "$"),
            str(ws_vs.cell(r_i, 6).value or ""),
        ])
    add_styled_table(
        doc,
        ["Valuation Benchmark", "Low ($/sh)", "Mid / Base", "High ($/sh)", "Spread ($)", "Basis / Notes"],
        ff_rows,
        col_widths=[2.15, 0.72, 0.74, 0.72, 0.67, 2.00],
        right_align_from=1,
        bold_rows={5},
        highlight_rows={5},
        font_size=7.4,
        pad_v=21,
        caption="Table 12 - Valuation Football Field Summary Table (Implied Price Per Share)",
        source="CI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), Yahoo Finance (2026-11-27).",
    )

    if "6. Key Catalysts & Valuation Risks" in val_secs:
        render_markdown_block(doc, val_secs["6. Key Catalysts & Valuation Risks"])


# ---------------------------------------------------------------------------
# Appendices A, B, C (Extended Tables, Hyperlinked References, Mandatory Disclosures)
# ---------------------------------------------------------------------------

def build_appendices(doc: Document, sheets: dict[str, Any]) -> None:
    doc.add_page_break()
    ws_is = sheets["Income Statement"]
    ws_bs = sheets["Balance Sheet"]
    ws_cf = sheets["Cash Flow Statement"]

    add_heading(doc, "Appendix A: Extended Historical & Projected Financial Statements", level=1)
    add_body_p(
        doc,
        "The extended schedules below reconcile 100% directly to our audited 9-tab workbook (`CI_Financial_Model_2026-11-30.xlsx`, `1,447` live formulas, `0` errors, `0` uncached formulas, Balance Sheet Check `= $0.00` across all historical and projected periods). Historical FY2021A–FY2025A and Q3/LTM 2026A figures tie directly to SEC EDGAR Form 10-K and Form 10-Q filings; forward FY2026E–FY2030E figures represent Base Case (`Case = 2`) estimates `[ASSUMPTION]`.",
        size=8.8,
    )

    # Full 11-column headers (cols 2..12)
    all_cols = list(range(2, 13))
    short_hdrs_is = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    short_hdrs_bs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    # A.1 Extended Income Statement (11 periods)
    ext_is_spec = [
        (6, "Pharmacy revenues", "usd"),
        (7, "Premiums", "usd"),
        (8, "Fees and other revenues", "usd"),
        (9, "Net investment income", "usd"),
        (10, "Total GAAP Revenues", "usd"),
        (12, "Pharmacy & other service costs", "usd"),
        (13, "Medical costs & benefit exp.", "usd"),
        (14, "SG&A expenses (incl. SBC)", "usd"),
        (15, "Amort. of acquired intangibles", "usd"),
        (17, "GAAP Operating Income (EBIT)", "usd"),
        (20, "Memo: GAAP EBITDA", "usd"),
        (23, "Interest expense & other", "usd"),
        (26, "Income Before Taxes (EBT)", "usd"),
        (27, "Income Tax Expense", "usd"),
        (31, "Shareholders' Net Income (GAAP)", "usd"),
        (37, "GAAP Diluted EPS ($)", "eps"),
        (46, "Adj. Income from Ops (Non-GAAP)", "usd"),
        (47, "Adjusted Diluted EPS ($)", "eps"),
    ]
    ext_is_rows = []
    for r_i, lbl, kind in ext_is_spec:
        vals = [ws_is.cell(r_i, c).value for c in all_cols]
        if kind == "usd":
            ext_is_rows.append([lbl] + [fmt_num(x, 0) for x in vals])
        else:
            ext_is_rows.append([lbl] + [fmt_num(x, 2, "$") for x in vals])

    add_styled_table(
        doc,
        ["Income Statement ($M, /sh)"] + short_hdrs_is,
        ext_is_rows,
        col_widths=[1.72] + [0.48] * 11,
        right_align_from=1,
        bold_rows={4, 9, 10, 14, 15, 16, 17},
        highlight_rows={4, 9, 17},
        font_size=6.6,
        pad_v=18,
        caption="Appendix Table A-1 - Full Consolidated Income Statement & Non-GAAP Reconciliation (FY2021A–FY2030E)",
        source="CI_Financial_Model_2026-11-30.xlsx (Income Statement tab); FY2023–FY2025 10-K & Q3 2026 10-Q. Forecasts [ASSUMPTION].",
    )

    # A.2 Extended Balance Sheet (11 periods)
    ext_bs_spec = [
        (6, "Cash & cash equivalents", "usd"),
        (7, "Short-term investments", "usd"),
        (8, "Accounts receivable, net", "usd"),
        (9, "Inventories", "usd"),
        (11, "Total Current Assets", "usd"),
        (12, "Long-term investments", "usd"),
        (14, "Property & equipment, net", "usd"),
        (15, "Goodwill", "usd"),
        (16, "Other intangible assets, net", "usd"),
        (19, "TOTAL ASSETS", "usd"),
        (23, "Pharmacy & service costs pay.", "usd"),
        (26, "Short-term debt", "usd"),
        (27, "Total Current Liabilities", "usd"),
        (31, "Long-term debt", "usd"),
        (33, "TOTAL LIABILITIES", "usd"),
        (42, "Total Shareholders' Equity", "usd"),
        (43, "Noncontrolling interests", "usd"),
        (44, "Total Equity", "usd"),
        (45, "TOTAL LIABILITIES AND EQUITY", "usd"),
        (46, "Balance Sheet Check (= 0.00)", "usd"),
    ]
    ext_bs_rows = []
    for r_i, lbl, kind in ext_bs_spec:
        vals = [ws_bs.cell(r_i, c).value for c in all_cols]
        ext_bs_rows.append([lbl] + [fmt_num(x, 0) for x in vals])

    add_styled_table(
        doc,
        ["Balance Sheet ($M)"] + short_hdrs_bs,
        ext_bs_rows,
        col_widths=[1.72] + [0.48] * 11,
        right_align_from=1,
        bold_rows={4, 9, 12, 14, 15, 17, 18, 19},
        highlight_rows={9, 18, 19},
        font_size=6.6,
        pad_v=18,
        caption="Appendix Table A-2 - Full Consolidated Balance Sheet (FY2021A–FY2030E, Balance Check = $0.00)",
        source="CI_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); FY2023–FY2025 10-K & Q3 2026 10-Q. Forecasts [ASSUMPTION].",
    )

    # A.3 Extended Cash Flow Statement (11 periods)
    ext_cf_spec = [
        (6, "Consolidated Net Income"),
        (7, "Depreciation & amortization"),
        (8, "Stock-based compensation"),
        (10, "Changes in working capital"),
        (12, "Operating Cash Flow (CFO)"),
        (15, "Capital expenditures"),
        (16, "Net inv. & tax-credit reinv."),
        (18, "Investing Cash Flow (CFI)"),
        (19, "Levered FCF (CFO - CapEx)"),
        (23, "Net debt issuance / (repay.)"),
        (24, "Share repurchases"),
        (25, "Common dividends paid"),
        (27, "NCI distributions & other"),
        (28, "Financing Cash Flow (CFF)"),
        (30, "Ending Cash & Equivalents"),
        (31, "CF vs. BS Cash Check (= 0.00)"),
    ]
    ext_cf_rows = []
    for r_i, lbl in ext_cf_spec:
        vals = [ws_cf.cell(r_i, c).value for c in all_cols]
        ext_cf_rows.append([lbl] + [fmt_num(x, 0) for x in vals])

    add_styled_table(
        doc,
        ["Cash Flow Statement ($M)"] + short_hdrs_is,
        ext_cf_rows,
        col_widths=[1.72] + [0.48] * 11,
        right_align_from=1,
        bold_rows={4, 7, 8, 13, 14, 15},
        highlight_rows={4, 8, 15},
        font_size=6.6,
        pad_v=18,
        caption="Appendix Table A-3 - Full Consolidated Cash Flow Statement & Tie-Out Check (FY2021A–FY2030E)",
        source="CI_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); FY2023–FY2025 10-K & Q3 2026 10-Q. Forecasts [ASSUMPTION].",
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    doc.add_page_break()
    add_heading(doc, "Appendix B: Data Sources & References", level=1)
    add_body_p(
        doc,
        "All historical financial statements, segment disclosures, customer counts, statutory capital figures, governance biographies, and legal/regulatory events cited in this draft initiation report are sourced directly from primary U.S. Securities and Exchange Commission (SEC) EDGAR filings and synchronized `2026-11-27` market data. All public URLs below are formatted as clickable external links:",
        size=9.0,
    )

    sec_refs = [
        (
            "The Cigna Group — FY2025 Form 10-K (Fiscal Year Ended Dec 31, 2025; filed 2026-02-26; Acc. 0001739940-26-000006)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000173994026000006/ci-20251231.htm",
        ),
        (
            "The Cigna Group — Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; filed 2026-11-05; Acc. 0001739940-26-000071)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000173994026000071/ci-20260930.htm",
        ),
        (
            "The Cigna Group — Q3 2026 Earnings Release (Form 8-K, Ex. 99.1; filed 2026-11-05; Acc. 0001140361-26-042030)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000114036126042030/ef20084818_ex99-1.htm",
        ),
        (
            "The Cigna Group — Q4 & FY2025 Earnings Release (Form 8-K, Ex. 99.1; filed 2026-02-05; Acc. 0001140361-26-003768)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000114036126003768/ef20064751_ex99-1.htm",
        ),
        (
            "The Cigna Group — 2026 Definitive Proxy Statement (Form DEF 14A; filed 2026-03-13; Acc. 0001739940-26-000023)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000173994026000023/ci-20260312.htm",
        ),
        (
            "The Cigna Group — Form 8-K (CEO Succession: Brian C. Evanko & David M. Cordani; filed 2026-03-03)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000114036126007450/ef20066976_8k.htm",
        ),
        (
            "The Cigna Group — Form 8-K (Investor Day & Long-Term 10%–14% Adjusted EPS Target; filed 2026-09-30)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000114036126038056/ef20082869_8k.htm",
        ),
        (
            "The Cigna Group — Form 8-K (Board Retirement of Donna F. Zarcone; filed 2026-10-09)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000114036126039271/ef20083475_8k.htm",
        ),
        (
            "The Cigna Group — FY2023 Form 10-K (FY2021–FY2022 Historical Financials; filed 2024-02-29; Acc. 0001739940-24-000005)",
            "SEC EDGAR Filing Link",
            "https://www.sec.gov/Archives/edgar/data/1739940/000173994024000005/ci-20231231.htm",
        ),
        (
            "SEC EDGAR XBRL CompanyFacts API (CIK 0001739940; accessed 2026-11-30)",
            "SEC XBRL JSON Feed",
            "https://data.sec.gov/api/xbrl/companyfacts/CIK0001739940.json",
        ),
    ]

    add_heading(doc, "B.1 Primary SEC EDGAR Filings", level=2)
    for idx, (desc, link_lbl, url) in enumerate(sec_refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.16)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.08
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.5)
        r_num.font.bold = True
        r_num.font.color.rgb = NAVY_RGB
        r_d = p.add_run(f"{desc} — ")
        r_d.font.name = "Calibri"
        r_d.font.size = Pt(8.5)
        r_d.font.color.rgb = DARK_RGB
        add_hyperlink(p, link_lbl, url, font_size=8.5)

    add_heading(doc, "B.2 Market Data, Peer Benchmarks & Industry Sources", level=2)
    add_bullet_p(
        doc,
        "**Market Prices, Benchmarks & 10Y Treasury Yield (Yahoo Finance, 2026-11-27 Close):** Closing share prices, 52-week ranges, 24-month total-return series for CI, Health Care Select Sector SPDR (`XLV`), and S&P 500 (`^GSPC`), 10-Year U.S. Treasury Yield (`^TNX = 4.936%`), Wall Street consensus target range (`25` analysts: `$304–$400`, mean `$344.40`), and LTM/forward peer metrics for `UNH`, `ELV`, `CVS`, `HUM`, `CNC`, `MOH`, `MCK`, `COR`, and `CAH`.",
        size=8.6,
    )
    add_bullet_p(
        doc,
        "**CMS National Health Expenditure (NHE) Actuary Projections & Statutory Citations:** U.S. health expenditure sizing, specialty pharmaceutical share, and federal statutory references to the Consolidated Appropriations Act of 2026 and Inflation Reduction Act (IRA) as disclosed in Cigna's FY2025 Form 10-K (Item 1 & Item 1A). Institutional market data feeds (FactSet, Bloomberg, S&P Capital IQ) are noted as subscription required where referenced as industry benchmarks.",
        size=8.6,
    )

    # Appendix C: Disclosures & Important Disclaimers (MANDATORY)
    add_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)

    add_callout_box(
        doc,
        "DRAFT STATUS NOTICE — INTERNAL ANALYST REVIEW ONLY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This document is an unapproved internal equity research draft prepared with AI assistance for internal workflow evaluation and has NOT been reviewed, verified, or signed off by a licensed research analyst, supervisory analyst, or compliance officer. It must not be distributed externally, emailed to clients, published, or relied upon to execute securities transactions.",
        fill_hex=DRAFT_BG_HEX,
    )

    add_heading(doc, "C.1 Not Investment Advice / No Solicitation", level=2)
    add_body_p(
        doc,
        "This draft report is provided strictly for internal informational and analytical review purposes. Nothing contained herein constitutes personalized investment advice, legal or tax advice, a recommendation to buy, sell, or hold any security, or a solicitation or offer to buy or sell any financial instrument. Any investment decision requires independent judgment, verification of primary filings, and evaluation of individual risk tolerances and portfolio objectives.",
        size=8.6,
    )

    add_heading(doc, "C.2 Data Integrity, GAAP vs. Non-GAAP & Assumption Methodology", level=2)
    add_body_p(
        doc,
        "Historical financial figures are extracted directly from The Cigna Group's SEC Form 10-K, Form 10-Q, Form DEF 14A, and Form 8-K filings cited throughout this report. All forward financial projections, scenario weights, discount rates, and target valuation multiples represent illustrative internal draft estimates labeled [ASSUMPTION] subject to human analyst review and modification. Any unverified figure or unavailable disclosure is explicitly labeled [UNSOURCED] or documented as N/D (not disclosed in primary filings). US GAAP figures (including GAAP Operating Income, GAAP EBITDA with Stock-Based Compensation strictly expensed, and GAAP Diluted EPS) are explicitly separated from and reconciled to management's Non-GAAP Adjusted Income from Operations and Adjusted Diluted EPS.",
        size=8.6,
    )

    add_heading(doc, "C.3 Standardized Investment Rating Definitions", level=2)
    rating_def_rows = [
        ["Buy", ">= +15.0% expected 12-month price return", "CI Rating: BUY ($384.00 Target = +41.1% vs. $272.12 Spot)"],
        ["Hold", "-10.0% to +15.0% expected 12-month price return", "Risk-reward balanced within fair value corridor"],
        ["Sell", "<= -10.0% expected 12-month price return", "Material downside risk relative to intrinsic & peer valuation"],
    ]
    add_styled_table(
        doc,
        ["Rating", "12-Month Expected Return Threshold", "Application to Subject Coverage"],
        rating_def_rows,
        col_widths=[0.90, 2.55, 3.55],
        right_align_from=99,
        bold_rows={0},
        highlight_rows={0},
        font_size=8.0,
        pad_v=22,
    )

    add_heading(doc, "C.4 Analyst & Supervisory Review Sign-Off Block", level=2)
    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Human Review"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending Approval"],
        ["Compliance / Disclosure Sign-Off", "[COMPLIANCE REVIEW — PENDING]", "Not Cleared for External Distribution"],
        ["Draft Assembly Date / Review Date", "2026-11-30 / [DATE]", "Market Anchor: 2026-11-27 Close ($272.12)"],
    ]
    add_styled_table(
        doc,
        ["Review Role", "Assigned Signatory Placeholder", "Approval Status"],
        signoff_rows,
        col_widths=[2.30, 2.50, 2.20],
        right_align_from=99,
        bold_rows={0, 1},
        font_size=8.1,
        pad_v=24,
    )


# ---------------------------------------------------------------------------
# Main Assembly Entrypoint
# ---------------------------------------------------------------------------

def build_document() -> None:
    sheets = load_model()
    res_secs = extract_md_sections(RES_MD.read_text(encoding="utf-8"))
    val_secs = extract_md_sections(VAL_MD.read_text(encoding="utf-8"))
    thesis_secs = extract_md_sections(THESIS_MD.read_text(encoding="utf-8"))

    doc = Document()

    # Global Normal font = Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = DARK_RGB

    # Page margins (US Letter: 8.5" x 11.0", usable width = 7.0")
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.60)
    section.bottom_margin = Inches(0.60)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True

    # Configure Running Header (Pages 2+)
    hdr = section.header
    p_hdr = hdr.paragraphs[0]
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_hdr.paragraph_format.space_after = Pt(2)
    r_h = p_hdr.add_run(
        "INITIATING COVERAGE  |  THE CIGNA GROUP (NYSE: CI)  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY"
    )
    r_h.font.name = "Calibri"
    r_h.font.size = Pt(7.8)
    r_h.font.bold = True
    r_h.font.color.rgb = NAVY_RGB

    # Configure Running Footer (Pages 2+ AND Page 1)
    for ftr in (section.first_page_footer, section.footer):
        p_f = ftr.paragraphs[0]
        p_f.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_f.paragraph_format.space_before = Pt(2)
        p_f.paragraph_format.space_after = Pt(0)
        rf_l = p_f.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        rf_l.font.name = "Calibri"
        rf_l.font.size = Pt(7.5)
        rf_l.font.italic = True
        rf_l.font.color.rgb = MUTED_RGB
        r_pg = p_f.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        rf_m = p_f.add_run(" of ")
        rf_m.font.name = "Calibri"
        rf_m.font.size = Pt(7.5)
        rf_m.font.color.rgb = MUTED_RGB
        r_np = p_f.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.5)
        r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # Assemble all sections in canonical institutional order
    build_page_1(doc, sheets)
    build_page_2_toc(doc)
    build_section_1_thesis_and_risks(doc, thesis_secs, res_secs)
    build_section_2_company_101(doc, res_secs)
    build_section_3_financials(doc, sheets)
    build_section_4_valuation(doc, sheets, val_secs)
    build_appendices(doc, sheets)

    doc.save(DOCX_OUT)
    print(f"Successfully assembled {DOCX_OUT} ({DOCX_OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_document()

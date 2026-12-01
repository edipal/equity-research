#!/usr/bin/env python3
"""
Programmatic Institutional Initiation Report Builder — Vertiv Holdings Co (NYSE: VRT)
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Reads reconciled cached values directly from VRT_Financial_Model_2026-11-30.xlsx (data_only=True),
incorporates Task 1 prose verbatim (converted cleanly to native Word styles with zero raw markdown),
embeds all 23 verified 300 DPI PNG charts (<= 6.0" width), and appends mandatory Data Sources
(clickable hyperlinks) and Disclosures & Important Disclaimers.
"""

from __future__ import annotations

import json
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

# ---------------------------------------------------------------------------
# Paths & Constants
# ---------------------------------------------------------------------------
ROOT = Path("/home/antigravity/edipal/equity-research")
VRT_DIR = ROOT / "research" / "companies" / "VRT"
MODEL_PATH = VRT_DIR / "models" / "VRT_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = VRT_DIR / "reports" / "VRT_Research_Document_2026-11-30.md"
VALUATION_MD = VRT_DIR / "reports" / "VRT_Valuation_Analysis_2026-11-30.md"
THESIS_MD = VRT_DIR / "thesis.md"
SNAP_PATH = VRT_DIR / "data" / "model_snapshot.json"
CHARTS_DIR = VRT_DIR / "reports" / "charts"
OUT_DOCX = VRT_DIR / "reports" / "VRT_Initiation_Report_2026-11-30.docx"

# Institutional Palette (Calibri + Navy/Steel Blue/Slate)
NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
TINT_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FB"
LIGHT_GREY_HEX = "F2F2F2"
BORDER_HEX = "BFBFBF"
RED_HEX = "C00000"
AMBER_BG_HEX = "FFF2CC"
AMBER_BORDER_HEX = "BF9000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
BLUE_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

DRAFT_BANNER = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"

# ---------------------------------------------------------------------------
# Load Verified Data
# ---------------------------------------------------------------------------
WB = openpyxl.load_workbook(MODEL_PATH, data_only=True)
SNAP = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
RESEARCH_TEXT = RESEARCH_MD.read_text(encoding="utf-8")
VALUATION_TEXT = VALUATION_MD.read_text(encoding="utf-8")
THESIS_TEXT = THESIS_MD.read_text(encoding="utf-8")

# Parse chart_index.txt metadata
CHART_META: dict[str, dict[str, Any]] = {}
for line in (CHARTS_DIR / "chart_index.txt").read_text(encoding="utf-8").splitlines():
    if line.startswith("chart_") and "|" in line:
        parts = [p.strip() for p in line.split("|")]
        fname = parts[0]
        title = parts[1]
        src = parts[4].replace("Source:", "").strip() if len(parts) > 4 else ""
        CHART_META[fname] = {"path": CHARTS_DIR / fname, "caption": title, "source": src}


# ---------------------------------------------------------------------------
# Formatting Helpers
# ---------------------------------------------------------------------------
def fmt_num(val: Any, decimals: int = 1, prefix: str = "", suffix: str = "", parens: bool = True) -> str:
    if val is None or val == "—":
        return "—"
    if isinstance(val, str):
        return val
    v = float(val)
    if abs(v) < 1e-9:
        return f"{prefix}0.{ '0' * decimals }{suffix}" if decimals > 0 else f"{prefix}0{suffix}"
    if v < 0 and parens:
        return f"({prefix}{abs(v):,.{decimals}f}{suffix})"
    return f"{prefix}{v:,.{decimals}f}{suffix}"


def fmt_pct(val: Any, decimals: int = 1, signed: bool = False) -> str:
    if val is None or val == "—":
        return "—"
    if isinstance(val, str):
        return val
    v = float(val) * 100.0
    if signed:
        return f"{v:+.{decimals}f}%"
    return f"{v:.{decimals}f}%"


def fmt_mult(val: Any, decimals: int = 1) -> str:
    if val is None or val == "—":
        return "—"
    if isinstance(val, str):
        return val
    return f"{float(val):,.{decimals}f}x"


def fmt_px(val: Any, decimals: int = 2) -> str:
    if val is None or val == "—":
        return "—"
    if isinstance(val, str):
        return val
    v = float(val)
    if v < 0:
        return f"(${abs(v):,.{decimals}f})"
    return f"${v:,.{decimals}f}"


def cell_val(sheet_name: str, row: int, col: int) -> Any:
    return WB[sheet_name].cell(row, col).value


# ---------------------------------------------------------------------------
# Low-Level python-docx XML Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def set_cell_margins(cell, top: int = 45, bottom: int = 45, left: int = 80, right: int = 80) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def set_table_borders(table, color: str = BORDER_HEX, sz: str = "4", inside_v: bool = False) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    spec = [
        ("top", "single", "8", NAVY_HEX),
        ("bottom", "single", "8", NAVY_HEX),
        ("left", "none", "0", "auto"),
        ("right", "none", "0", "auto"),
        ("insideH", "single", sz, color),
        ("insideV", "single" if inside_v else "none", sz if inside_v else "0", color if inside_v else "auto"),
    ]
    for side, val, width, col in spec:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), width)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), col)
        borders.append(el)
    tbl_pr.append(borders)


def set_box_borders(table, color: str = NAVY_HEX, sz: str = "8") -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "bottom", "left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    for side in ("insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "D9D9D9")
        borders.append(el)
    tbl_pr.append(borders)


def set_borderless_table(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tbl_pr.append(borders)


def prevent_row_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))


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
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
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


def set_paragraph_bottom_border(paragraph, color_hex: str = NAVY_HEX, sz: str = "12") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def set_paragraph_shading(paragraph, fill_hex: str) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    p_pr.append(shd)


# ---------------------------------------------------------------------------
# Clean Inline Markdown -> Word Runs Parser (ZERO raw markdown tokens!)
# ---------------------------------------------------------------------------
TOKEN_RE = re.compile(
    r"(\[[^\]]+\]\(https?://[^)]+\)|https?://[^\s<>)]+|\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*\n]+\*|`[^`]+`)"
)


def clean_plain(text: str) -> str:
    """Strip all markdown markers for plain contexts (table cells, headings)."""
    t = text.replace("\\|", "|")
    t = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", t)
    t = t.replace("***", "").replace("**", "").replace("`", "")
    # Remove single asterisk italics safely (preserve standalone * footnote markers at start/end)
    t = re.sub(r"(?<!\w)\*([^*\n]+)\*(?!\w)", r"\1", t)
    return t.strip()


def add_formatted_runs(
    paragraph,
    text: str,
    font_size: float = 9.5,
    base_color: RGBColor = DARK_RGB,
    base_bold: bool = False,
    base_italic: bool = False,
) -> None:
    """Parse markdown bold/italic/code/links into clean native Word runs."""
    text = text.replace("\\|", "|")
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            chunk = text[pos : m.start()]
            # Clean any stray unmatched markdown tokens
            chunk = chunk.replace("**", "").replace("`", "")
            if chunk:
                r = paragraph.add_run(chunk)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = base_color
                r.bold = base_bold
                r.italic = base_italic

        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lm = re.match(r"\[([^\]]+)\]\((https?://[^)]+)\)", tok)
            if lm:
                add_hyperlink(paragraph, clean_plain(lm.group(1)), lm.group(2), font_size=font_size)
        elif tok.startswith("http://") or tok.startswith("https://"):
            clean_url = tok.rstrip(".,;:")
            trailing = tok[len(clean_url) :]
            add_hyperlink(paragraph, clean_url, clean_url, font_size=font_size)
            if trailing:
                r = paragraph.add_run(trailing)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = base_color
        elif tok.startswith("***") and tok.endswith("***"):
            r = paragraph.add_run(tok[3:-3].replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = True
        elif tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = paragraph.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = paragraph.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = paragraph.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        pos = m.end()

    if pos < len(text):
        tail = text[pos:].replace("**", "").replace("`", "")
        if tail:
            r = paragraph.add_run(tail)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic


# ---------------------------------------------------------------------------
# High-Level Document Components
# ---------------------------------------------------------------------------
def add_section_h1(doc: Document, title: str, page_break_before: bool = False) -> None:
    p = doc.add_paragraph(style="Heading 1")
    if page_break_before:
        p.paragraph_format.page_break_before = True
    p.paragraph_format.space_before = Pt(12 if not page_break_before else 2)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    set_paragraph_bottom_border(p, NAVY_HEX, "10")
    r = p.add_run(clean_plain(title))
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_section_h2(doc: Document, title: str) -> None:
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_plain(title))
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = BLUE_RGB


def add_section_h3(doc: Document, title: str) -> None:
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_plain(title))
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, bullet: str = "• ", indent: float = 0.22, font_size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.11
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)


def add_callout_box(doc: Document, title: str, body: str, fill_hex: str = ZEBRA_HEX, border_hex: str = NAVY_HEX) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.2)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=70, bottom=70, left=120, right=120)
    set_box_borders(tbl, color=border_hex, sz="8")
    prevent_row_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.12
    rt = p.add_run(title + "  ")
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.font.bold = True
    rt.font.color.rgb = NAVY_RGB if border_hex == NAVY_HEX else RGBColor(0x7F, 0x60, 0x00)
    add_formatted_runs(p, body, font_size=9.2)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_cols: set[int] | None = None,
    bold_rows: set[int] | None = None,
    shaded_rows: set[int] | None = None,
    italic_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(clean_plain(caption))
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = NAVY_RGB

    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    if col_widths is None:
        total_w = 7.2
        first_w = max(1.8, total_w * 0.28)
        other_w = (total_w - first_w) / max(ncols - 1, 1)
        col_widths = [first_w] + [other_w] * (ncols - 1)

    right_align_cols = right_align_cols or set(range(1, ncols))
    bold_rows = bold_rows or set()
    shaded_rows = shaded_rows or set()
    italic_rows = italic_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, htext in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_plain(htext))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, rvals in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_bold = i in bold_rows
        is_shaded = i in shaded_rows
        is_italic = i in italic_rows
        fill = TINT_HEX if is_shaded else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j in range(ncols):
            val = rvals[j] if j < len(rvals) else ""
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if fill != "FFFFFF":
                set_cell_shading(cell, fill)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            r = p.add_run(clean_plain(str(val)))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.italic = is_italic
            r.font.color.rgb = NAVY_RGB if (is_bold and is_shaded) else (MUTED_RGB if is_italic else DARK_RGB)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {clean_plain(source)}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart_embed(doc: Document, fname: str, width_in: float = 5.85) -> None:
    meta = CHART_META[fname]
    cap_p = doc.add_paragraph()
    cap_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(meta["caption"])
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(1)
    img_p.paragraph_format.space_after = Pt(1)
    img_p.paragraph_format.keep_with_next = True
    run = img_p.add_run()
    run.add_picture(str(meta["path"]), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    src_p.paragraph_format.space_before = Pt(1)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {meta['source']}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


# ---------------------------------------------------------------------------
# Markdown Section Extractor & Renderer (for verbatim Task 1 prose)
# ---------------------------------------------------------------------------
def extract_md_section(md_text: str, start_heading: str, end_heading: str | None = None) -> str:
    lines = md_text.splitlines()
    start_idx = None
    end_idx = len(lines)
    for idx, ln in enumerate(lines):
        if start_idx is None and ln.strip().startswith(start_heading):
            start_idx = idx + 1
        elif start_idx is not None and end_heading and ln.strip().startswith(end_heading):
            end_idx = idx
            break
    if start_idx is None:
        return ""
    body_lines = lines[start_idx:end_idx]
    # Trim leading/trailing horizontal rules & blanks
    while body_lines and body_lines[0].strip() in ("", "---"):
        body_lines.pop(0)
    while body_lines and body_lines[-1].strip() in ("", "---"):
        body_lines.pop()
    return "\n".join(body_lines)


def render_markdown_block(doc: Document, md_block: str, heading_offset: int = 0) -> None:
    """Convert markdown paragraphs, subheadings, bullets, numbered lists, and tables to native Word."""
    lines = md_block.splitlines()
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue

        # Markdown subheading
        if ln.startswith("### "):
            add_section_h3(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("## "):
            if heading_offset == 0:
                add_section_h2(doc, ln[3:].strip())
            else:
                add_section_h3(doc, ln[3:].strip())
            i += 1
            continue

        # Markdown table block
        if ln.startswith("|") and i + 1 < n and re.match(r"^\|\s*[-:]+", lines[i + 1].strip()):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            # Parse table
            def split_md_row(row_s: str) -> list[str]:
                row_s = row_s.replace("\\|", "§§PIPE§§")
                parts = [c.strip().replace("§§PIPE§§", "|") for c in row_s.strip("|").split("|")]
                return parts

            headers = split_md_row(tbl_lines[0])
            data_rows = [split_md_row(r) for r in tbl_lines[2:]]
            bold_r = set()
            shaded_r = set()
            for ridx, rvals in enumerate(data_rows):
                if any(c.startswith("**") and c.endswith("**") for c in rvals):
                    bold_r.add(ridx)
                    if ridx == len(data_rows) - 1 or "Total" in clean_plain(rvals[0]) or "Median" in clean_plain(rvals[0]):
                        shaded_r.add(ridx)
            # Determine numeric right-aligned columns
            right_cols = set()
            for col_idx in range(1, len(headers)):
                sample = [clean_plain(r[col_idx]) for r in data_rows if col_idx < len(r)]
                if sample and sum(1 for s in sample if re.search(r"[\d%$x]", s) and len(s) <= 22) >= len(sample) * 0.6:
                    right_cols.add(col_idx)
            # Compute smart column widths summing to 7.2"
            ncols = len(headers)
            if ncols == 2:
                widths = [2.1, 5.1]
            elif ncols == 3:
                widths = [1.8, 2.5, 2.9]
            elif ncols == 4:
                widths = [1.4, 1.5, 1.5, 2.8]
            elif ncols == 5:
                widths = [1.5, 1.2, 1.3, 1.2, 2.0]
            elif ncols == 6:
                widths = [1.3, 1.0, 1.0, 1.0, 1.1, 1.8]
            else:
                first_w = 1.65
                rem_w = (7.2 - first_w) / max(ncols - 1, 1)
                widths = [first_w] + [rem_w] * (ncols - 1)
            add_styled_table(
                doc,
                headers=headers,
                rows=data_rows,
                col_widths=widths,
                right_align_cols=right_cols,
                bold_rows=bold_r,
                shaded_rows=shaded_r,
                font_size=8.1 if ncols <= 6 else 7.5,
            )
            continue

        # Numbered list item
        nm = re.match(r"^(\d+)\.\s+(.*)$", ln)
        if nm:
            add_bullet_p(doc, nm.group(2), bullet=f"{nm.group(1)}. ", indent=0.25, font_size=9.3, space_after=3.5)
            i += 1
            continue

        # Bullet list item
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip(), bullet="• ", indent=0.24, font_size=9.3, space_after=3.0)
            i += 1
            continue

        # Italic source/caption line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, ln, font_size=8.3, base_color=MUTED_RGB)
            i += 1
            continue

        # Standard paragraph
        add_body_p(doc, ln, space_after=4.5, font_size=9.4)
        i += 1


# ---------------------------------------------------------------------------
# Excel Live Table Extractors (Zero Hand-Typed Discrepancies!)
# ---------------------------------------------------------------------------
def build_income_statement_table(doc: Document) -> None:
    ws = WB["Income Statement"]
    cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    headers = ["Income Statement ($M, GAAP Primary)"] + [str(ws.cell(4, c).value).replace("LTM Q3 2026A", "LTM Q3 26A") for c in cols]
    row_specs = [
        (5, "Total Net Sales", "num", True, True, False),
        (6, "  YoY Revenue Growth (%)", "pct", False, False, True),
        (7, "Cost of Sales", "num", False, False, False),
        (8, "Gross Profit (GAAP)", "num", True, False, False),
        (9, "  Gross Margin (%)", "pct", False, False, True),
        (10, "SG&A Expenses (incl. ER&D & SBC)", "num", False, False, False),
        (11, "  SG&A % of Revenue", "pct", False, False, True),
        (12, "Amortization of Intangibles", "num", False, False, False),
        (13, "Restructuring & Other Operating Exp.", "other_opex", False, False, False),
        (17, "Operating Income (GAAP EBIT)", "num", True, True, False),
        (18, "  GAAP Operating Margin (%)", "pct", False, False, True),
        (19, "Interest Expense (Income), Net", "num", False, False, False),
        (23, "Income Before Income Taxes (EBT)", "num", False, False, False),
        (24, "Income Tax Expense", "num", False, False, False),
        (25, "  Effective Tax Rate (%)", "pct", False, False, True),
        (26, "Net Income (GAAP)", "num", True, True, False),
        (27, "  GAAP Net Margin (%)", "pct", False, False, True),
        (29, "Weighted-Average Diluted Shares (M)", "num", False, False, False),
        (31, "Diluted EPS (GAAP $)", "px", True, False, False),
        (36, "Total Depreciation & Amortization", "num", False, False, False),
        (37, "GAAP EBITDA (SBC Fully Expensed)", "num", True, True, False),
        (38, "  GAAP EBITDA Margin (%)", "pct", False, False, True),
        (39, "Memo: Stock-Based Comp. (in SG&A)", "num", False, False, True),
        (42, "Adjusted Operating Profit (Non-GAAP)", "num", True, False, False),
        (43, "  Adjusted Operating Margin (%)", "pct", False, False, True),
        (45, "Adjusted Diluted EPS (Non-GAAP $)", "px", True, False, False),
    ]
    rows, bold_r, shaded_r, italic_r = [], set(), set(), set()
    for idx, (rnum, label, kind, b, sh, it) in enumerate(row_specs):
        rvals = [label]
        for c in cols:
            if kind == "other_opex":
                v = sum(float(ws.cell(rr, c).value or 0.0) for rr in (13, 14, 15))
                rvals.append(fmt_num(v, 1))
            else:
                v = ws.cell(rnum, c).value
                if kind == "num":
                    rvals.append(fmt_num(v, 1))
                elif kind == "pct":
                    rvals.append(fmt_pct(v, 1))
                elif kind == "px":
                    rvals.append(fmt_px(v, 2))
        rows.append(rvals)
        if b:
            bold_r.add(idx)
        if sh:
            shaded_r.add(idx)
        if it:
            italic_r.add(idx)
    widths = [2.02] + [(7.2 - 2.02) / len(cols)] * len(cols)
    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=widths,
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        italic_rows=italic_r,
        font_size=7.4,
        caption="Table 4 - Consolidated Income Statement & Non-GAAP Reconciliation (FY2023A–FY2030E, Base Case)",
        source="Vertiv FY2025 Form 10-K (filed 2026-02-13), Q3 2026 Form 10-Q / 8-K (filed 2026-10-28), and VRT_Financial_Model_2026-11-30.xlsx [ASSUMPTION for FY26E–FY30E]. SBC fully expensed in GAAP EBIT & EBITDA.",
    )


def build_revenue_model_table(doc: Document) -> None:
    ws = WB["Revenue Model"]
    cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    headers = ["Revenue Disaggregation ($M)"] + [str(ws.cell(4, c).value).replace("LTM Q3 2026A", "LTM Q3 26A") for c in cols]
    row_specs = [
        (6, "Americas — Products", "num", False, False, False),
        (7, "Americas — Services & Spares", "num", False, False, False),
        (8, "Total Americas Segment", "num", True, False, False),
        (9, "  Americas YoY Growth (%)", "pct", False, False, True),
        (10, "Asia Pacific — Products", "num", False, False, False),
        (11, "Asia Pacific — Services & Spares", "num", False, False, False),
        (12, "Total Asia Pacific Segment", "num", True, False, False),
        (13, "  Asia Pacific YoY Growth (%)", "pct", False, False, True),
        (14, "EMEA — Products", "num", False, False, False),
        (15, "EMEA — Services & Spares", "num", False, False, False),
        (16, "Total EMEA Segment", "num", True, False, False),
        (17, "  EMEA YoY Growth (%)", "pct", False, False, True),
        (18, "Total Consolidated Net Sales", "num", True, True, False),
        (19, "  Consolidated YoY Growth (%)", "pct", False, False, True),
        (22, "Total Products Revenue", "num", True, False, False),
        (23, "  Products % of Net Sales", "pct", False, False, True),
        (24, "Total Services & Spares Revenue", "num", True, False, False),
        (25, "  Services & Spares % of Net Sales", "pct", False, False, True),
        (34, "Current Deferred Revenue (Prepayments)", "num", True, False, False),
        (35, "  Deferred Revenue % of Sales", "pct", False, False, True),
    ]
    rows, bold_r, shaded_r, italic_r = [], set(), set(), set()
    for idx, (rnum, label, kind, b, sh, it) in enumerate(row_specs):
        rvals = [label]
        for c in cols:
            v = ws.cell(rnum, c).value
            rvals.append(fmt_num(v, 1) if kind == "num" else fmt_pct(v, 1))
        rows.append(rvals)
        if b:
            bold_r.add(idx)
        if sh:
            shaded_r.add(idx)
        if it:
            italic_r.add(idx)
    widths = [2.02] + [(7.2 - 2.02) / len(cols)] * len(cols)
    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=widths,
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        italic_rows=italic_r,
        font_size=7.4,
        caption="Table 5 - Segment & Offering Revenue Disaggregation and Deferred Revenue KPIs (FY2023A–FY2030E)",
        source="Vertiv FY2025 Form 10-K Notes 3 & 13, Q3 2026 Form 10-Q Note 3, and VRT_Financial_Model_2026-11-30.xlsx Revenue Model tab [ASSUMPTION for FY26E–FY30E].",
    )


def build_cash_flow_table(doc: Document) -> None:
    ws = WB["Cash Flow Statement"]
    cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    headers = ["Cash Flow Statement ($M)"] + [str(ws.cell(4, c).value).replace("LTM Q3 2026A", "LTM Q3 26A") for c in cols]
    row_specs = [
        (6, "Net Income (GAAP)", "num", False, False, False),
        (7, "Depreciation & Amortization", "num", False, False, False),
        (8, "Stock-Based Compensation", "num", False, False, False),
        (12, "Changes in Operating Working Capital", "num", False, False, False),
        (13, "Operating Cash Flow (CFO)", "num", True, True, False),
        (14, "  CFO Margin (% of Revenue)", "pct", False, False, True),
        (17, "Capital Expenditures", "num", False, False, False),
        (18, "Investments in Capitalized Software", "num", False, False, False),
        (20, "Acquisitions of Businesses, Net", "num", False, False, False),
        (22, "Cash Used in Investing Activities (CFI)", "num", True, False, False),
        (26, "Dividends Paid", "num", False, False, False),
        (27, "Share Repurchases", "num", False, False, False),
        (29, "Cash from / (Used in) Financing (CFF)", "num", True, False, False),
        (33, "Ending Cash & Cash Equivalents", "num", True, False, False),
        (37, "Free Cash Flow (CFO less CapEx)", "num", True, True, False),
        (38, "  Free Cash Flow Margin (%)", "pct", False, False, True),
        (39, "Adjusted Free Cash Flow (Vertiv Def.)", "num", True, False, False),
        (40, "  Adjusted FCF Conversion (% Adj. NI)", "pct", False, False, True),
    ]
    rows, bold_r, shaded_r, italic_r = [], set(), set(), set()
    for idx, (rnum, label, kind, b, sh, it) in enumerate(row_specs):
        rvals = [label]
        for c in cols:
            v = ws.cell(rnum, c).value
            rvals.append(fmt_num(v, 1) if kind == "num" else fmt_pct(v, 1))
        rows.append(rvals)
        if b:
            bold_r.add(idx)
        if sh:
            shaded_r.add(idx)
        if it:
            italic_r.add(idx)
    widths = [2.02] + [(7.2 - 2.02) / len(cols)] * len(cols)
    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=widths,
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        italic_rows=italic_r,
        font_size=7.4,
        caption="Table 6 - Consolidated Statement of Cash Flows & Free Cash Flow Summary (FY2023A–FY2030E)",
        source="Vertiv FY2025 Form 10-K, Q3 2026 Form 10-Q, and VRT_Financial_Model_2026-11-30.xlsx Cash Flow Statement tab [ASSUMPTION for FY26E–FY30E]. FY26E acquisitions include $1,450M UIG upfront cash.",
    )


def build_balance_sheet_table(doc: Document) -> None:
    ws = WB["Balance Sheet"]
    cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    headers = ["Balance Sheet & Credit ($M)"] + [str(ws.cell(4, c).value) for c in cols]
    row_specs = [
        (6, "Cash and Cash Equivalents", "num", False, False, False),
        (7, "Short-Term Investments", "num", False, False, False),
        (8, "Accounts Receivable, Net", "num", False, False, False),
        (9, "Inventories", "num", False, False, False),
        (11, "Total Current Assets", "num", True, False, False),
        (12, "Property, Plant & Equipment, Net", "num", False, False, False),
        (13, "Goodwill", "num", False, False, False),
        (14, "Other Intangible Assets, Net", "num", False, False, False),
        (19, "Total Assets", "num", True, True, False),
        (22, "Accounts Payable", "num", False, False, False),
        (23, "Deferred Revenue (Customer Prepay.)", "num", False, False, False),
        (26, "Total Current Liabilities", "num", True, False, False),
        (27, "Long-Term Debt, Net", "num", False, False, False),
        (32, "Total Liabilities", "num", True, False, False),
        (38, "Total Shareholders' Equity", "num", True, False, False),
        (39, "Total Liabilities & Equity", "num", True, True, False),
        (40, "Balance Sheet Check (= 0.00)", "num", True, False, True),
        (43, "Total Gross Debt ($M)", "num", False, False, False),
        (45, "Net Debt / (Net Cash) ($M)", "num", True, False, False),
        (46, "Total Debt / GAAP EBITDA (x)", "mult", False, False, True),
        (49, "Days Sales Outstanding (DSO)", "num", False, False, True),
        (50, "Days Inventory Outstanding (DIO)", "num", False, False, True),
        (51, "Days Payable Outstanding (DPO)", "num", False, False, True),
    ]
    rows, bold_r, shaded_r, italic_r = [], set(), set(), set()
    for idx, (rnum, label, kind, b, sh, it) in enumerate(row_specs):
        rvals = [label]
        for c in cols:
            v = ws.cell(rnum, c).value
            if kind == "num":
                rvals.append(fmt_num(v, 1))
            elif kind == "mult":
                rvals.append(fmt_mult(v, 2))
        rows.append(rvals)
        if b:
            bold_r.add(idx)
        if sh:
            shaded_r.add(idx)
        if it:
            italic_r.add(idx)
    widths = [2.02] + [(7.2 - 2.02) / len(cols)] * len(cols)
    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=widths,
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        italic_rows=italic_r,
        font_size=7.4,
        caption="Table 7 - Consolidated Balance Sheet, Liquidity & Working Capital Metrics (FY2023A–FY2030E)",
        source="Vertiv FY2025 Form 10-K, Q3 2026 Form 10-Q, and VRT_Financial_Model_2026-11-30.xlsx Balance Sheet tab (Balance Check = 0.00 across Bear/Base/Bull).",
    )


def build_scenarios_table(doc: Document) -> None:
    ws = WB["Scenarios"]
    headers = ["Scenario (Case)", "Prob.", "5Y Rev CAGR", "FY30E EBIT %", "DCF PGM ($)", "DCF Exit ($)", "Comps ($)", "Blended ($)", "vs. Spot"]
    rows = []
    spot = SNAP["price"]
    for rnum in (63, 64, 65, 66):
        name = str(ws.cell(rnum, 1).value)
        prob = fmt_pct(ws.cell(rnum, 2).value, 0)
        cagr = fmt_pct(ws.cell(rnum, 3).value, 1)
        ebit = fmt_pct(ws.cell(rnum, 4).value, 1)
        pgm = fmt_px(ws.cell(rnum, 5).value, 2)
        ex = fmt_px(ws.cell(rnum, 6).value, 2)
        cm = fmt_px(ws.cell(rnum, 7).value, 2)
        bl_v = float(ws.cell(rnum, 8).value)
        bl = fmt_px(bl_v, 2)
        ret = fmt_pct(bl_v / spot - 1.0, 1, signed=True)
        rows.append([name, prob, cagr, ebit, pgm, ex, cm, bl, ret])
    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=[2.05, 0.52, 0.68, 0.72, 0.66, 0.66, 0.63, 0.66, 0.62],
        bold_rows={1, 3},
        shaded_rows={1, 3},
        font_size=7.6,
        caption="Table 8 - Bear / Base / Bull Scenario Valuation Summary & Probability-Weighted Expected Value",
        source="VRT_Financial_Model_2026-11-30.xlsx Scenarios & Valuation Summary tabs [ASSUMPTION].",
    )


def build_wacc_table(doc: Document) -> None:
    ws = WB["WACC"]
    headers = ["WACC Build Component (Gross Capitalization)", "Value", "Source / Methodology"]
    specs = [
        (6, "pct2"), (7, "num3"), (8, "num3"), (9, "pct2"), (10, "pct2"),
        (13, "pct2"), (14, "pct2"), (15, "pct2"),
        (19, "usd"), (20, "usd"), (22, "usd"), (23, "pct2"), (24, "pct2"), (29, "pct2"),
    ]
    rows, bold_r, shaded_r = [], set(), set()
    for idx, (rnum, kind) in enumerate(specs):
        lbl = str(ws.cell(rnum, 1).value)
        v = ws.cell(rnum, 2).value
        src = str(ws.cell(rnum, 4).value or "")
        if kind == "pct2":
            vs = fmt_pct(v, 2)
        elif kind == "num3":
            vs = fmt_num(v, 3)
        else:
            vs = fmt_num(v, 1, prefix="$", suffix="M")
        rows.append([lbl, vs, src])
        if rnum in (10, 15, 22, 29):
            bold_r.add(idx)
        if rnum == 29:
            shaded_r.add(idx)
    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=[2.55, 0.90, 3.75],
        right_align_cols={1},
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        font_size=7.9,
        caption="Table 9 - Gross-Capitalization WACC Build (CAPM with Blume-Adjusted Beta)",
        source="VRT_Financial_Model_2026-11-30.xlsx WACC tab; Yahoo Finance ^TNX & VRT beta (2026-11-27); Q3 2026 10-Q Note 6.",
    )


def build_dcf_tables(doc: Document) -> None:
    ws = WB["DCF"]
    # 1. Explicit UFCF table
    headers_u = ["Explicit 5-Year UFCF Projection ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR"]
    u_specs = [
        (22, "Consolidated Net Sales", "num", False, False, False, "pct"),
        (23, "GAAP EBIT (SBC Fully Expensed)", "num", True, False, False, "num"),
        (24, "  GAAP EBIT Margin (%)", "pct", False, False, True, "dash"),
        (25, "Less: Cash Taxes on EBIT", "num", False, False, False, "sum"),
        (26, "Net Operating Profit After Tax (NOPAT)", "num", True, False, False, "num"),
        (27, "Plus: Depreciation & Amortization", "num", False, False, False, "sum"),
        (28, "Less: CapEx & Capitalized Software", "num", False, False, False, "sum"),
        (29, "Plus / (Less): Change in Operating NWC", "num", False, False, False, "sum"),
        (30, "Unlevered Free Cash Flow (UFCF)", "num", True, True, False, "num"),
        (31, "  UFCF Margin (% of Revenue)", "pct", False, False, True, "dash"),
        (32, "Memo: GAAP EBITDA (SBC Expensed)", "num", False, False, True, "num"),
        (34, "EOY Discount Factor (WACC 13.24%)", "num4", False, False, True, "dash"),
        (35, "Present Value of Explicit UFCF", "num", True, True, False, "num"),
    ]
    rows_u, b_u, sh_u, it_u = [], set(), set(), set()
    for idx, (rnum, lbl, kind, b, sh, it, tot_kind) in enumerate(u_specs):
        vals = [ws.cell(rnum, c).value for c in range(3, 8)]
        rvals = [lbl]
        for v in vals:
            if kind == "num":
                rvals.append(fmt_num(v, 1))
            elif kind == "pct":
                rvals.append(fmt_pct(v, 1))
            elif kind == "num4":
                rvals.append(fmt_num(v, 4))
        tot_v = ws.cell(rnum, 8).value
        if tot_kind == "pct":
            rvals.append(fmt_pct(tot_v, 1))
        elif tot_kind == "num":
            rvals.append(fmt_num(tot_v, 1))
        elif tot_kind == "sum":
            rvals.append(fmt_num(sum(float(x or 0.0) for x in vals), 1))
        else:
            rvals.append("—")
        rows_u.append(rvals)
        if b:
            b_u.add(idx)
        if sh:
            sh_u.add(idx)
        if it:
            it_u.add(idx)
    add_styled_table(
        doc,
        headers=headers_u,
        rows=rows_u,
        col_widths=[2.34, 0.78, 0.78, 0.78, 0.78, 0.78, 0.96],
        bold_rows=b_u,
        shaded_rows=sh_u,
        italic_rows=it_u,
        font_size=7.8,
        caption="Table 10 - Explicit 5-Year Unlevered Free Cash Flow (UFCF) & Present Value Build (Base Case)",
        source="VRT_Financial_Model_2026-11-30.xlsx DCF tab (linked live to 3-statement model; EOY discounting t = 1..5) [ASSUMPTION].",
    )

    # 2. Enterprise-to-Equity Valuation Bridge
    headers_b = ["Enterprise-to-Equity Valuation Bridge ($M, except $/sh)", "Perpetuity Growth (PGM)", "Exit Multiple (EMM)", "Basis / Diagnostic Note"]
    b_specs = [
        (39, "PV of Explicit 5-Year UFCF (FY26E–FY30E)", "usd", False, False, False),
        (41, "Terminal Parameter (g / Exit EV/EBITDA)", "param", False, False, False),
        (42, "Undiscounted Terminal Value (EOY Year 5)", "usd", False, False, False),
        (43, "PV of Terminal Value [EOY (1 + WACC)^5]", "usd", True, False, False),
        (44, "Implied Enterprise Value (DCF)", "usd", True, True, False),
        (45, "  Terminal Value % of Enterprise Value", "pct", False, False, True),
        (46, "  Implied Exit EV / FY30E GAAP EBITDA", "mult", False, False, True),
        (47, "Less: Total Gross Debt (Q3 2026 BS)", "usd", False, False, False),
        (49, "Plus: Cash & Short-Term Inv. (Q3 2026 BS)", "usd", False, False, False),
        (50, "Less: Subsequent Event UIG Cash Paid (Oct 2026)", "usd", False, False, False),
        (51, "Implied Equity Value", "usd", True, False, False),
        (52, "Fully Diluted Shares Outstanding (TSM, M)", "num2", False, False, False),
        (53, "Implied Share Price ($/share)", "px", True, True, False),
        (54, "Implied Upside / (Downside) vs. $178.71", "pcts", True, False, False),
    ]
    rows_b, bb, shb, itb = [], set(), set(), set()
    for idx, (rnum, lbl, kind, b, sh, it) in enumerate(b_specs):
        v1 = ws.cell(rnum, 3).value
        v2 = ws.cell(rnum, 4).value
        note = str(ws.cell(rnum, 5).value or "")
        if kind == "usd":
            s1, s2 = fmt_num(v1, 1, prefix="$"), fmt_num(v2, 1, prefix="$")
        elif kind == "param":
            s1, s2 = fmt_pct(v1, 2), fmt_mult(v2, 1)
        elif kind == "pct":
            s1, s2 = fmt_pct(v1, 1), fmt_pct(v2, 1)
        elif kind == "pcts":
            s1, s2 = fmt_pct(v1, 1, signed=True), fmt_pct(v2, 1, signed=True)
        elif kind == "mult":
            s1, s2 = fmt_mult(v1, 1), fmt_mult(v2, 1)
        elif kind == "num2":
            s1, s2 = fmt_num(v1, 2), fmt_num(v2, 2)
        else:
            s1, s2 = fmt_px(v1, 2), fmt_px(v2, 2)
        rows_b.append([lbl, s1, s2, note])
        if b:
            bb.add(idx)
        if sh:
            shb.add(idx)
        if it:
            itb.add(idx)
    add_styled_table(
        doc,
        headers=headers_b,
        rows=rows_b,
        col_widths=[2.45, 1.15, 1.15, 2.45],
        right_align_cols={1, 2},
        bold_rows=bb,
        shaded_rows=shb,
        italic_rows=itb,
        font_size=7.8,
        caption="Table 11 - DCF Terminal Value & Complete Enterprise-to-Equity Bridge (Post-UIG Pro Forma)",
        source="VRT_Financial_Model_2026-11-30.xlsx DCF tab; Q3 2026 10-Q Balance Sheet; UIG Closing Form 8-K (filed 2026-10-27).",
    )

    # 3. 5x5 Sensitivity Grids (PGM + Exit Multiple)
    g_vals = [fmt_pct(ws.cell(64, c).value, 2) for c in range(2, 7)]
    headers_s1 = ["PGM WACC \\ Terminal g"] + g_vals
    rows_s1 = []
    for r in range(65, 70):
        w_lbl = fmt_pct(ws.cell(r, 1).value, 2) + (" (Base)" if r == 67 else "")
        rows_s1.append([w_lbl] + [fmt_px(ws.cell(r, c).value, 2) for c in range(2, 7)])
    add_styled_table(
        doc,
        headers=headers_s1,
        rows=rows_s1,
        col_widths=[1.70, 1.10, 1.10, 1.10, 1.10, 1.10],
        bold_rows={2},
        shaded_rows={2},
        font_size=8.2,
        caption="Table 12A - Perpetuity Growth DCF 5x5 Sensitivity Grid ($/Share): WACC vs. Terminal Growth (g)",
        source="VRT_Financial_Model_2026-11-30.xlsx DCF!A64:F69 (live SUMPRODUCT grid; Base Center = $107.12).",
    )

    m_vals = [fmt_mult(ws.cell(73, c).value, 1) for c in range(2, 7)]
    headers_s2 = ["Exit Mult. WACC \\ FY30E EV/EBITDA"] + m_vals
    rows_s2 = []
    for r in range(74, 79):
        w_lbl = fmt_pct(ws.cell(r, 1).value, 2) + (" (Base)" if r == 76 else "")
        rows_s2.append([w_lbl] + [fmt_px(ws.cell(r, c).value, 2) for c in range(2, 7)])
    add_styled_table(
        doc,
        headers=headers_s2,
        rows=rows_s2,
        col_widths=[1.70, 1.10, 1.10, 1.10, 1.10, 1.10],
        bold_rows={2},
        shaded_rows={2},
        font_size=8.2,
        caption="Table 12B - Exit Multiple DCF 5x5 Sensitivity Grid ($/Share): WACC vs. FY2030E Exit EV/EBITDA",
        source="VRT_Financial_Model_2026-11-30.xlsx DCF!A73:F78 (live SUMPRODUCT grid; Base Center = $214.98).",
    )


def build_comps_table(doc: Document) -> None:
    ws = WB["Comparable Companies"]
    headers = ["Company", "Ticker", "Price", "Mkt Cap", "EV ($M)", "LTM Rev", "Rev Gr%", "GM %", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    rows, bold_r, shaded_r = [], set(), set()
    # 10 peers (R6..R15)
    for r in range(6, 16):
        rows.append([
            str(ws.cell(r, 1).value),
            str(ws.cell(r, 2).value),
            fmt_px(ws.cell(r, 3).value, 2),
            fmt_num(ws.cell(r, 5).value, 0),
            fmt_num(ws.cell(r, 7).value, 0),
            fmt_num(ws.cell(r, 8).value, 0),
            fmt_pct(ws.cell(r, 9).value, 1),
            fmt_pct(ws.cell(r, 10).value, 1),
            fmt_pct(ws.cell(r, 12).value, 1),
            fmt_mult(ws.cell(r, 13).value, 1),
            fmt_mult(ws.cell(r, 14).value, 1),
            fmt_mult(ws.cell(r, 15).value, 1),
        ])
    # Mandatory statistical summary (R17..R21)
    for r in range(17, 22):
        idx = len(rows)
        lbl = str(ws.cell(r, 1).value)
        rows.append([
            lbl, "—", "—", "—", "—", "—",
            fmt_pct(ws.cell(r, 9).value, 1),
            fmt_pct(ws.cell(r, 10).value, 1),
            fmt_pct(ws.cell(r, 12).value, 1),
            fmt_mult(ws.cell(r, 13).value, 1),
            fmt_mult(ws.cell(r, 14).value, 1),
            fmt_mult(ws.cell(r, 15).value, 1),
        ])
        if r == 19:
            bold_r.add(idx)
            shaded_r.add(idx)
    # VRT subject row (R23)
    idx_vrt = len(rows)
    rows.append([
        "Vertiv Holdings Co (LTM / PF EV)",
        "VRT",
        fmt_px(ws.cell(23, 3).value, 2),
        fmt_num(ws.cell(23, 5).value, 0),
        fmt_num(ws.cell(23, 7).value, 0),
        fmt_num(ws.cell(23, 8).value, 0),
        fmt_pct(ws.cell(23, 9).value, 1),
        fmt_pct(ws.cell(23, 10).value, 1),
        fmt_pct(ws.cell(23, 12).value, 1),
        fmt_mult(ws.cell(23, 13).value, 1),
        fmt_mult(ws.cell(23, 14).value, 1),
        fmt_mult(ws.cell(23, 15).value, 1),
    ])
    bold_r.add(idx_vrt)
    shaded_r.add(idx_vrt)

    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=[1.48, 0.50, 0.52, 0.56, 0.56, 0.54, 0.50, 0.48, 0.52, 0.48, 0.56, 0.50],
        right_align_cols=set(range(2, 12)),
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        font_size=7.0,
        caption="Table 13 - Comparable Public Companies Operating Benchmarks & Trading Multiples (USD Millions)",
        source="Yahoo Finance (2026-11-27 close; EUR/USD=1.0972, CHF/USD=1.1983) & VRT_Financial_Model_2026-11-30.xlsx Comparable Companies tab. VRT Rev Gr% reflects FY26E projected growth (42.3%); Fwd P/E uses FY27E Adj. EPS ($9.30).",
    )


def build_val_summary_tables(doc: Document) -> None:
    ws = WB["Valuation Summary"]
    headers = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base ($)", "Return vs. Spot"]
    rows, bold_r, shaded_r, italic_r = [], set(), set(), set()
    for idx, r in enumerate(range(16, 21)):
        rows.append([
            str(ws.cell(r, 1).value),
            fmt_px(ws.cell(r, 2).value, 2),
            fmt_px(ws.cell(r, 3).value, 2),
            fmt_px(ws.cell(r, 4).value, 2),
            fmt_pct(ws.cell(r, 5).value, 0),
            fmt_px(ws.cell(r, 6).value, 2),
            fmt_pct(ws.cell(r, 7).value, 1, signed=True),
        ])
        if r == 19:
            italic_r.add(idx)
        if r == 20:
            bold_r.add(idx)
            shaded_r.add(idx)
    rows.append(["Headline 12-Month Target Price (Rounded to $1)", "—", "$169.00", "—", "HOLD", "$169.00", "-5.4%"])
    bold_r.add(len(rows) - 1)
    shaded_r.add(len(rows) - 1)

    add_styled_table(
        doc,
        headers=headers,
        rows=rows,
        col_widths=[2.45, 0.72, 0.78, 0.72, 0.63, 0.85, 1.05],
        bold_rows=bold_r,
        shaded_rows=shaded_r,
        italic_rows=italic_r,
        font_size=7.9,
        caption="Table 14 - Multi-Methodology Valuation Reconciliation & Blended 12-Month Price Target",
        source="VRT_Financial_Model_2026-11-30.xlsx Valuation Summary tab (50% DCF PGM / 25% DCF Exit / 25% Comps; Current Price = $178.71 on 2026-11-27).",
    )

    # Implied multiples table
    headers_m = ["Implied Valuation Multiples", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "At $169 Target (FY27E)"]
    rows_m = []
    for r in range(31, 36):
        lbl = str(ws.cell(r, 1).value)
        is_pct = "Yield" in lbl
        vals = [fmt_pct(ws.cell(r, c).value, 1) if is_pct else fmt_mult(ws.cell(r, c).value, 1) for c in range(2, 8)]
        rows_m.append([lbl] + vals)
    add_styled_table(
        doc,
        headers=headers_m,
        rows=rows_m,
        col_widths=[2.40, 0.72, 0.82, 0.72, 0.72, 0.72, 1.10],
        bold_rows={1, 3},
        font_size=7.8,
        caption="Table 15 - Vertiv Implied Valuation Multiples at Current Price ($178.71) vs. 12M Target ($169.00)",
        source="VRT_Financial_Model_2026-11-30.xlsx Valuation Summary tab (Pro Forma EV = $70,843M incl. $1,450M UIG cash paid Oct 2026).",
    )


# ---------------------------------------------------------------------------
# Page 1: Institutional INITIATING COVERAGE Tearsheet
# ---------------------------------------------------------------------------
def build_page_1_tearsheet(doc: Document) -> None:
    # Top Draft Compliance Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    btbl.autofit = False
    bcell = btbl.cell(0, 0)
    bcell.width = Inches(7.2)
    set_cell_shading(bcell, AMBER_BG_HEX)
    set_cell_margins(bcell, top=32, bottom=32, left=80, right=80)
    set_box_borders(btbl, color=AMBER_BORDER_HEX, sz="6")
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run(DRAFT_BANNER)
    br.font.name = "Calibri"
    br.font.size = Pt(8.2)
    br.font.bold = True
    br.font.color.rgb = RGBColor(0x7F, 0x60, 0x00)

    # Navy INITIATING COVERAGE Header Bar
    htbl = doc.add_table(rows=1, cols=2)
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    htbl.autofit = False
    set_borderless_table(htbl)
    c0, c1 = htbl.cell(0, 0), htbl.cell(0, 1)
    c0.width, c1.width = Inches(5.15), Inches(2.05)
    set_cell_shading(c0, NAVY_HEX)
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c0, top=42, bottom=42, left=80, right=40)
    set_cell_margins(c1, top=42, bottom=42, left=40, right=80)

    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(0)
    r0a = p0.add_run("INITIATING COVERAGE  |  ")
    r0a.font.name = "Calibri"
    r0a.font.size = Pt(10.5)
    r0a.font.bold = True
    r0a.font.color.rgb = RGBColor(0xA9, 0xD1, 0x8E)
    r0b = p0.add_run("VERTIV HOLDINGS CO (NYSE: VRT)")
    r0b.font.name = "Calibri"
    r0b.font.size = Pt(10.8)
    r0b.font.bold = True
    r0b.font.color.rgb = WHITE_RGB

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("November 30, 2026 | Digital Infrastructure")
    r1.font.name = "Calibri"
    r1.font.size = Pt(7.8)
    r1.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(1)
    sp.paragraph_format.space_after = Pt(1)

    # Top Two-Column Grid: Left (Rating Box + Analyst Block) | Right (Figure 1 Stock Chart)
    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    grid.autofit = False
    set_borderless_table(grid)
    left_c, right_c = grid.cell(0, 0), grid.cell(0, 1)
    left_c.width, right_c.width = Inches(2.90), Inches(4.30)
    for cell_obj, w_in in ((left_c, 2.90), (right_c, 4.30)):
        tc_pr = cell_obj._tc.get_or_add_tcPr()
        tc_w = OxmlElement("w:tcW")
        tc_w.set(qn("w:w"), str(int(w_in * 1440)))
        tc_w.set(qn("w:type"), "dxa")
        tc_pr.append(tc_w)
    set_cell_margins(left_c, top=10, bottom=10, left=0, right=45)
    set_cell_margins(right_c, top=10, bottom=10, left=35, right=0)

    # Rating Box nested table inside left cell
    left_c.paragraphs[0].paragraph_format.space_after = Pt(0)
    left_c.paragraphs[0].paragraph_format.space_before = Pt(0)
    rbox = left_c.add_table(rows=9, cols=2)
    rbox.alignment = WD_TABLE_ALIGNMENT.LEFT
    rbox.autofit = False
    set_box_borders(rbox, color=NAVY_HEX, sz="8")
    rbox_data = [
        ("Investment Rating", "HOLD", True, TINT_HEX),
        ("Price (2026-11-27 Close)", "$178.71", True, "FFFFFF"),
        ("12M Price Target", "$169.00 (-5.4%)", True, ZEBRA_HEX),
        ("12M Total Return (incl. Div.)", "-5.2% (0.22% Yield)", False, "FFFFFF"),
        ("52-Week Trading Range", "$147.82 – $379.93", False, ZEBRA_HEX),
        ("Market Capitalization", "$70.18B (392.7M sh)", False, "FFFFFF"),
        ("Reported EV (Q3 2026 BS)", "$69.39B (-$0.78B Net Cash)", False, ZEBRA_HEX),
        ("Pro Forma EV (Post-UIG)", "$70.84B (+$1.45B Cash Paid)", True, "FFFFFF"),
        ("Bear / Base / Bull Blended", "$91.39 / $169.21 / $244.47", False, ZEBRA_HEX),
    ]
    for i, (k, v, is_b, fill) in enumerate(rbox_data):
        row = rbox.rows[i]
        prevent_row_split(row)
        c_k, c_v = row.cells[0], row.cells[1]
        c_k.width, c_v.width = Inches(1.45), Inches(1.36)
        set_cell_shading(c_k, fill)
        set_cell_shading(c_v, fill)
        set_cell_margins(c_k, top=18, bottom=18, left=40, right=25)
        set_cell_margins(c_v, top=18, bottom=18, left=20, right=40)
        pk = c_k.paragraphs[0]
        pk.paragraph_format.space_before = Pt(0)
        pk.paragraph_format.space_after = Pt(0)
        rk = pk.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.5)
        rk.font.bold = is_b
        rk.font.color.rgb = NAVY_RGB if i == 0 else DARK_RGB

        pv = c_v.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pv.paragraph_format.space_before = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.5 if i > 0 else 8.6)
        rv.font.bold = is_b
        rv.font.color.rgb = NAVY_RGB if i == 0 else (RED_RGB if i == 2 else DARK_RGB)

    # Analyst Review Placeholder Block (NO fabricated identities!)
    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(3)
    ap.paragraph_format.space_after = Pt(0)
    ap.paragraph_format.line_spacing = 1.03
    r_al = ap.add_run(
        "Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\n"
        "Report Date: 2026-11-30  |  Market Close: 2026-11-27\n"
        "Status: DRAFT — INTERNAL REVIEW ONLY\n"
        "Scale: BUY >= +15% | HOLD -10%..+15% | SELL <= -10%"
    )
    r_al.font.name = "Calibri"
    r_al.font.size = Pt(6.9)
    r_al.font.color.rgb = MUTED_RGB

    # Right cell: Figure 1 Stock Price Performance Chart (sized cleanly inside 4.30" cell)
    p_fig = right_c.paragraphs[0]
    p_fig.paragraph_format.space_before = Pt(0)
    p_fig.paragraph_format.space_after = Pt(1)
    rf = p_fig.add_run("Figure 1 - Vertiv 24-Month Stock Price & Relative Performance")
    rf.font.name = "Calibri"
    rf.font.size = Pt(8.0)
    rf.font.bold = True
    rf.font.color.rgb = NAVY_RGB

    p_img = right_c.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.50))

    p_fsrc = right_c.add_paragraph()
    p_fsrc.paragraph_format.space_before = Pt(0)
    p_fsrc.paragraph_format.space_after = Pt(0)
    rfs = p_fsrc.add_run("Source: Yahoo Finance daily closes through 2026-11-27; internal draft target [ASSUMPTION].")
    rfs.font.name = "Calibri"
    rfs.font.size = Pt(6.8)
    rfs.font.italic = True
    rfs.font.color.rgb = MUTED_RGB

    # Section Thesis Bar
    tbar = doc.add_paragraph()
    tbar.paragraph_format.space_before = Pt(3)
    tbar.paragraph_format.space_after = Pt(3)
    set_paragraph_shading(tbar, NAVY_HEX)
    rbar = tbar.add_run("  INITIATING COVERAGE — HOLD | AI FACTORY INFRASTRUCTURE LEADER; HIGH-BETA RATE HURDLE CAPS TARGET AT $169")
    rbar.font.name = "Calibri"
    rbar.font.size = Pt(8.4)
    rbar.font.bold = True
    rbar.font.color.rgb = WHITE_RGB

    # 4 Quantified Square Bullets
    p1_bullets = [
        "**Unmatched 'Grid-to-Chip' AI Infrastructure Moat Drives 2026 Hypergrowth.** Vertiv Holdings Co is the purest public platform spanning behind-the-meter microgrids (UtilityInnovation Group, closed Oct 2026 for $1.45B upfront cash), NVIDIA co-designed 800 VDC power architectures, direct-to-chip liquid cooling (CoolTera, STL, ThermoKey), custom AI racks (Great Lakes), and a 5,000+ field engineer services network (PurgeRite, KES). Q3 2026 revenue surged +61.2% YoY (+55.0% organic) to $4,313M with organic orders up >100% YoY, while cash-backed Current Deferred Revenue jumped +127% YTD to $4,121M (Q3 2026 Form 10-Q, filed 2026-10-28).",
        "**Operational Leverage & Services Annuity Scale GAAP Margins Toward Industrial-Best Levels.** Consolidated Adjusted Operating Margin expanded +290 bps YoY to 25.2% in Q3 2026 (23.2% LTM), while GAAP EBIT margin reached 20.1% LTM with Stock-Based Compensation ($57.7M LTM) fully expensed. We project Base Case revenue compounding at a 22.3% 5-year CAGR from $10.23B FY25A to $27.98B FY30E [ASSUMPTION], with GAAP EBIT margin expanding +767 bps to 25.6% and Levered Free Cash Flow scaling from $1.89B FY25A to $5.57B FY30E on an Investment-Grade balance sheet.",
        "**Valuation Tension: Compelling Peer Multiples Offset by 13.24% WACC Intrinsic Hurdle.** After a -53.0% drawdown from its $379.93 peak, VRT trades at 14.5x Pro Forma EV / FY27E GAAP EBITDA ($4,895M) vs. 20.0x peer median ($247.63 implied Comps value) and 19.2x FY27E Adj. P/E vs. 19.1x peers. However, live 4.94% 10Y Treasury yields (^TNX) and VRT's 1.74 Blume-adjusted beta (2.11 raw) produce a 13.24% WACC, anchoring 5-year Perpetuity Growth DCF (50% weight, g = 3.50%) at $107.12/sh vs. $214.98/sh on Exit Multiple DCF (25% weight, 17.0x FY30E EBITDA). Blending 50% / 25% / 25% yields our $169.00 target (-5.4%, HOLD), aligning tightly with our $168.57 probability-weighted scenario value.",
        "**Balanced Risk/Reward & Catalysts for Re-Rating.** Upgrading to BUY requires either a pullback below $147/sh or beta compression toward industrial peers (~1.25–1.35x) alongside resilient FY27E hyperscaler CapEx and Feb 2027 10-K annual backlog proof (management discontinued quarterly dollar backlog disclosure in Feb 2026). Key downside risks include 2027–2028 hyperscaler CapEx digestion (Bear Case: $91.39/sh), OCP/in-house liquid-cooling commoditization, multi-deal integration across 7 acquisitions, and higher-for-longer interest rates.",
    ]
    for btxt in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.16)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8)
        p.paragraph_format.line_spacing = 1.06
        rb = p.add_run("■ ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(7.8)
        rb.font.bold = True
        rb.font.color.rgb = NAVY_RGB
        add_formatted_runs(p, btxt, font_size=7.8)

    # Bottom Page 1 Financial & Valuation Summary Table (Compact single-line rows — fits 100% on Page 1!)
    y = SNAP["yearly"]
    vs = WB["Valuation Summary"]
    cols_p1 = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E"]
    keys_p1 = ["FY2023A", "FY2024A", "FY2025A", "LTM_Q3_26A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Revenue ($M)"] + [fmt_num(y[k]["rev"], 1) for k in keys_p1],
        ["Revenue Growth (%)"] + ["—", "16.7%", "27.7%", "28.2%", "42.3%", "27.6%", "19.9%"],
        ["GAAP Gross Margin (%)"] + [fmt_pct(y[k]["gm"], 1) for k in keys_p1],
        ["GAAP EBITDA ($M, SBC Exp.)"] + [fmt_num(y[k]["ebitda"], 1) for k in keys_p1],
        ["GAAP EBITDA Margin (%)"] + [fmt_pct(y[k]["ebitda_m"], 1) for k in keys_p1],
        ["Non-GAAP Adj. OP Margin (%)"] + [fmt_pct(y[k]["adj_op_m"], 1) for k in keys_p1],
        ["GAAP Diluted EPS ($)"] + [fmt_px(y[k]["eps"], 2) for k in keys_p1],
        ["Non-GAAP Adj. Diluted EPS ($)"] + [fmt_px(y[k]["adj_eps"], 2) for k in keys_p1],
        ["Free Cash Flow ($M)"] + [fmt_num(y[k]["fcf"], 1) for k in keys_p1],
        ["PF EV / GAAP EBITDA (x)"] + ["—", "—", fmt_mult(vs.cell(32, 2).value, 1), fmt_mult(vs.cell(32, 3).value, 1), fmt_mult(vs.cell(32, 4).value, 1), fmt_mult(vs.cell(32, 5).value, 1), fmt_mult(vs.cell(32, 6).value, 1)],
        ["P / E (Non-GAAP Adj. EPS)"] + ["—", "—", fmt_mult(vs.cell(34, 2).value, 1), fmt_mult(vs.cell(34, 3).value, 1), fmt_mult(vs.cell(34, 4).value, 1), fmt_mult(vs.cell(34, 5).value, 1), fmt_mult(vs.cell(34, 6).value, 1)],
    ]
    tbl_p1 = doc.add_table(rows=1 + len(p1_rows), cols=8)
    tbl_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_p1.autofit = False
    set_table_borders(tbl_p1)
    w_p1 = [2.05] + [(7.20 - 2.05) / 7] * 7
    hdr_p1 = ["Financial & Valuation Summary"] + cols_p1
    repeat_header_row(tbl_p1.rows[0])
    prevent_row_split(tbl_p1.rows[0])
    for j, htext in enumerate(hdr_p1):
        c = tbl_p1.rows[0].cells[j]
        c.width = Inches(w_p1[j])
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=22, bottom=22, left=42, right=42)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htext)
        r.font.name = "Calibri"
        r.font.size = Pt(7.1)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB
    for i, rvals in enumerate(p1_rows):
        row = tbl_p1.rows[i + 1]
        prevent_row_split(row)
        is_b = i in {0, 3, 6, 8, 9}
        is_sh = i in {0, 9}
        is_it = i in {1, 2, 4, 5}
        fill = TINT_HEX if is_sh else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rvals):
            c = row.cells[j]
            c.width = Inches(w_p1[j])
            if fill != "FFFFFF":
                set_cell_shading(c, fill)
            set_cell_margins(c, top=16, bottom=16, left=42, right=42)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(7.0)
            r.font.bold = is_b
            r.font.italic = is_it
            r.font.color.rgb = NAVY_RGB if (is_b and is_sh) else (MUTED_RGB if is_it else DARK_RGB)
    sp_src = doc.add_paragraph()
    sp_src.paragraph_format.space_before = Pt(2)
    sp_src.paragraph_format.space_after = Pt(0)
    r_src = sp_src.add_run("Source: Vertiv FY2025 10-K, Q3 2026 10-Q/8-K, Yahoo Finance (2026-11-27), internal draft model [ASSUMPTION for E]. 'A' = Actual; 'E' = Estimate.")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(6.8)
    r_src.font.italic = True
    r_src.font.color.rgb = MUTED_RGB


# ---------------------------------------------------------------------------
# Page 2: Table of Contents
# ---------------------------------------------------------------------------
def build_page_2_toc(doc: Document) -> None:
    add_section_h1(doc, "Table of Contents", page_break_before=True)
    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_after = Pt(6)
    rn = p_note.add_run(
        "Dynamic Word Table of Contents (automatically populated on LibreOffice/Word field update), followed by the institutional section roadmap:"
    )
    rn.font.name = "Calibri"
    rn.font.size = Pt(8.8)
    rn.font.italic = True
    rn.font.color.rgb = MUTED_RGB

    # Native Word TOC Field
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(2)
    p_toc.paragraph_format.space_after = Pt(8)
    run_toc = p_toc.add_run()
    run_toc.font.name = "Calibri"
    run_toc.font.size = Pt(9.5)
    add_field(run_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Clean visual roadmap summary table
    roadmap = [
        ["Page 1", "Initiating Coverage Tearsheet", "Rating (HOLD), $169 Target, Figure 1 Stock Chart, 4 Thesis Bullets, Summary Metrics"],
        ["Section 1", "Investment Thesis, Catalysts & Risk Assessment", "4 Core Thesis Pillars, Disconfirming Evidence, Catalyst Calendar, 12 Categorized Risks"],
        ["Section 2", "Company Overview (Company 101)", "Business Model, History & M&A, Governance/Bios, 800 VDC/Liquid Cooling Tech, Customers, Industry, Comps, TAM/SAM"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "Historical Performance, Full GAAP IS/CF/BS & Segment Tables, Projection Assumptions, Credit/NWC, Bear/Base/Bull Scenarios"],
        ["Section 4", "Valuation Analysis & 12-Month Price Target", "Gross-Cap WACC (13.24%), 5Y UFCF DCF (PGM & Exit), 5x5 Sensitivity Grids, 10-Peer Comps, Football Field & Reconciliation"],
        ["Section 5", "Appendices, Data Sources & Mandatory Disclosures", "Appendix A: Supplemental Schedules | Appendix B: Hyperlinked SEC & Market Sources | Appendix C: Mandatory Draft Disclaimers"],
    ]
    add_styled_table(
        doc,
        headers=["Location", "Report Section", "Key Deliverables, Tables & Embedded Visuals"],
        rows=roadmap,
        col_widths=[0.95, 2.35, 3.90],
        right_align_cols=set(),
        bold_rows={0},
        font_size=8.4,
        caption="Table 1 - Initiation Report Structural Roadmap (23 Embedded 300 DPI Charts & 16 Reconciled Tables)",
        source="Internal draft assembly manifest (VRT_Initiation_Report_2026-11-30.docx).",
    )


# ---------------------------------------------------------------------------
# Main Document Builder
# ---------------------------------------------------------------------------
def build_report() -> None:
    doc = Document()

    # Configure US Letter + dense 0.65" margins (7.2" usable content width)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.60)
    sec.bottom_margin = Inches(0.60)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.different_first_page_header_footer = True

    # Default Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_paragraph_bottom_border(hp, BORDER_HEX, "4")
    hrun = hp.add_run("VERTIV HOLDINGS CO (NYSE: VRT)  |  INITIATING COVERAGE (HOLD, $169 TARGET)  |  DRAFT — INTERNAL REVIEW ONLY")
    hrun.font.name = "Calibri"
    hrun.font.size = Pt(7.6)
    hrun.font.color.rgb = MUTED_RGB

    # Running Footer (Pages 2+ and First Page)
    for footer_obj in (sec.footer, sec.first_page_footer):
        fp = footer_obj.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run(f"{DRAFT_BANNER}    |    Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1 & PAGE 2
    # =========================================================================
    build_page_1_tearsheet(doc)
    build_page_2_toc(doc)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, DISCONFIRMING EVIDENCE & RISKS
    # =========================================================================
    add_section_h1(doc, "1. Investment Thesis, Catalysts & Risk Assessment", page_break_before=True)
    add_callout_box(
        doc,
        "Core Investment Stance (HOLD | 12M Target: $169.00 | -5.4% Implied Return):",
        "Vertiv Holdings Co is the purest vertically integrated 'grid-to-chip' AI factory critical infrastructure platform, combining behind-the-meter microgrids (UIG), 800 VDC power architectures co-designed with NVIDIA, direct-to-chip liquid cooling, modular enclosures, and 5,000+ field service engineers. Despite extraordinary 2026 operating velocity (+61.2% Q3 YoY revenue, 25.2% Adj. OP margin, $4,121M Current Deferred Revenue) and a -53.0% share-price pullback off its May 2026 peak, live 4.94% 10Y Treasury yields and a 1.74 Blume-adjusted beta (13.24% WACC) anchor Perpetuity Growth DCF at $107.12/sh, resulting in a balanced HOLD rating at $169.00.",
    )

    # Render Thesis Pillars & Disconfirming Evidence from thesis.md
    add_section_h2(doc, "1.1 Four Core Investment Thesis Pillars")
    sec_pillars = extract_md_section(THESIS_TEXT, "## 2. Four Core Thesis Pillars", "## 3. Disconfirming Evidence")
    render_markdown_block(doc, sec_pillars)
    add_chart_embed(doc, "chart_02_revenue_growth_trajectory.png")

    add_section_h2(doc, "1.2 Disconfirming Evidence, Thesis Kill Criteria & Upgrade Triggers")
    sec_disconf = extract_md_section(THESIS_TEXT, "## 3. Disconfirming Evidence", "## 4. 12-Month Catalyst Calendar")
    render_markdown_block(doc, sec_disconf)

    add_section_h2(doc, "1.3 12-Month Catalyst Calendar (December 2026 – December 2027)")
    sec_cat = extract_md_section(THESIS_TEXT, "## 4. 12-Month Catalyst Calendar")
    render_markdown_block(doc, sec_cat)

    add_section_h2(doc, "1.4 Comprehensive Risk Assessment (12 Risks Across 4 Categories)")
    sec_risks = extract_md_section(RESEARCH_TEXT, "## 9. Comprehensive Risk Assessment", "## 10. Data Sources")
    render_markdown_block(doc, sec_risks)

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Prose + Inline Charts)
    # =========================================================================
    add_section_h1(doc, "2. Company Overview (Company 101)", page_break_before=True)

    add_section_h2(doc, "2.1 Business Description, Scale & Segment Architecture")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 1. Company Overview", "## 2. Company History"))
    add_chart_embed(doc, "chart_03_revenue_by_product_stacked_area.png")
    add_chart_embed(doc, "chart_04_revenue_by_geography_stacked_bar.png")
    add_chart_embed(doc, "chart_05_segment_margin_evolution.png")
    add_chart_embed(doc, "chart_08_sales_by_destination.png")

    add_section_h2(doc, "2.2 Company History & Strategic Transformation")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 2. Company History", "## 3. Management Team"))
    add_chart_embed(doc, "chart_06_ma_strategic_timeline.png")

    add_section_h2(doc, "2.3 Management Team & Corporate Governance")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 3. Management Team", "## 4. Products, Services"))

    add_section_h2(doc, "2.4 Products, Services & Technology Architecture")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 4. Products, Services", "## 5. Customers, Backlog"))
    add_chart_embed(doc, "chart_09_ai_rack_density_liquid_cooling.png")

    add_section_h2(doc, "2.5 Customers, Backlog & Go-to-Market Strategy")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 5. Customers, Backlog", "## 6. Industry Overview"))
    add_chart_embed(doc, "chart_07_backlog_deferred_revenue.png")

    add_section_h2(doc, "2.6 Industry Overview — The AI Factory Power & Thermal Supercycle")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 6. Industry Overview", "## 7. Competitive Landscape"))

    add_section_h2(doc, "2.7 Competitive Landscape & Moat Assessment")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 7. Competitive Landscape", "## 8. Market Opportunity"))
    add_chart_embed(doc, "chart_16_competitive_positioning_matrix.png")

    add_section_h2(doc, "2.8 Market Opportunity (TAM / SAM / SOM)")
    render_markdown_block(doc, extract_md_section(RESEARCH_TEXT, "## 8. Market Opportunity", "## 9. Comprehensive Risk Assessment"))
    add_chart_embed(doc, "chart_15_tam_sam_evolution.png")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_section_h1(doc, "3. Financial Analysis, Projections & Scenario Modeling", page_break_before=True)

    add_section_h2(doc, "3.1 Historical Financial Performance & Operating Trajectory (FY2023A – LTM Q3 2026A)")
    add_body_p(
        doc,
        "Vertiv's financial transformation from FY2023A through LTM Q3 2026A ranks among the strongest multi-year operational inflections in global capital goods. Consolidated Net Sales expanded from $6,863.2M in FY2023A to $8,011.8M in FY2024A (+16.7% YoY), $10,229.9M in FY2025A (+27.7% YoY), and $13,116.6M on an LTM Q3 2026A basis — driven by Q3 2026 revenue surging +61.2% YoY (+55.0% organic) to $4,313.2M (Q3 2026 Form 10-Q, filed 2026-10-28). Crucially, top-line acceleration translated directly into gross and operating margin expansion: GAAP Gross Margin improved +314 bps from 35.0% in FY2023A to 38.1% LTM Q3 2026A, while GAAP Operating Income (EBIT) more than tripled from $872.2M (12.7% margin) to $2,641.7M (20.1% margin) even with Stock-Based Compensation ($57.7M LTM) and acquisition intangible amortization fully expensed.",
    )
    add_body_p(
        doc,
        "On a Non-GAAP basis (excluding intangible amortization, restructuring, and PurgeRite contingent earnout fair-value adjustments), Adjusted Operating Profit reached $3,045.6M (23.2% LTM margin; 25.2% in Q3 2026), up +787 bps vs. FY2023A's 15.4%. GAAP Diluted EPS climbed from $1.19 in FY2023A to $3.41 in FY2025A and $5.34 LTM Q3 2026A (Non-GAAP Adjusted Diluted EPS rose from $1.78 to $6.39 LTM). All primary model statements and DCF Unlevered Free Cash Flows are strictly anchored on US GAAP accounting with SBC treated as a real cash-equivalent economic expense.",
    )
    build_income_statement_table(doc)
    add_chart_embed(doc, "chart_10_gross_margin_trajectory.png")
    add_chart_embed(doc, "chart_11_ebit_ebitda_margin_bridge.png")

    add_section_h2(doc, "3.2 Detailed Projection Assumptions (FY2026E – FY2030E [ASSUMPTION])")
    add_body_p(
        doc,
        "Our 5-year Base Case forecast (FY2026E–FY2030E, Case = 2 in VRT_Financial_Model_2026-11-30.xlsx) anchors FY2026E tightly to 9M 2026 actuals ($9,486.0M) plus Q4 2026 implied guidance ($5,069.3M, yielding $14,555.3M FY26E consolidated revenue, +42.3% YoY) and layers in full-year contributions from the October 2026 acquisitions of UtilityInnovation Group (UIG) and King Environmental Services (KES) starting in FY2027E. Beyond FY2026E, we intentionally model a disciplined deceleration in consolidated revenue growth from +27.6% in FY2027E to +19.9% in FY2028E, +14.1% in FY2029E, and +10.1% in FY2030E (22.3% 5-year CAGR to $27,975.4M) [ASSUMPTION] — avoiding perpetual hypergrowth extrapolation as hyperscaler megaproject buildouts mature.",
    )
    add_bullet_p(
        doc,
        "**Geographic & Offering Revenue Drivers [ASSUMPTION]:** Americas Products (68% of FY26E revenue) lead growth at +57.0% FY26E, +32.0% FY27E (incorporating UIG microgrid ramp and Vera Rubin 800 VDC / liquid-cooling shipments), moderating to +22.0% FY28E, +15.0% FY29E, and +10.0% FY30E. Americas Services & Spares compound robustly (+47.0% FY26E boosted by PurgeRite; +24.0% FY27E tapering to +12.0% FY30E). Asia Pacific moderates from +32.3% FY26E to +9.2% FY30E as hyperscale builds scale across India, Japan, and Southeast Asia. EMEA inflects from +6.4% FY26E (reflecting 9M26 softness offset by Q3's +19.3% organic rebound) to +19.6% FY27E on sovereign AI clusters, ThermoKey, and KES fluid services, tapering to +9.4% FY30E.",
    )
    add_bullet_p(
        doc,
        "**Gross Margin Bridge & Operating Leverage [ASSUMPTION]:** Consolidated GAAP Gross Margin expands +228 bps from 36.3% FY25A to 38.6% FY26E and reaches 40.5% by FY30E (+418 bps cumulative), driven by high-margin liquid cooling & 800 VDC mix, PurgeRite/KES services attachment (44%+ gross margins), Vertiv Operating System (VOS) factory productivity, and fixed-overhead absorption — partially tempered by assumed pricing normalization as industry lead times tighten. SG&A (including embedded ER&D ~4.0%–4.5% of sales and SBC ~0.43%–0.48% of sales) scales from 15.8% of revenue in FY25A to 14.3% FY26E and 13.7% by FY30E, driving GAAP EBIT margin from 17.9% FY25A to 25.6% FY30E (Adjusted OP margin 20.4% to 26.7%).",
    )
    add_bullet_p(
        doc,
        "**CapEx, D&A, Working Capital & Tax Rate [ASSUMPTION]:** To fund North American/EMEA liquid-cooling and switchgear capacity expansions, CapEx steps up from 2.2% of revenue ($220.0M) in FY25A to 4.0% in FY26E ($582.2M) and 3.7% in FY27E ($687.2M), moderating to 3.0% by FY30E ($839.3M) as utilization normalizes. D&A rises with PP&E additions and acquisition intangible amortization ($434.9M FY26E to $736.5M FY30E). Critically, after a massive +$772.6M FY26E working-capital inflow from upfront customer deposits (Current Deferred Revenue peaking at $4,120.5M in Q3 2026), we model conservative NWC cash outflows of -$257.2M FY27E, -$330.5M FY28E, -$220.4M FY29E, and -$119.8M FY30E as deferred revenue normalizes from 31.4% of LTM sales toward 17.0% of FY30E sales. Effective tax rate steps up from 21.5% FY26E to 24.0% by FY28E–FY30E.",
    )
    build_revenue_model_table(doc)

    add_section_h2(doc, "3.3 Cash Flow Generation, Capital Allocation & EPS Trajectory")
    add_body_p(
        doc,
        "Vertiv's cash conversion has become a core pillar of its institutional re-rating. Operating Cash Flow more than quadrupled from $900.5M in FY2023A to $3,665.5M on an LTM Q3 2026A basis, driving Levered Free Cash Flow (CFO less CapEx) to $3,147.2M LTM (24.0% FCF margin; Vertiv-defined Adjusted FCF after capitalized software = $3,140.2M). In FY2026E, strong CFO ($3,725.7M) comfortably funds elevated CapEx ($582.2M) and the $1,450M upfront cash outlay for UtilityInnovation Group (plus ~$400M of earlier 2026 bolt-on M&A across ThermoKey, BMarko, STL, and KES) while still ending FY2026E in a net cash position (-$227.0M Net Debt). From FY2027E to FY2030E, Levered FCF scales from $2,994.9M (temporarily moderated by NWC normalization and peak CapEx) to $5,573.9M, supporting the newly raised $0.40/sh annual dividend ($155M+ annually) and $500M–$1,000M/year of opportunistic share repurchases [ASSUMPTION] that reduce diluted share count from 392.7M to 381.7M by FY30E.",
    )
    build_cash_flow_table(doc)
    add_chart_embed(doc, "chart_12_fcf_cash_conversion.png")
    add_chart_embed(doc, "chart_13_eps_gaap_vs_adjusted.png")

    add_section_h2(doc, "3.4 Balance Sheet, Working Capital Cycle & Investment-Grade Credit Profile")
    add_body_p(
        doc,
        "In March 2026, Vertiv achieved Investment-Grade credit ratings and executed a transformative $2.10B debut offering of 10-year (5.65% due 2036), 20-year (5.80% due 2046), and 30-year (5.95% due 2056) Senior Unsecured Notes alongside a new $2.50B Revolving Credit Facility, fully retiring its legacy floating-rate Term Loan (Form 8-K, filed 2026-03-03). Combined with existing $850M 4.125% notes due 2028 and $600M 4.85% notes due 2031, Vertiv's $2,928.5M Q3 2026 carrying gross debt carries a weighted-average nominal coupon of just 5.12% with zero meaningful maturities until 2028. At September 30, 2026, Cash & Short-Term Investments totaled $3,711.7M (-$783.2M net cash; Gross Debt / LTM EBITDA = 0.96x). Even after deducting $1,450M cash paid for UIG in late October 2026, pro forma Net Debt stands at just $666.8M (~0.19x FY26E EBITDA), reverting to net cash by year-end 2026E and building to $13.2B net cash by FY30E (assuming retirement of the $850M 2028 notes at maturity). Our 3-statement balance sheet balances identically (Check = $0.00) across every historical and projected period in Bear, Base, and Bull scenarios.",
    )
    build_balance_sheet_table(doc)
    add_chart_embed(doc, "chart_25_working_capital_days.png")
    add_chart_embed(doc, "chart_26_debt_maturity_net_cash.png")

    add_section_h2(doc, "3.5 Scenario Analysis (Bear / Base / Bull Framework)")
    add_body_p(
        doc,
        "Because Vertiv's earnings power is highly sensitive to the multi-year slope of hyperscaler AI factory capital spending, we model three fully linked end-to-end operating and valuation scenarios governed by a single workbook selector (Scenarios!C5) and cross-checked with a balanced 25% Bear / 50% Base / 25% Bull probability weighting [ASSUMPTION]:",
    )
    add_bullet_p(
        doc,
        "**Bear Case (Case 1 — AI CapEx Digestion, 25% Probability | Blended Value: $91.39, -48.9%):** Hyperscalers pause GPU cluster expansion in 2027–2028, slowing Americas product growth to +10% FY27E / +6% FY28E and consolidated 5-year revenue CAGR to 12.9% ($18.7B FY30E). Pricing pressure and under-absorbed factory additions hold FY30E GAAP EBIT margin at 19.4% (vs. 25.6% Base), while terminal parameters compress to g = 2.50%, 13.5x Exit EV/EBITDA, and 16.0x FY27E Comps.",
    )
    add_bullet_p(
        doc,
        "**Base Case (Case 2 — Disciplined AI Factory Buildout, 50% Probability | Blended Value: $169.21, -5.3%):** Sustains strong Vera Rubin 800 VDC and liquid-cooling adoption alongside UIG/PurgeRite scaling, delivering a 22.3% 5-year revenue CAGR ($28.0B FY30E) and 25.6% FY30E GAAP EBIT margin, valued at g = 3.50%, 17.0x Exit EV/EBITDA, and 20.0x peer-median FY27E Comps.",
    )
    add_bullet_p(
        doc,
        "**Bull Case (Case 3 — Gigawatt AI Supercycle, 25% Probability | Blended Value: $244.47, +36.8%):** Unconstrained sovereign AI and gigawatt-scale Rubin Ultra buildouts sustain 29.3% 5-year revenue CAGR ($37.0B FY30E) with 28.8% FY30E GAAP EBIT margin on liquid-cooling pricing power and UIG cross-sell pull-through, valued at g = 3.50% (strictly capped at nominal GDP ceiling), 20.0x Exit EV/EBITDA, and 22.5x FY27E Comps.",
    )
    build_scenarios_table(doc)
    add_chart_embed(doc, "chart_14_scenario_revenue_comparison.png")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & 12-MONTH PRICE TARGET
    # =========================================================================
    add_section_h1(doc, "4. Valuation Analysis & 12-Month Price Target", page_break_before=True)

    add_section_h2(doc, "4.1 Executive Valuation Tension & Rating Determination")
    sec_v1 = extract_md_section(VALUATION_TEXT, "### The Core Valuation Tension", "## 2. Financial Forecast Summary")
    render_markdown_block(doc, sec_v1)

    add_section_h2(doc, "4.2 Weighted Average Cost of Capital (Gross-Capitalization CAPM)")
    add_body_p(
        doc,
        "We construct Vertiv's Weighted Average Cost of Capital strictly on Gross Capitalization weights (E / (E + D + P) = 95.99%; D / (E + D + P) = 4.01%; Preferred = 0.00%) so Vertiv's Q3 2026 net cash balance never generates an artificial negative debt weight. Anchored to the live 4.936% 10-year US Treasury yield (^TNX close on 2026-11-27), Vertiv's 5-year monthly equity beta of 2.108 (Blume-adjusted to 1.739 via (2/3)*Raw + (1/3)*1.0), and a 5.00% institutional US ERP [ASSUMPTION], Cost of Equity stands at 13.63%. Paired with a 5.12% pre-tax weighted-average coupon across Vertiv's Investment-Grade Senior Notes (3.89% after-tax at 24.0% marginal tax rate), Gross-Capitalization WACC equals 13.24%.",
    )
    build_wacc_table(doc)

    add_section_h2(doc, "4.3 Discounted Cash Flow (DCF) Valuation — Explicit UFCF & Equity Bridge")
    add_body_p(
        doc,
        "Our 5-year DCF links every operating line live from the 3-statement model (FY2026E–FY2030E) with Stock-Based Compensation fully expensed in GAAP EBIT and UFCF, discounted using end-of-year (EOY) periods t = 1..5 at 13.24% WACC. Critically, because Q3 2026 Balance Sheet Cash ($3,711.7M) predates the October 26–27, 2026 closing of UtilityInnovation Group ($1,450.0M upfront cash paid, Form 8-K filed 2026-10-27), our Enterprise-to-Equity bridge explicitly deducts the $1,450.0M subsequent-event cash outflow alongside $2,928.5M gross debt so UIG's projected FY27E–FY30E cash flows are never double-counted. Diluted shares (392.68M) are built via the Treasury Stock Method (385.03M Q3 basic shares + 2.08M unvested RSUs + 5.57M net ITM options from 7.20M options at $40.42 WAEP). Under Perpetuity Growth (g = 3.50%, 69.4% TV share of EV — squarely within the 50%–70% mature-company diagnostic band), DCF implies $107.12/sh (-40.1%); under Exit Multiple (17.0x FY30E GAAP EBITDA of $7,888.0M, a conservative 3.0x discount to the 20.0x peer median), DCF implies $214.98/sh (+20.3%).",
    )
    build_dcf_tables(doc)
    add_chart_embed(doc, "chart_29_dcf_value_bridge_waterfall.png")

    add_section_h2(doc, "4.4 Sensitivity Analysis & Reverse-DCF Beta-Compression Framework")
    add_body_p(
        doc,
        "Because Vertiv's 13.24% WACC reflects both elevated 4.94% 10Y Treasury yields and historical 2.11 raw equity beta from Vertiv's post-SPAC turnaround volatility, intrinsic DCF value is exceptionally sensitive to discount-rate normalization. As illustrated in Figure 19 and Tables 12A–12B, each -100 bps reduction in WACC lifts Perpetuity Growth DCF value by +$13.38/sh (+12.5%) and Exit Multiple DCF by +$9.23/sh (+4.3%). If sustained Investment-Grade execution compresses Vertiv's Blume beta from 1.74 toward electrical-industrial peers Eaton (1.14) and Schneider Electric (1.20) — lowering WACC toward ~10.65%–11.24% — our Blended 12-Month Target Price rises above $207/sh (+16% upside, BUY territory). Conversely, at today's 13.24% WACC, pure PGM DCF prices in Bull-Case compounding (>28% 5Y CAGR and >28% margins) to justify $178.71.",
    )
    add_chart_embed(doc, "chart_28_dcf_sensitivity_heatmap.png", width_in=5.55)

    add_section_h2(doc, "4.5 Comparable Company Analysis (10 Electrical, Thermal & Data-Center Peers)")
    add_body_p(
        doc,
        "We benchmark Vertiv against 10 institutional peers spanning critical electrical power (Eaton, Schneider Electric, ABB, GE Vernova), commercial HVAC & liquid-cooling thermal rivals (Johnson Controls, Trane Technologies, Carrier Global, nVent Electric, Modexus Solutions fka Modine), and grid-infrastructure engineering (Quanta Services), all marked to 2026-11-27 closing prices and translated to USD at spot FX (EUR/USD = 1.0972; CHF/USD = 1.1983). On LTM numbers, Vertiv's 23.1x Pro Forma EV/EBITDA sits modestly above the 20.0x peer median, but on forward FY2027E earnings ($4,895.3M GAAP EBITDA; $9.30 Adj. Diluted EPS), Vertiv trades at just 14.5x EV/EBITDA and 19.2x Forward P/E — a steep -28% EV/EBITDA discount to peers despite leading the group in both projected revenue growth (+42.3% FY26E / +27.6% FY27E vs. 22.3% peer median) and EBITDA margin (23.3% LTM / 26.4% FY27E vs. 18.5% peer median). Applying the 20.0x peer median multiple to FY2027E GAAP EBITDA implies $247.63/sh (+38.6% upside; 25th–75th percentile range: $210.20–$256.49/sh), while our 0%-weighted Forward P/E cross-check (19.1x peer median x $9.30 FY27E Adj. EPS) yields $177.80/sh (-0.5%).",
    )
    build_comps_table(doc)
    add_chart_embed(doc, "chart_30_comps_growth_vs_multiple.png")
    add_chart_embed(doc, "chart_31_peer_multiples_comparison.png")

    add_section_h2(doc, "4.6 Valuation Reconciliation, Football Field & Catalysts to Target")
    add_body_p(
        doc,
        "We anchor our 12-month Price Target on an explicit 50% DCF Perpetuity Growth ($107.12) / 25% DCF Exit Multiple ($214.98) / 25% Trading Comps ($247.63) weighting — balancing long-term intrinsic cash-flow discipline with Vertiv's industry-leading peer growth and margin profile. Precedent M&A transactions are assigned 0% weight (cross-check only) because an acquisition of a ~$70B market-cap platform is improbable in the near term. The resulting blended value of $169.21 ($169.00 rounded) implies -5.4% price return (-5.2% total return including the 0.22% dividend yield), matching our 25%/50%/25% probability-weighted scenario value ($168.57) and our Forward P/E cross-check ($177.80) within ~5%, and supporting an objective HOLD initiation rating.",
    )
    build_val_summary_tables(doc)
    add_chart_embed(doc, "chart_32_valuation_football_field.png")

    sec_cat_v = extract_md_section(VALUATION_TEXT, "## 7. Key Catalysts & Risks to Price Target")
    render_markdown_block(doc, sec_cat_v)

    # =========================================================================
    # SECTION 5: APPENDICES, DATA SOURCES & MANDATORY DISCLOSURES
    # =========================================================================
    add_section_h1(doc, "5. Appendices, Data Sources & Mandatory Disclosures", page_break_before=True)

    add_section_h2(doc, "Appendix A: Treasury Stock Method Diluted Share Build & GAAP vs. Non-GAAP Bridge")
    ws_d = WB["DCF"]
    tsm_rows = [
        ["Basic Common Shares Outstanding (Q3 2026 BS, Sept 30, 2026)", fmt_num(ws_d.cell(56, 3).value, 2), "M sh", str(ws_d.cell(56, 5).value)],
        ["Unvested Restricted Stock Units (RSUs, $0 Strike — 100% Dilutive)", fmt_num(ws_d.cell(57, 3).value, 2), "M sh", str(ws_d.cell(57, 5).value)],
        ["Stock Options Outstanding (Adjusted for 9M 2026 Exercises)", fmt_num(ws_d.cell(58, 3).value, 2), "M sh", str(ws_d.cell(58, 5).value)],
        ["Weighted-Average Exercise Price (WAEP) of Remaining Options", fmt_px(ws_d.cell(59, 3).value, 2), "$/sh", str(ws_d.cell(59, 5).value)],
        ["Net Dilutive Option Shares [TSM at $178.71 Close]", fmt_num(ws_d.cell(60, 3).value, 2), "M sh", str(ws_d.cell(60, 5).value)],
        ["Total Fully Diluted Shares Outstanding (TSM)", fmt_num(ws_d.cell(61, 3).value, 2), "M sh", str(ws_d.cell(61, 5).value)],
    ]
    add_styled_table(
        doc,
        headers=["TSM Share Count Component", "Value", "Units", "Primary Source / Methodology"],
        rows=tsm_rows,
        col_widths=[2.50, 0.72, 0.52, 3.46],
        right_align_cols={1},
        bold_rows={5},
        shaded_rows={5},
        font_size=7.8,
        caption="Table 16 - Treasury Stock Method (TSM) Fully Diluted Share Count Build",
        source="Vertiv Q3 2026 Form 10-Q Balance Sheet & FY2025 Form 10-K Note 14; VRT_Financial_Model_2026-11-30.xlsx DCF tab.",
    )

    add_section_h2(doc, "Appendix B: Data Sources & Primary Filing References")
    add_body_p(
        doc,
        "All historical financial statements, segment disaggregations, executive biographies, debt terms, and M&A disclosures in this draft are extracted directly from primary SEC EDGAR filings (CIK 0001674101) and dated public releases. Clickable source hyperlinks are provided below:",
        space_after=4.0,
    )
    sources_catalog = [
        ("SEC EDGAR Primary Filings (Vertiv Holdings Co, CIK 0001674101)", [
            ("FY2025 Form 10-K (filed 2026-02-13)", "https://www.sec.gov/Archives/edgar/data/1674101/000167410126000008/vrt-20251231.htm"),
            ("Q3 2026 Form 10-Q (filed 2026-10-28)", "https://www.sec.gov/Archives/edgar/data/1674101/000162828026067893/vrt-20260930.htm"),
            ("Q3 2026 Earnings Release Form 8-K (filed 2026-10-28)", "https://www.sec.gov/Archives/edgar/data/1674101/000162828026067707/q32026exhibit991vrt10282026.htm"),
            ("2026 Definitive Proxy Statement DEF 14A (filed 2026-04-24)", "https://www.sec.gov/Archives/edgar/data/1674101/000119312526174898/d18663ddef14a.htm"),
            ("UtilityInnovation Group (UIG) Closing Form 8-K (filed 2026-10-27)", "https://www.sec.gov/Archives/edgar/data/1674101/000162828026067393/exhibit991vrt-q42026102720.htm"),
            ("King Environmental Services (KES) Closing Form 8-K (filed 2026-10-26)", "https://www.sec.gov/Archives/edgar/data/1674101/000162828026067127/exhibit991vrt-q42026102620.htm"),
            ("Quarterly Dividend Increase (+60% to $0.40/sh) Form 8-K (filed 2026-11-13)", "https://www.sec.gov/Archives/edgar/data/1674101/000162828026073564/exhibit991vrt-q42026divide.htm"),
            ("$2.1B Investment-Grade Senior Notes & $2.5B RCF Form 8-K (filed 2026-03-03)", "https://www.sec.gov/Archives/edgar/data/1674101/000119312526088484/d105148dex991.htm"),
            ("SEC EDGAR XBRL CompanyFacts API (CIK0001674101, verified 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001674101.json"),
        ]),
        ("Industry, Technology & Peer Primary Releases", [
            ("NVIDIA & Vertiv 800 VDC AI Factory Collaboration (2025-10-13)", "https://www.vertiv.com/en-us/about/news-and-events/corporate-news/from-vision-to-readiness-vertiv-collaborates-with-nvidia-to-advance-800-vdc-platform-designs-to-power-the-next-generation-of-ai-factories/"),
            ("NVIDIA Vera Rubin DSX Near-Zero-Water Cooling Release (2026-10-21)", "https://investor.nvidia.com/news/press-release-details/2026/European-Ecosystem-Builds-Worlds-Most-Efficient-AI-Factories-With-NVIDIA-DSX/default.aspx"),
            ("Modexus Solutions (fka Modine Manufacturing, NYSE: MOD) Spin-Off & Name Change DEF 14A (2026-11-13)", "https://www.sec.gov/Archives/edgar/data/67347/000110465926115309/mod-20261113xdef14a.htm"),
            ("Yahoo Finance Market Data — VRT, 10 Comparable Peers, ^TNX, EURUSD=X, CHFUSD=X (2026-11-27 close)", "https://finance.yahoo.com/quote/VRT/"),
        ]),
    ]
    for cat_title, items in sources_catalog:
        add_section_h3(doc, cat_title)
        for label, url in items:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2.5)
            rb = p.add_run("• ")
            rb.font.name = "Calibri"
            rb.font.size = Pt(8.8)
            rb.font.bold = True
            rb.font.color.rgb = NAVY_RGB
            add_hyperlink(p, label, url, font_size=8.8)

    add_section_h2(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    add_callout_box(
        doc,
        "DRAFT STATUS NOTICE:",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. Do not distribute externally, publish, or rely upon this draft as a final investment publication.",
        fill_hex=AMBER_BG_HEX,
        border_hex=AMBER_BORDER_HEX,
    )
    add_bullet_p(
        doc,
        "**Not Investment Advice / No Solicitation:** This draft is prepared solely for internal research evaluation and educational/workflow review. It does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security, including Vertiv Holdings Co (NYSE: VRT) or any comparable company referenced herein. Investors should consult qualified financial, legal, and tax advisors before making any investment decision.",
    )
    add_bullet_p(
        doc,
        "**Data Sources, Forward Assumptions & Accounting Basis:** Historical financials are sourced from primary SEC EDGAR filings cited in Appendix B (FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 Forms 8-K, and 2026 DEF 14A). All forward financial estimates, market-size forecasts, discount rates, and scenario projections represent illustrative draft analyst assumptions tagged [ASSUMPTION] subject to independent human verification. Any figure lacking primary filing verification is explicitly labeled [UNSOURCED]. US GAAP metrics (with Stock-Based Compensation fully expensed) are separated and reconciled from Non-GAAP Adjusted metrics throughout this report.",
    )
    add_bullet_p(
        doc,
        "**Rating System & Valuation Methodology:** Standardized rating thresholds apply to 12-month expected price return relative to closing market price as of 2026-11-27 ($178.71): BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%). Our $169.00 target price (-5.4%, HOLD) reflects a blended weighting of 50% DCF Perpetuity Growth, 25% DCF Exit Multiple, and 25% FY2027E EV/EBITDA Trading Comps.",
    )
    add_styled_table(
        doc,
        headers=["Review Role", "Assigned Reviewer / Status", "Date"],
        rows=[
            ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "[DATE]"],
            ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "[DATE]"],
            ["Compliance / Publication Gate", "DRAFT — NOT APPROVED FOR EXTERNAL DISTRIBUTION", "2026-11-30"],
        ],
        col_widths=[2.10, 3.60, 1.50],
        right_align_cols=set(),
        bold_rows={2},
        shaded_rows={2},
        font_size=8.4,
        caption="Internal Analyst Review & Sign-Off Block",
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"SUCCESS: Wrote {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()

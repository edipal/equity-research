#!/usr/bin/env python3
"""
Programmatic Institutional Initiation Report Builder for adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF).
Reads cached values directly from ADDDF_Financial_Model_2026-11-30.xlsx, parses Task 1 & Task 3
prose cleanly (zero raw markdown tokens), embeds all 24 300-DPI PNG charts sequentially, and
outputs research/companies/ADDDF/reports/ADDDF_Initiation_Report_2026-11-30.docx.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

import docx
import openpyxl
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/ADDDF")
MODEL_PATH = ROOT / "models" / "ADDDF_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "ADDDF_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "ADDDF_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "ADDDF_Initiation_Report_2026-11-30.docx"

# Institutional Color Palette (matching charts & Excel)
HEX_NAVY = "1B365D"
HEX_BLUE = "2B6CB0"
HEX_TEAL = "1D7A74"
HEX_SLATE = "4A5568"
HEX_AMBER = "D97706"
HEX_LIGHT_BG = "EDF2F7"
HEX_ALT_ROW = "F7FAFC"
HEX_TOTAL_BG = "E2E8F0"
HEX_BANNER_BG = "FFFBEB"
HEX_BORDER = "CBD5E0"

RGB_NAVY = RGBColor(0x1B, 0x36, 0x5D)
RGB_BLUE = RGBColor(0x2B, 0x6C, 0xB0)
RGB_TEAL = RGBColor(0x1D, 0x7A, 0x74)
RGB_SLATE = RGBColor(0x4A, 0x55, 0x68)
RGB_DARK = RGBColor(0x1A, 0x20, 0x2C)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x1F, 0x7A, 0x4C)
RGB_RED = RGBColor(0xC5, 0x30, 0x30)
RGB_AMBER = RGBColor(0x92, 0x40, 0x0E)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# =============================================================================
# XML & Styling Helpers
# =============================================================================
def set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def set_table_borders(table, border_hex: str = HEX_BORDER, inside_h: bool = True, inside_v: bool = False) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    spec = {
        "top": ("single", "6", HEX_NAVY),
        "bottom": ("single", "8", HEX_NAVY),
        "left": ("none", "0", "auto"),
        "right": ("none", "0", "auto"),
        "insideH": ("single" if inside_h else "none", "4", border_hex),
        "insideV": ("single" if inside_v else "none", "4", border_hex),
    }
    for side, (val, sz, col) in spec.items():
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), col)
        borders.append(el)
    tbl_pr.append(borders)


def set_table_borderless(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tbl_pr.append(borders)


def set_box_borders(cell, color_hex: str = HEX_NAVY, sz: str = "8") -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for side in ("top", "bottom", "left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color_hex)
        borders.append(el)
    tc_pr.append(borders)


def prevent_row_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 8.5) -> None:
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = RGB_DARK, base_bold: bool = False, base_italic: bool = False) -> None:
    """
    Parse inline markdown (**bold**, *italic*, `code`) into clean native Word runs
    with ZERO raw markdown tokens remaining in output text.
    """
    # Strip any stray markdown escapes or triple asterisks
    s = text.replace("***", "**")
    token_re = re.compile(r"(\*\*[^*]+?\*\*|\*[^*]+?\*|`[^`]+?`)")
    pos = 0
    for m in token_re.finditer(s):
        if m.start() > pos:
            chunk = s[pos:m.start()].replace("`", "").replace("**", "")
            if chunk:
                r = p.add_run(chunk)
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color
                r.bold = base_bold
                r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        pos = m.end()
    if pos < len(s):
        rem = s[pos:].replace("`", "").replace("**", "")
        if rem:
            r = p.add_run(rem)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    if level == 1:
        p = doc.add_paragraph(style="Heading 1")
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        # Bottom Navy border accent
        p_pr = p._p.get_or_add_pPr()
        p_bdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        p_pr.append(p_bdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    elif level == 2:
        p = doc.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = RGB_BLUE
    else:
        p = doc.add_paragraph(style="Heading 3")
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, symbol: str = "• ", space_after: float = 3.5, size: float = 9.3, left_indent: float = 0.22) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(left_indent)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    sr = p.add_run(symbol)
    sr.font.name = "Calibri"
    sr.font.size = Pt(size)
    sr.font.bold = True
    sr.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_row_indices: set[int] | None = None,
    shade_row_indices: set[int] | None = None,
    italic_row_indices: set[int] | None = None,
    font_size: float = 7.8,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    bold_row_indices = bold_row_indices or set()
    shade_row_indices = shade_row_indices or set()
    italic_row_indices = italic_row_indices or set()

    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for c_idx, h_txt in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        if col_widths:
            cell.width = Inches(col_widths[c_idx])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h_txt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for r_idx, row_vals in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        prevent_row_split(row)
        is_bold = r_idx in bold_row_indices
        is_shade = r_idx in shade_row_indices
        is_italic = r_idx in italic_row_indices
        bg = HEX_TOTAL_BG if is_shade else (HEX_ALT_ROW if r_idx % 2 == 1 else None)
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            if col_widths:
                cell.width = Inches(col_widths[c_idx])
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.italic = is_italic
            r.font.color.rgb = RGB_NAVY if is_bold else RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.italic = True
        sr.font.color.rgb = RGB_MUTED


# Sequential figure counter
FIG_COUNTER = 0


def add_figure_chart(doc: Document, filename: str, title: str, source: str, width_in: float = 5.85) -> int:
    global FIG_COUNTER
    FIG_COUNTER += 1
    img_path = CHART_DIR / filename
    assert img_path.exists(), f"Missing chart file: {img_path}"

    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(f"Figure {FIG_COUNTER} - {title}")
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = RGB_NAVY

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(1)
    img_p.paragraph_format.space_after = Pt(1)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(1)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = RGB_MUTED
    return FIG_COUNTER


# =============================================================================
# Formatting Helpers for Excel Values
# =============================================================================
def fmt_num(v: Any, dec: int = 0) -> str:
    if v is None or v == "—":
        return "—"
    if isinstance(v, str):
        return v
    if abs(float(v)) < 0.005 and dec == 0:
        return "0"
    if float(v) < 0:
        return f"({abs(float(v)):,.{dec}f})"
    return f"{float(v):,.{dec}f}"


def fmt_eur(v: Any, dec: int = 2) -> str:
    if v is None:
        return "—"
    if float(v) < 0:
        return f"(€{abs(float(v)):,.{dec}f})"
    return f"€{float(v):,.{dec}f}"


def fmt_usd(v: Any, dec: int = 2) -> str:
    if v is None:
        return "—"
    return f"${float(v):,.{dec}f}"


def fmt_pct(v: Any, dec: int = 1, signed: bool = False) -> str:
    if v is None or isinstance(v, str):
        return "—" if v is None else v
    pct = float(v) * 100.0
    if signed:
        return f"{pct:+.{dec}f}%"
    return f"{pct:.{dec}f}%"


def fmt_mult(v: Any, dec: int = 1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v):.{dec}f}x"


# =============================================================================
# Parse Research Document Sections (Clean Conversion, Zero Raw Markdown)
# =============================================================================
def parse_research_sections(md_text: str) -> dict[str, list[str]]:
    sections: dict[str, list[str]] = {}
    current = "HEADER"
    sections[current] = []
    for line in md_text.splitlines():
        m = re.match(r"^##\s+(\d+)\.\s+(.+)$", line.strip())
        if m:
            current = f"{m.group(1)}. {m.group(2).strip()}"
            sections[current] = []
        else:
            sections[current].append(line)
    return sections


def render_markdown_lines(doc: Document, lines: list[str]) -> None:
    i = 0
    while i < len(lines):
        raw = lines[i].strip()
        if not raw or raw == "---":
            i += 1
            continue
        if raw.startswith("### "):
            add_section_heading(doc, raw[4:].strip(), level=2)
            i += 1
            continue
        if raw.startswith("#### "):
            add_section_heading(doc, raw[5:].strip(), level=3)
            i += 1
            continue
        if raw.startswith("|") and raw.endswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = []
            for tl in tbl_lines:
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if all(set(c) <= set("-: ") for c in cells):
                    continue
                parsed.append(cells)
            # Check if next non-empty line is italic *Source: ...*
            src_line = None
            while i < len(lines) and not lines[i].strip():
                i += 1
            if i < len(lines) and lines[i].strip().lower().startswith("*source:"):
                src_line = lines[i].strip().strip("*").replace("Source:", "").replace("`", "").strip()
                i += 1
            if len(parsed) >= 2:
                headers = [h.replace("**", "").replace("`", "") for h in parsed[0]]
                body_rows = parsed[1:]
                bold_idx = set()
                shade_idx = set()
                italic_idx = set()
                for r_i, row in enumerate(body_rows):
                    c0 = row[0]
                    if c0.startswith("**") or "Total" in c0 or "Consolidated" in c0 or "Peer Median" in c0 or "adidas AG" in c0:
                        bold_idx.add(r_i)
                    if "Total" in c0 or "Consolidated" in c0 or "Peer Median" in c0 or "adidas AG" in c0:
                        shade_idx.add(r_i)
                    if c0.startswith("*") and not c0.startswith("**"):
                        italic_idx.add(r_i)
                clean_rows = [[c.replace("**", "").replace("*", "").replace("`", "") for c in row] for row in body_rows]
                ncols = len(headers)
                # Distribute 7.0 inches cleanly
                first_w = 1.95 if ncols <= 7 else 1.45
                other_w = (7.0 - first_w) / max(ncols - 1, 1)
                widths = [first_w] + [other_w] * (ncols - 1)
                add_styled_table(
                    doc, headers, clean_rows, col_widths=widths,
                    right_align_from=1, bold_row_indices=bold_idx,
                    shade_row_indices=shade_idx, italic_row_indices=italic_idx,
                    font_size=7.6 if ncols <= 8 else 6.8,
                    source=src_line,
                )
            continue
        if raw.startswith("- "):
            add_bullet_p(doc, raw[2:].strip(), symbol="• ")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.+)$", raw)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}. ", left_indent=0.26)
            i += 1
            continue
        if raw.startswith("*") and raw.endswith("*") and len(raw) > 2:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, raw[1:-1], base_size=8.5, base_color=RGB_MUTED, base_italic=True)
            i += 1
            continue
        add_body_p(doc, raw)
        i += 1


# =============================================================================
# Main Assembly
# =============================================================================
def main() -> None:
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

    # Extract headline locked metrics from Excel
    spot_eur = float(ws_val["B7"].value)       # 173.85
    spot_usd = float(ws_val["C7"].value)       # 183.17
    tp_eur = float(ws_val["B9"].value)         # 226.00
    tp_eur_unr = float(ws_val["B8"].value)     # 225.67
    tp_usd = float(ws_val["C9"].value)         # 247.97
    ret_pct = float(ws_val["B10"].value)       # 0.3000
    tot_ret_pct = float(ws_val["B11"].value)   # 0.3161
    mcap_eur = float(ws_val["B12"].value)      # 29973.5
    mcap_usd = float(ws_val["C12"].value)      # 32887.3
    ev_eur = float(ws_val["B13"].value)        # 34711.5
    ev_usd = float(ws_val["C13"].value)        # 38085.9
    wacc_val = float(ws_val["B14"].value)      # 0.0797
    tg_val = float(ws_val["C14"].value)        # 0.0250
    fx_val = float(ws_val["B15"].value)        # 1.097213
    w52_lo = float(ws_val["B24"].value)        # 129.95
    w52_hi = float(ws_val["D24"].value)        # 188.80
    shares_dil = float(ws_dcf["B58"].value)    # 172.41
    dcf_perp_eur = float(ws_dcf["B59"].value)  # 249.35
    dcf_exit_eur = float(ws_dcf["C59"].value)  # 270.37

    doc = Document()

    # Page setup: Letter, 0.75" left/right, 0.65" top/bottom -> 7.0" printable width
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    section.top_margin = Inches(0.60)
    section.bottom_margin = Inches(0.60)
    section.different_first_page_header_footer = True

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Running Header (Pages 2+)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    h_run = hp.add_run("adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF)  |  INITIATING COVERAGE  |  DRAFT — INTERNAL REVIEW ONLY")
    h_run.font.name = "Calibri"
    h_run.font.size = Pt(7.8)
    h_run.font.color.rgb = RGB_MUTED

    # Running Footer (Page 1 and Pages 2+)
    for ftr in (section.first_page_footer, section.footer):
        fp = ftr.paragraphs[0]
        fp.paragraph_format.space_before = Pt(2)
        fp.paragraph_format.space_after = Pt(0)
        ftbl = ftr.add_table(rows=1, cols=2, width=Inches(7.0))
        set_table_borderless(ftbl)
        ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        c_left, c_right = ftbl.rows[0].cells[0], ftbl.rows[0].cells[1]
        c_left.width = Inches(5.4)
        c_right.width = Inches(1.6)
        lp = c_left.paragraphs[0]
        lr = lp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
        lr.font.name = "Calibri"
        lr.font.size = Pt(7.5)
        lr.font.bold = True
        lr.font.color.rgb = RGB_AMBER
        rp = c_right.paragraphs[0]
        rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r1 = rp.add_run("Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.5)
        r1.font.color.rgb = RGB_MUTED
        r_pg = rp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        r2 = rp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.5)
        r2.font.color.rgb = RGB_MUTED
        r_num = rp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        r_num.font.color.rgb = RGB_MUTED
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Notice Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(b_tbl)

    c_draft = b_tbl.rows[0].cells[0]
    c_draft.width = Inches(7.0)
    set_cell_shading(c_draft, HEX_BANNER_BG)
    set_box_borders(c_draft, HEX_AMBER, sz="6")
    set_cell_margins(c_draft, top=30, bottom=30, left=80, right=80)
    dp = c_draft.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.font.bold = True
    dr.font.color.rgb = RGB_AMBER

    c_title = b_tbl.rows[1].cells[0]
    c_title.width = Inches(7.0)
    set_cell_shading(c_title, HEX_NAVY)
    set_cell_margins(c_title, top=70, bottom=70, left=100, right=100)
    tp = c_title.paragraphs[0]
    tp.paragraph_format.space_before = Pt(0)
    tp.paragraph_format.space_after = Pt(1)
    tr1 = tp.add_run("INITIATING COVERAGE  |  ")
    tr1.font.name = "Calibri"
    tr1.font.size = Pt(12.5)
    tr1.font.bold = True
    tr1.font.color.rgb = RGBColor(0xF6, 0xAD, 0x55)
    tr2 = tp.add_run("adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF)")
    tr2.font.name = "Calibri"
    tr2.font.size = Pt(12.5)
    tr2.font.bold = True
    tr2.font.color.rgb = RGB_WHITE

    tp2 = c_title.add_paragraph()
    tp2.paragraph_format.space_before = Pt(0)
    tp2.paragraph_format.space_after = Pt(0)
    tr3 = tp2.add_run("Global Athletic Footwear & Apparel (DAX 40 / EU-Endorsed IFRS)  |  Report Date: Nov 30, 2026  |  Market Anchor: Nov 27, 2026")
    tr3.font.name = "Calibri"
    tr3.font.size = Pt(7.9)
    tr3.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE0)

    sp_tiny = doc.add_paragraph()
    sp_tiny.paragraph_format.space_before = Pt(1)
    sp_tiny.paragraph_format.space_after = Pt(1)

    # Top Split Panel: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    top_tbl._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    set_table_borderless(top_tbl)
    left_cell, right_cell = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_cell.width = Inches(2.90)
    right_cell.width = Inches(4.10)
    top_tbl.columns[0].width = Inches(2.90)
    top_tbl.columns[1].width = Inches(4.10)
    set_cell_margins(left_cell, top=40, bottom=40, left=60, right=60)
    set_cell_margins(right_cell, top=0, bottom=0, left=55, right=0)

    # Nested KPI Rating Table in Left Cell
    kpi_rows = [
        ("Rating", "Buy"),
        ("Current Price (2026-11-27)", f"€{spot_eur:.2f} (ADS.DE) | ${spot_usd:.2f} (ADDDF)"),
        ("12M Price Target", f"€{tp_eur:.2f} (ADS.DE) | ${tp_usd:.2f} (ADDDF)"),
        ("Implied 12M Return", f"+{ret_pct*100:.1f}% (+{tot_ret_pct*100:.1f}% Total Return)"),
        ("52-Week Range (ADS.DE)", f"€{w52_lo:.2f} - €{w52_hi:.2f}"),
        ("Market Cap", f"€{mcap_eur/1000:.1f}B (${mcap_usd/1000:.1f}B)"),
        ("Enterprise Value", f"€{ev_eur/1000:.1f}B (${ev_usd/1000:.1f}B)"),
        ("EUR WACC / Terminal g", f"{wacc_val*100:.2f}% / {tg_val*100:.2f}%"),
        ("FX Parity (EUR/USD)", f"{fx_val:.4f} (1:1 Ordinary)"),
    ]
    left_cell.paragraphs[0].paragraph_format.space_before = Pt(0)
    left_cell.paragraphs[0].paragraph_format.space_after = Pt(0)
    set_cell_shading(left_cell, HEX_ALT_ROW)
    set_box_borders(left_cell, HEX_BORDER, sz="6")

    first_p = left_cell.paragraphs[0]
    first_p.paragraph_format.space_before = Pt(0)
    first_p.paragraph_format.space_after = Pt(1.5)
    r_hdr = first_p.add_run("INVESTMENT SUMMARY & KEY DATA")
    r_hdr.font.name = "Calibri"
    r_hdr.font.size = Pt(8.0)
    r_hdr.font.bold = True
    r_hdr.font.color.rgb = RGB_NAVY

    for k, v in kpi_rows:
        kp = left_cell.add_paragraph()
        kp.paragraph_format.space_before = Pt(0)
        kp.paragraph_format.space_after = Pt(1.0)
        kp.paragraph_format.line_spacing = 1.03
        rk = kp.add_run(f"{k}: ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.6)
        rk.font.bold = True
        rk.font.color.rgb = RGB_SLATE
        rv = kp.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.9 if k in ("Rating", "12M Price Target") else 7.6)
        rv.font.bold = k in ("Rating", "12M Price Target", "Implied 12M Return")
        rv.font.color.rgb = RGB_GREEN if k in ("Rating", "Implied 12M Return") else RGB_NAVY

    # Analyst Review Block inside Left Cell bottom
    ap_sep = left_cell.add_paragraph()
    ap_sep.paragraph_format.space_before = Pt(3)
    ap_sep.paragraph_format.space_after = Pt(1.0)
    p_pr = ap_sep._p.get_or_add_pPr()
    p_pr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="2" w:color="{HEX_BORDER}"/></w:pBdr>'))
    ar1 = ap_sep.add_run("Prepared for Review By: ")
    ar1.font.name = "Calibri"
    ar1.font.size = Pt(7.3)
    ar1.font.bold = True
    ar1.font.color.rgb = RGB_SLATE
    ar2 = ap_sep.add_run("[ANALYST NAME — REVIEW REQUIRED]")
    ar2.font.name = "Calibri"
    ar2.font.size = Pt(7.3)
    ar2.font.bold = True
    ar2.font.color.rgb = RGB_NAVY

    ap2 = left_cell.add_paragraph()
    ap2.paragraph_format.space_before = Pt(0)
    ap2.paragraph_format.space_after = Pt(0)
    ar3 = ap2.add_run("Review Date: 2026-11-30  |  DRAFT — INTERNAL REVIEW ONLY")
    ar3.font.name = "Calibri"
    ar3.font.size = Pt(7.0)
    ar3.font.color.rgb = RGB_MUTED

    # Right Cell: Figure 1 Stock Chart
    global FIG_COUNTER
    FIG_COUNTER += 1
    rc_p = right_cell.paragraphs[0]
    rc_p.paragraph_format.space_before = Pt(0)
    rc_p.paragraph_format.space_after = Pt(1.5)
    rc_r = rc_p.add_run(f"Figure {FIG_COUNTER} - adidas AG (ADS.DE) 24M Price vs. DAX 40 & Nike")
    rc_r.font.name = "Calibri"
    rc_r.font.size = Pt(8.1)
    rc_r.font.bold = True
    rc_r.font.color.rgb = RGB_NAVY

    rc_img = right_cell.add_paragraph()
    rc_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc_img.paragraph_format.space_before = Pt(0)
    rc_img.paragraph_format.space_after = Pt(1)
    rc_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_vs_dax_nke.png"), width=Inches(3.45))

    rc_src = right_cell.add_paragraph()
    rc_src.paragraph_format.space_before = Pt(0)
    rc_src.paragraph_format.space_after = Pt(0)
    rc_sr = rc_src.add_run("Source: Yahoo Finance daily closes through 2026-11-27; internal draft target [ASSUMPTION].")
    rc_sr.font.name = "Calibri"
    rc_sr.font.size = Pt(6.8)
    rc_sr.font.italic = True
    rc_sr.font.color.rgb = RGB_MUTED

    # Main Thesis Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(bar_tbl)
    bc = bar_tbl.rows[0].cells[0]
    bc.width = Inches(7.0)
    set_cell_shading(bc, HEX_BLUE)
    set_cell_margins(bc, top=24, bottom=24, left=75, right=75)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — BUY  |  BROAD-BASED BRAND RENAISSANCE & 11% EBIT PATHWAY MISPRICED AT 9.7x EBITDA")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RGB_WHITE

    # 4 Concise Quantified Tearsheet Bullets
    p1_bullets = [
        "**Broad-Based Brand Renaissance Beyond Terrace & Post-Yeezy Clean Base.** We initiate coverage on adidas AG (ADS.DE / ADDDF) with a Buy rating and €226.00 ($247.97 USD) 12-month target price (+30.0% price return; +31.6% total return). Under CEO Bjørn Gulden (extended to Dec 2030), adidas exited FY2025 with €24,811M sales (+13% clean brand c.n.; €0 Yeezy) and accelerated to €20,587M in 9M 2026 (+9.9% reported, +11% c.n.), powered by +27% c.n. Performance and +28% c.n. Apparel expansion across FIFA World Cup 2026 and Adizero running share gains.",
        "**Credible Margin Expansion Past Management's 10% EBIT Target Toward 11.0%.** Statutory IFRS Gross Margin expanded +430 bps from FY2022's 47.3% trough to 51.6% in FY2025 and 52.7% in 9M 2026 (aided by ~€200M Q3 U.S. tariff refund). Management raised FY2026 EBIT guidance to ~€2.5B (9.2% margin even after €100M Q4 efficiency reinvestments). Disciplined marketing (~11.8% of sales), overhead leverage, and DTC mix rising from 40.0% (FY25) to 46.0% (FY30E) lift Base Case post-SBC EBIT margin to 10.3% in FY2028E and 11.0% (€3,847M) in FY2030E [ASSUMPTION].",
        "**Working Capital Release & €1.5B+ Annual Capital Returns.** Q3 2026 inventories declined -4% QoQ to €5,739M and Adjusted Net Borrowings/EBITDA improved to 1.3x (vs. 3.3x in FY2023). As DIO normalizes from 177d toward 152d under incoming CFO Birgit Kretschmer (Jan 2027), post-lease Adjusted FCF compounds from €1.83B (FY2026E) to €2.73B (FY2030E) [ASSUMPTION], funding recurring €600M–€1.0B annual buybacks (following 9M26's €1.0B buyback retiring 6.0M shares) plus a 36%–40% dividend payout.",
        "**Compelling Valuation Discount & Balanced Risk/Reward.** At 9.7x LTM EV/EBITDA and 15.6x FY2027E P/E (€11.15 EPS), adidas trades at a 24% EV/EBITDA discount to global peers (12.7x median) despite superior revenue growth (+7.5% LTM vs. +3.5% median). Blended valuation (50% EUR DCF €249.35 / 30% 11.0x FY26E EBITDA €206.55 / 20% 17.5x FY27E P/E €195.13) supports €226.00/sh. Key risks: European wholesale/Terrace fatigue (Q3 Europe -4%), U.S. tariffs on Vietnam/Indonesia (72% of footwear), and a 2027 Nike resurgence.",
    ]
    for b_txt in p1_bullets:
        add_bullet_p(doc, b_txt, symbol="■ ", space_after=1.5, size=7.85, left_indent=0.16)

    # Bottom Page 1 Summary Financial & Valuation Metrics Table (FY2023A–FY2027E from Excel)
    p1_cols = [3, 4, 5, 7, 8]  # C=FY23A, D=FY24A, E=FY25A, G=FY26E, H=FY27E
    p1_hdrs = ["Summary IFRS Financials (€M, except /sh)"] + [str(ws_is.cell(4, c).value) for c in p1_cols]
    p1_rows = []
    revs = [float(ws_is.cell(5, c).value) for c in p1_cols]
    p1_rows.append(["Net Sales (€M)"] + [fmt_num(v, 0) for v in revs])
    p1_rows.append(["  Revenue Growth (%)"] + [fmt_pct(ws_is.cell(6, c).value, 1, signed=True) for c in p1_cols])
    p1_rows.append(["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(9, c).value, 1) for c in p1_cols])
    ebits = [float(ws_is.cell(18, c).value) for c in p1_cols]
    p1_rows.append(["Operating Profit (EBIT)"] + [fmt_num(v, 0) for v in ebits])
    p1_rows.append(["  Operating Margin (%)"] + [fmt_pct(ws_is.cell(19, c).value, 1) for c in p1_cols])
    ebitdas = [float(ws_is.cell(41, c).value) for c in p1_cols]
    p1_rows.append(["IFRS EBITDA (€M)"] + [fmt_num(v, 0) for v in ebitdas])
    p1_rows.append(["  EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(42, c).value, 1) for c in p1_cols])
    epss = [float(ws_is.cell(34, c).value) for c in p1_cols]
    p1_rows.append(["Diluted EPS Cont. Ops (€)"] + [fmt_eur(v, 2) for v in epss])
    p1_rows.append(["P/E (x, at €173.85 Spot)"] + ["NM" if e <= 0 else fmt_mult(spot_eur / e, 1) for e in epss])
    p1_rows.append(["EV / Revenue (x, €34.7B EV)"] + [fmt_mult(ev_eur / r, 2) for r in revs])
    p1_rows.append(["EV / EBITDA (x, €34.7B EV)"] + [fmt_mult(ev_eur / eb, 1) for eb in ebitdas])

    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.95, 0.81, 0.81, 0.81, 0.81, 0.81],
        right_align_from=1,
        bold_row_indices={0, 3, 5, 7},
        shade_row_indices={0, 3, 7},
        italic_row_indices={1, 2, 4, 6},
        font_size=7.1,
        source="adidas AG AR2023–AR2025, Q3 2026 Release (2026-10-29), Yahoo Finance (2026-11-27), draft model [ASSUMPTION]. EU-endorsed IFRS (SBC expensed).",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4)
    toc_p.paragraph_format.space_after = Pt(8)
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    note_p = doc.add_paragraph()
    note_p.paragraph_format.space_before = Pt(6)
    note_p.paragraph_format.space_after = Pt(6)
    add_formatted_runs(
        note_p,
        "*Note: Page numbers in the interactive Table of Contents update automatically upon LibreOffice PDF export or Word field refresh. This draft initiation report integrates primary IFRS filings (FY2021–FY2025 Annual Reports and Q3/9M 2026 Interim Results), our audited 9-tab EUR 3-statement and DCF model (ADDDF_Financial_Model_2026-11-30.xlsx), 9-peer global sportswear trading comps, and 24 institutional charts.*",
        base_size=8.5, base_color=RGB_MUTED, base_italic=True,
    )

    # Quick Report Navigation Overview Table on Page 2
    nav_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "Rating (Buy), €226.00 / $247.97 Target, Figure 1 Stock Chart, Summary IFRS Financials"],
        ["Section 1", "Investment Thesis & Key Risks", "4 Quantified Thesis Pillars, 12 Balanced Risks (4 Categories) & Disconfirming Evidence"],
        ["Section 2", "Company Overview (Company 101)", "Business Model, History, Governance/Board, Product Portfolio, Omnichannel GTM, Industry & Peers"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY22A–LTM Q3 26A Review, FY26E–FY30E Drivers, IFRS 16/NWC, Bear/Base/Bull Scenarios"],
        ["Section 4", "Valuation Analysis & Catalysts", "EUR Gross-Cap WACC (7.97%), 5Y UFCF DCF, 5×5 Sensitivity, 9-Peer Comps, Football Field & Catalysts"],
        ["Appendices", "Model Tables, Data Sources & Disclosures", "Appendix A (Full BS & CF), Appendix B (Clickable Primary Filings), Appendix C (Mandatory Disclaimers)"],
    ]
    add_styled_table(
        doc, ["Section", "Report Module", "Key Contents & Integrated Deliverables"], nav_rows,
        col_widths=[1.0, 2.2, 3.8], right_align_from=99, bold_row_indices=set(),
        font_size=8.2, caption="Report Architecture & Coverage Scope",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Key Risks", level=1)

    add_body_p(
        doc,
        "We initiate coverage of **adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF)** with a **Buy** rating and a **12-Month Target Price of €226.00** ($247.97 on 1:1 US OTC parity ADDDF at spot EUR/USD 1.0972), representing **+30.0% price appreciation** (+31.6% total return including the €2.80 trailing dividend) from the November 27, 2026 XETRA close of **€173.85**. After orchestrating one of European consumer equities' sharpest multi-year operational turnarounds—moving completely beyond the 2022–2024 Yeezy crisis and restoring record revenue (€26,663M LTM Q3 26A) and accelerating profitability (€2,452M LTM EBIT)—adidas shares have pulled back into an attractive valuation dislocation (**9.7x LTM EV/EBITDA**, **15.6x FY2027E P/E**). We believe equity markets are extrapolating temporary Q3 2026 European wholesale caution and U.S. tariff volatility while under-appreciating four structural value-creation engines.",
    )

    add_section_heading(doc, "1.1 Four Quantified Investment Thesis Pillars", level=2)

    pillars = [
        "**Pillar 1 — Broad-Based Brand Renaissance Extending Well Beyond Terrace & Post-Yeezy Clean Base:** The central bear critique over 2024–2025 held that adidas's recovery was merely a temporary lifestyle fad concentrated in *Samba*, *Gazelle*, and *Handball Spezial* Terrace silhouettes, amplified by residual Yeezy inventory liquidation. FY2025 and 9M 2026 audited IFRS results decisively refute this single-franchise narrative. With **€0 Yeezy revenue** in FY2025 (vs. ~€650M in FY2024), core brand adidas delivered **+13% currency-neutral growth for the second consecutive year** (€24,811M consolidated sales). Momentum broadened further in 9M 2026 (+9.9% reported / +11% c.n. to €20,587M; record Q3 sales of €7,252M): **Performance surged +27% c.n.** and **Apparel jumped +28% c.n.** as adidas capitalized on the FIFA World Cup 2026 (all-adidas final won by Spain) and sustained >30% Running growth behind the proprietary *Adizero* (*Evo SL*, *Adios Pro 4/5*) foam/plate platform. Five of six regional segments—North America (+14% c.n.), Greater China (+15% c.n.), Latin America (+23% c.n.), Japan/South Korea (+20% c.n.), and Emerging Markets (+13% c.n.)—posted double-digit 9M 2026 expansion, proving durable multi-category brand heat.",
        "**Pillar 2 — Credible Operating Margin Runway Past Management's 10% Target Toward 11.0% by FY2030E:** adidas's statutory IFRS Gross Margin expanded **+430 bps** from FY2022's 47.3% trough to 51.6% in FY2025 and **52.7% in 9M 2026** (benefiting from full-price sell-through, DTC mix expansion, lower freight, and a ~€200M Q3 U.S. tariff refund). Even absorbing ongoing U.S. duties and committing ~€100M in Q4 2026 to future operating-leverage initiatives, management raised full-year FY2026 EBIT guidance on October 20, 2026 to **around €2.5 billion** (9.2% margin vs. 8.3% in FY2025 and 1.2% in FY2023). Our Base Case models a measured, realistic glide path [ASSUMPTION]: gross margin settles at 52.2% in FY2027E (ex-tariff refund) before gradually reaching **52.8% by FY2030E** as DTC rises from 40.0% (FY2025) to 46.0%. Combined with marketing normalizing from 12.4% toward 11.8% of sales and G&A leveraging from 7.8% toward 7.1% under incoming CFO Birgit Kretschmer, IFRS EBIT (strictly after SBC) crosses management's 10% threshold in **FY2028E (10.3%)** and reaches **11.0% (€3,847M) by FY2030E**—still below FY2019's pre-COVID peak of 11.3%.",
        "**Pillar 3 — Working Capital Normalization & €1.5B+ Annual Capital Return Flywheel:** Inventory expansion to €5,832M at FY2025 (177 DIO) temporarily depressed FY2025 operating cash flow to €751M (and post-lease Adjusted FCF to -€369M), raising investor concern over cash conversion. Inflection is now visible: inventories declined **-4% sequentially** in Q3 2026 to €5,739M while Adjusted Net Borrowings/EBITDA dropped to **1.3x** (down from 3.3x in FY2023). As DIO gradually normalizes toward 152 days by FY2030E [ASSUMPTION], Standard FCF expands to **€2.48B–€3.54B** annually and **Adjusted FCF (strictly post-IFRS 16 lease principal repayments of €654M–€803M/yr)** compounds from **€1.83B in FY2026E to €2.73B in FY2030E**. Following 9M 2026's **€1.0 billion share buyback** (6.3M shares repurchased; 6.0M cancelled, cutting diluted shares to 172.41M) and €491M dividend (€2.80/sh), adidas can sustain €600M–€800M+ in annual buybacks plus a 36%–40% dividend payout while transitioning toward a near-zero net debt balance sheet by FY2030E.",
        "**Pillar 4 — Compelling Relative & Intrinsic Valuation Dislocation:** At €173.85/sh, adidas trades at **9.7x LTM EV/EBITDA** (9.5x FY2026E EBITDA) and **15.6x FY2027E P/E**—a **24% EV/EBITDA discount** to the 12.7x global sportswear peer median despite outgrowing Nike (-4.3%), lululemon (-4.3%), PUMA (-5.0%), and Under Armour (-6.9%) by double digits. Our EUR Gross-Cap DCF (7.97% WACC, 2.50% g) yields **€249.35/sh (+43.4%)**, corroborated by our exit-multiple cross-check (**€270.37/sh** at 11.5x FY30E EBITDA) and conservative trading comps (**€206.55/sh** at 11.0x FY26E EBITDA; **€195.13/sh** at 17.5x FY27E P/E). Even our 5×5 DCF sensitivity floor (8.97% WACC, 2.00% g) equals **€193.09/sh**, standing +11% above current spot.",
    ]
    for p_txt in pillars:
        add_bullet_p(doc, p_txt, symbol="■ ", space_after=4.5, size=9.3)

    add_figure_chart(
        doc, "chart_02_revenue_and_growth_trajectory.png",
        "Consolidated Net Sales & YoY Growth Trajectory (FY2021A–FY2030E)",
        "adidas AG AR2021–AR2025, Q3 2026 Release; FY26E–FY30E Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_10_ebit_and_margin_pathway.png",
        "IFRS Operating Profit (EBIT) & Margin Path vs. 10% Target (FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025, Q3 2026 Release (~€2.5B FY26 guide); Base Case [ASSUMPTION].",
    )

    add_section_heading(doc, "1.2 Comprehensive Investment Risks & Disconfirming Evidence", level=2)
    add_body_p(
        doc,
        "In accordance with institutional research objectivity, we highlight active disconfirming data points—most notably **Q3 2026 Footwear flattening to 0% currency-neutral (+2% reported)** and **Europe declining -4% YoY** amid heightened European lifestyle discounting and SAP ERP shipment timing—alongside **12 structured risks** across four categories:",
    )

    risk_rows = [
        ["Company", "1. Terrace & Lifestyle Cycle Fatigue", "High", "Med-High", "Proactive wholesale throttling in 9M26; +27% c.n. Performance & Superstar/Evo SL rotation"],
        ["Company", "2. Post-World Cup 2026 Tough Apparel Comps", "Med-High", "High", "Liverpool FC & Real Madrid club deals, Running scaling, Women's WC 2027 / LA 2028 pipeline"],
        ["Company", "3. CFO Transition & CEO Key-Person Risk", "Medium", "Low-Med", "CEO Bjørn Gulden extended to Dec 2030; incoming CFO Birgit Kretschmer is 25-yr adidas alum"],
        ["Company", "4. Inventory & Working Capital Absorption", "Med-High", "Medium", "Q3 26 inventory fell -4% QoQ to €5,739M; majority current-season stock; disciplined sell-in"],
        ["Company", "5. IT / SAP S/4HANA ERP & Cyber Risk", "Low-Med", "Low-Med", "European SAP cutover completed in Q3 26 with Q4 shipment catch-up already underway"],
        ["Industry", "6. Nike Turnaround & Insurgent Rivals", "High", "Med-High", "Adizero podium wins & Evo SL $150 hit prove technical parity vs. HOKA, On, ASICS, Nike"],
        ["Industry", "7. European & U.S. Wholesale Promotions", "Med-High", "Med-High", "42.4% DTC mix (+21% c.n. in 9M26) & selective distribution protect full-price equity"],
        ["Industry", "8. Asian Supply Chain & ESG Compliance", "Medium", "Medium", "65% suppliers >=10yr tenure; max 6% single factory; local-for-local China/LatAm sourcing"],
        ["Financial", "9. IFRS 16 Lease Leverage (€2.91B)", "Medium", "Medium", "Adj. Net Borrowings/EBITDA cut to 1.3x (Q3 26); €3.3B undrawn liquidity facilities"],
        ["Financial", "10. Capital Allocation & Tax Volatility", "Low-Med", "Low", "30%–50% dividend policy; normalized 25.0% effective tax rate in 9M 2026"],
        ["Macro", "11. U.S. Tariff Escalation (Vietnam/Indon.)", "High", "High", "80% non-U.S. sales diversification; pricing power; multi-country flexible allocation"],
        ["Macro", "12. FX Translation & EM Hyperinflation", "Med-High", "High", "12–18 month rolling FX hedging program (AR2025 Note 28) & local-currency pricing"],
    ]
    add_styled_table(
        doc, ["Category", "Risk Factor", "Severity", "Likelihood", "Key Mitigants & Monitoring Signals"],
        risk_rows, col_widths=[0.80, 1.85, 0.65, 0.72, 2.98], right_align_from=99,
        font_size=7.4, caption="Summary Risk Matrix Across Four Institutional Categories",
        source="adidas AG Annual Report 2025 (Risk and Opportunity Report), Q3 2026 Release, internal assessment.",
    )

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — FULL TASK 1 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview & Industry Landscape (Company 101)", level=1)

    res_text = RESEARCH_MD.read_text(encoding="utf-8")
    res_secs = parse_research_sections(res_text)

    # Map Task 1 Sections 1-8 cleanly with inline Task 4 charts
    sec_chart_map = {
        "1. Company Overview": [],
        "2. Company History & Strategic Transformation": [],
        "3. Management Team & Corporate Governance": [],
        "4. Products & Services Portfolio": [
            ("chart_03_revenue_by_product_stacked_area.png",
             "Revenue by Product Division (Stacked Area, FY2022A–FY2030E)",
             "adidas AG AR2022–AR2025 (Note 36), Q3 2026 Release; FY26E–FY30E Base Case [ASSUMPTION]."),
        ],
        "5. Customers, Channels & Go-to-Market Strategy": [
            ("chart_05_channel_mix_wholesale_vs_dtc.png",
             "Distribution Channel Mix — Wholesale vs. DTC Expansion (FY2022A–FY2030E)",
             "adidas AG AR2025 (p. 95), Q3 2026 Release (p. 13); FY26E–FY30E Base Case [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png",
             "Revenue by Geographic Segment (Stacked Bar, FY2022A–FY2030E)",
             "adidas AG AR2024–AR2025 (Note 36), Q3 2026 Release; FY22A split & FY26E–FY30E [ASSUMPTION]."),
            ("chart_06_q3_2026_regional_growth_momentum.png",
             "9M 2026 Currency-Neutral Revenue Growth by Market, Division & Channel",
             "adidas AG Q3 2026 Results Press Release (2026-10-29, pp. 6–7, 13)."),
            ("chart_07_sourcing_footprint_tariff_exposure.png",
             "Global Footwear & Apparel Sourcing Country Mix (FY2025)",
             "adidas AG Annual Report 2025, Sourcing and Supply Chain (p. 67)."),
        ],
        "6. Global Sporting Goods Industry Overview": [
            ("chart_17_global_sportswear_tam_sam.png",
             "Global Sporting Goods TAM & Branded Sportswear SAM (2022–2030E)",
             "Internal triangulation from McKinsey/WFSGI Sporting Goods Reports & Euromonitor [ASSUMPTION]."),
        ],
        "7. Competitive Landscape": [
            ("chart_18_peer_growth_vs_margin_positioning.png",
             "Competitive Positioning: Revenue Growth vs. EBITDA Margin (Global Sportswear Peers)",
             "Yahoo Finance (2026-11-27), adidas Q3 2026 Release & internal draft model."),
        ],
        "8. Market Opportunity (TAM / SAM / SOM)": [],
    }

    for sec_key, charts_after in sec_chart_map.items():
        if sec_key in res_secs:
            sub_num = sec_key.split(".")[0]
            sub_title = sec_key.split(". ", 1)[1]
            add_section_heading(doc, f"2.{sub_num} {sub_title}", level=2)
            render_markdown_lines(doc, res_secs[sec_key])
            for fn, ttl, src in charts_after:
                add_figure_chart(doc, fn, ttl, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projections & Scenario Analysis", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & Quality of Earnings (FY2022A–LTM Q3 26A)", level=2)
    add_body_p(
        doc,
        "adidas's audited EU-endorsed IFRS financial statements over FY2022A–FY2025A and 9M 2026A trace a textbook two-stage operational inflection: (i) **Balance Sheet & Inventory Stabilization (FY2023)**, when management liquidated €1.5B of excess North American wholesale stock and managed initial Yeezy wind-down sales (~€750M revenue / ~€300M EBIT) while absorbing a statutory net loss of -€58M from continuing operations; followed by (ii) **Clean Brand Expansion & Operating Leverage (FY2024–LTM Q3 26A)**, where consolidated revenue climbed from €21,427M (FY2023) to €24,811M (FY2025, **€0 Yeezy**) and **€26,663M (LTM Q3 26A)** while IFRS Operating Profit surged nearly 10x from €267M to **€2,452M (9.2% margin)**.",
    )
    add_body_p(
        doc,
        "**Explicit GAAP/IFRS vs. Non-IFRS Reconciliation & SBC Rigor:** All historical and projected statements strictly follow statutory EU-endorsed IFRS in EUR millions. Unlike U.S. peers that add back material equity-settled stock-based compensation in Non-GAAP EBITDA/FCF, adidas's Long-Term Incentive RSU plan (1.22M RSUs at FY2025, AR2025 Note 26) is **cash-settled** (€70M FY2025 expense), while its equity-settled employee stock purchase plan is tiny (€7.6M FY2025 expense, 6,110 dilutive shares). Total SBC (~€78M in FY2025, 0.3% of sales) is **strictly expensed** in our IFRS Operating Profit and DCF Unlevered Free Cash Flow. Separately, to isolate clean underlying earnings power, our model reconciles **Adjusted Underlying Operating Profit** by stripping out historical Yeezy EBIT (~€400M FY22, ~€300M FY23, ~€200M FY24, €0 FY25) and Q3 2026's ~€200M U.S. tariff refund—showing underlying operating margins climbing cleanly from **1.2% (FY2022)** and **-0.2% (FY2023)** to **4.8% (FY2024)**, **8.3% (FY2025)**, and **8.4% (LTM Q3 26A)**.",
    )

    # Full Consolidated Income Statement Table (Extracted directly from Excel!)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY22A..LTM Q3 26A..FY30E
    is_hdrs = ["IFRS Income Statement (€M)"] + [str(ws_is.cell(4, c).value).replace("FY20", "FY").replace("LTM Q3 26A", "LTM Q3") for c in is_cols]
    is_spec = [
        (5, "Net Sales", "num", True, True, False),
        (6, "  YoY Growth (%)", "pct_s", False, False, True),
        (7, "Cost of Sales", "num", False, False, False),
        (8, "Gross Profit", "num", True, False, False),
        (9, "  Gross Margin (%)", "pct", False, False, True),
        (10, "Royalty & Commission Inc.", "num", False, False, False),
        (11, "Other Operating Income", "num", False, False, False),
        (12, "Marketing & POS Expenses", "num", False, False, False),
        (14, "Distribution & Selling Exp.", "num", False, False, False),
        (15, "G&A & Sundry Expenses", "num", False, False, False),
        (18, "Operating Profit (EBIT)", "num", True, True, False),
        (19, "  Operating Margin (%)", "pct", False, False, True),
        (22, "Net Financial Result", "num", False, False, False),
        (23, "Income Before Taxes (EBT)", "num", False, False, False),
        (24, "Income Tax Expense", "num", False, False, False),
        (26, "Net Income (Cont. Ops)", "num", True, False, False),
        (30, "Net Income Attributable", "num", True, True, False),
        (34, "Diluted EPS Cont. Ops (€)", "eur", True, False, False),
        (41, "IFRS EBITDA (EBIT + D&A)", "num", True, False, False),
        (42, "  EBITDA Margin (%)", "pct", False, False, True),
        (45, "Adj. EBIT (ex-Yeezy/Refund)", "num", False, False, False),
    ]
    is_rows, is_b, is_s, is_i = [], set(), set(), set()
    for idx, (r, lbl, kind, b, s, it) in enumerate(is_spec):
        vals = []
        for c in is_cols:
            v = ws_is.cell(r, c).value
            if kind == "num":
                vals.append(fmt_num(v, 0))
            elif kind == "pct":
                vals.append(fmt_pct(v, 1))
            elif kind == "pct_s":
                vals.append("—" if v is None else fmt_pct(v, 1, signed=True))
            elif kind == "eur":
                vals.append(fmt_eur(v, 2))
        is_rows.append([lbl] + vals)
        if b:
            is_b.add(idx)
        if s:
            is_s.add(idx)
        if it:
            is_i.add(idx)

    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.75] + [0.525] * 10, right_align_from=1,
        bold_row_indices=is_b, shade_row_indices=is_s, italic_row_indices=is_i,
        font_size=6.7, caption="Consolidated IFRS Income Statement (FY2022A–FY2030E, Base Case)",
        source="adidas AG AR2022–AR2025, Q3 2026 Release, ADDDF_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )

    add_section_heading(doc, "3.2 Projection Assumptions & Margin Pathway (FY2026E–FY2030E [ASSUMPTION])", level=2)
    add_body_p(
        doc,
        "Our 5-year Base Case forecast (`FY2026E–FY2030E`, all forward drivers tagged `[ASSUMPTION]`) builds top-line revenue bottom-up by Product Division (Footwear, Apparel, Accessories & Gear) reconciled `0.00` against our six Geographic Markets and Wholesale/DTC Channel disaggregations:",
    )

    driver_bullets = [
        "**Revenue Growth (7.1% 5Y CAGR, FY25A–FY30E -> €34,904M):** FY2026E Net Sales reach **€27,238M (+9.8% YoY)**, reflecting 9M 2026 actuals (€20,587M, +9.9%) plus Q4 2026 high-single-digit European shipment recovery post-SAP ERP cutover. Footwear re-accelerates from +1.0% in FY2026E (intentional wholesale throttling) to **+6.5% in FY2027E** and +5.5%–6.2% in FY2028E–FY2030E as *Adizero* Running, *Superstar*, and Low-Profile silhouettes scale. Apparel normalizes from FIFA World Cup 2026's **+25.0% surge** to +8.0% in FY2027E and +5.8%–7.2% through FY2030E, lifting Apparel's revenue share from 35.3% (FY2025) to 40.7% (FY2030E).",
        "**Gross Margin Trajectory (51.6% FY25A -> 52.5% FY26E -> 52.2% FY27E -> 52.8% FY30E):** FY2026E gross margin benefits by ~73 bps from Q3 2026's ~€200M U.S. tariff refund (underlying FY26E gross margin ~51.8%). Stripping that one-time refund out, FY2027E steps to 52.2% before expanding +20 bps/year to **52.8% by FY2030E** via DTC mix expansion (+600 bps from 40.0% to 46.0% of sales), full-price discipline, and sourcing efficiency—conservatively embedding ongoing U.S. tariff drag rather than assuming full duty repeal.",
        "**Operating Leverage & Cost Discipline:** Marketing & POS expenses step down from 12.4% (FY2025A) and 12.5% (FY2026E World Cup peak) to a steady **11.8%** in FY2028E–FY2030E (still >€4.1B/yr in FY2030E, protecting brand moat). Distribution & Selling expenses remain realistically elevated at **23.2%–23.9%** of sales to reflect higher variable e-commerce shipping and own-retail store costs as DTC scales. G&A & Sundry expenses leverage -70 bps from **7.8% (FY2025A)** to **7.1% (FY2030E)** via ERP modernization and Q4 2026's €100M efficiency reinvestment, driving IFRS EBIT margin from **8.3% (FY2025A)** to **9.2% (FY2026E, €2,497M)**, **9.8% (FY2027E)**, **10.3% (FY2028E)**, and **11.0% (FY2030E, €3,847M)**.",
        "**Tax Rate, D&A, CapEx, IFRS 16 Leases & Working Capital:** We model a normalized **25.0% effective tax rate** (aligned with 9M 2026's 25.0% actual), Total D&A (incl. ROU asset depreciation) at **4.1%–4.3%** of sales, CapEx at **1.9%–2.0%** of sales (€518M–€698M/yr), and **IFRS 16 lease principal / ROU renewals at 2.3%–2.4%** of sales (€654M–€803M/yr). Working capital normalizes steadily: DSO improves from 41d to **38d**, Inventory DIO compresses from FY2025's elevated 177d to **152d**, and DPO stabilizes at **90d**, unlocking €375M of cumulative working capital inflows across FY2026E–FY2030E.",
    ]
    for d_txt in driver_bullets:
        add_bullet_p(doc, d_txt, symbol="• ", space_after=3.5, size=9.2)

    # Revenue Disaggregation Summary Table (Product, Geography, Channel — FY23A–FY30E)
    rev_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY23A..FY30E (9 cols)
    rev_hdrs = ["Revenue Disaggregation (€M)"] + [str(ws_rev.cell(5, c).value).replace("FY20", "FY").replace("LTM Q3 26A", "LTM Q3") for c in rev_cols]
    rev_spec = [
        (6, "Footwear", False, False),
        (7, "Apparel", False, False),
        (8, "Accessories & Gear", False, False),
        (10, "Total Net Sales (Product Build)", True, True),
        (22, "Europe", False, False),
        (23, "North America", False, False),
        (24, "Greater China", False, False),
        (25, "Emerging Markets", False, False),
        (26, "Latin America", False, False),
        (27, "Japan / South Korea", False, False),
        (28, "Other Businesses / HQ", False, False),
        (29, "Total Net Sales (Geography Build)", True, True),
        (41, "Wholesale", False, False),
        (42, "Direct-to-Consumer (DTC)", False, False),
        (44, "Total Net Sales (Channel Build)", True, True),
    ]
    # Verify exact row indices for Channel rows in Revenue Model safely
    chan_ws_row = None
    chan_dtc_row = None
    chan_tot_row = None
    for rr in range(38, ws_rev.max_row + 1):
        lbl_v = str(ws_rev.cell(rr, 1).value or "")
        if lbl_v.strip() == "Wholesale":
            chan_ws_row = rr
        elif "Direct-to-Consumer" in lbl_v and "%" not in lbl_v:
            chan_dtc_row = rr
        elif "Total Net Sales by Channel" in lbl_v:
            chan_tot_row = rr
    rev_spec[-3] = (chan_ws_row or 42, "Wholesale", False, False)
    rev_spec[-2] = (chan_dtc_row or 43, "Direct-to-Consumer (DTC)", False, False)
    rev_spec[-1] = (chan_tot_row or 45, "Total Net Sales (Channel Build)", True, True)

    rev_rows, rev_b, rev_s = [], set(), set()
    for idx, (r, lbl, b, s) in enumerate(rev_spec):
        rev_rows.append([lbl] + [fmt_num(ws_rev.cell(r, c).value, 0) for c in rev_cols])
        if b:
            rev_b.add(idx)
        if s:
            rev_s.add(idx)

    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[1.96] + [0.56] * 9, right_align_from=1,
        bold_row_indices=rev_b, shade_row_indices=rev_s, font_size=6.9,
        caption="Revenue Model Disaggregation — Product, Geography & Channel (Reconciled 0.00 Across Axes)",
        source="adidas AG AR2023–AR2025 (Note 36), Q3 2026 Release (p. 13), internal draft model [ASSUMPTION].",
    )

    # Inline Margin, OpEx, EBITDA, EPS, FCF, WC, Capital Structure, Capital Allocation Charts
    add_figure_chart(
        doc, "chart_08_gross_margin_evolution.png",
        "IFRS Gross Margin Recovery & Forecast Trajectory (FY2021A–FY2030E)",
        "adidas AG AR2021–AR2025, Q3 2026 Release (9M26: 52.7%); Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_09_opex_operating_leverage.png",
        "Operating Expense Breakdown & Leverage (% of Net Sales, FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025 (p. 311); FY26E–FY30E Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_11_ebitda_and_margin_trajectory.png",
        "IFRS EBITDA & Margin Expansion Trajectory (FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025; FY26E–FY30E Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_12_diluted_eps_and_share_count.png",
        "Diluted EPS (Continuing Operations) & Share Count Reduction (FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025 (Note 35), Q3 2026 Release; Base Case [ASSUMPTION].",
    )

    add_section_heading(doc, "3.3 Cash Flow Conversion, IFRS 16 Leases & Balance Sheet De-Leveraging", level=2)
    add_body_p(
        doc,
        "A frequent analytical pitfall in European retail modeling is quoting standard IFRS Free Cash Flow (`CFO - CapEx`) without deducting IFRS 16 lease principal repayments—which sit inside Financing Cash Flows under IFRS 16 despite representing mandatory recurring store rent. In FY2025, adidas paid **€643M** in lease principal repayments (plus €109M in lease interest). We therefore present **both** Standard FCF (`€2,482M` FY26E -> `€3,536M` FY30E) and **Adjusted Post-Lease FCF** (`€1,829M` FY26E -> `€2,733M` FY30E; 6.7% to 7.8% of sales). Even after funding **€1,000M in FY2026E buybacks**, **€600M–€800M annual buybacks** in FY2027E–FY2030E, and growing cash dividends (€491M in FY2026E -> €1,106M in FY2030E), cash balances build from €1,651M (Q3 2026A) to €5,238M by FY2030E, reducing Total Net Debt (including €2,913M of IFRS 16 leases) to just **0.05x EBITDA**.",
    )

    add_figure_chart(
        doc, "chart_13_free_cash_flow_conversion.png",
        "Operating Cash Flow, Standard FCF & Post-Lease Adjusted FCF (FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025 (p. 314); FY26E–FY30E Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_14_working_capital_and_dio_turnaround.png",
        "Inventories & Working Capital Days (DIO / DSO / DPO, FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025, Q3 2026 Release (Sep 30 Inv: €5,739M); Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_15_capital_structure_and_ifrs16_leases.png",
        "Capital Structure, IFRS 16 Lease Liabilities & Net Leverage (FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025, Q3 2026 Balance Sheet (p. 14); Base Case [ASSUMPTION].",
    )
    add_figure_chart(
        doc, "chart_16_capital_allocation_returns.png",
        "Capital Allocation: CapEx, Dividends & Share Repurchases (FY2022A–FY2030E)",
        "adidas AG AR2022–AR2025, Q3 2026 Release (€1.0B FY26 buyback + €491M dividend); Base Case [ASSUMPTION].",
    )

    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis (Live CHOOSE Engine)", level=2)
    add_body_p(
        doc,
        "Our financial model embeds a live three-scenario `CHOOSE` toggle (`Scenarios!C5`: Case 1 = Bear, Case 2 = Base, Case 3 = Bull) that dynamically propagates revenue growth, gross margin, OpEx leverage, working capital days, buybacks, terminal growth `g`, and exit multiples through all three financial statements and the DCF with `0.00` balance sheet reconciliation across every case:",
    )

    scen_rows = [
        ["Probability Weight", "20%", "60%", "20%"],
        ["FY2025A–FY2030E Revenue CAGR", "+3.7%", "+7.1%", "+9.5%"],
        ["FY2030E Consolidated Net Sales (€M)", "29,759", "34,904", "39,028"],
        ["FY2030E Gross Margin (%)", "50.5%", "52.8%", "54.5%"],
        ["FY2030E IFRS Operating Profit (EBIT, €M)", "2,464", "3,847", "5,264"],
        ["FY2030E Operating Margin (%)", "8.3%", "11.0%", "13.5%"],
        ["FY2030E Diluted EPS — Cont. Ops (€)", "€10.67", "€16.77", "€23.22"],
        ["Terminal Growth Rate (g) / Exit EBITDA Mult.", "2.00% / 9.5x", "2.50% / 11.5x", "3.00% / 13.0x"],
        ["DCF Perpetuity Value (€/sh)", "€134.93", "€249.35", "€389.38"],
        ["Blended 12M Target Price — ADS.DE (€/sh)", "€148.00", "€226.00", "€312.00"],
        ["Blended 12M Target Price — ADDDF ($/sh)", "$162.39", "$247.97", "$342.33"],
        ["Implied Return vs. €173.85 Spot", "-14.9%", "+30.0%", "+79.5%"],
    ]
    add_styled_table(
        doc,
        ["Scenario Metric [ASSUMPTION]", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"],
        scen_rows, col_widths=[2.65, 1.45, 1.45, 1.45], right_align_from=1,
        bold_row_indices={2, 4, 8, 9, 11}, shade_row_indices={9, 11},
        font_size=7.8, caption="Bear / Base / Bull Three-Scenario Financial & Valuation Comparison",
        source="ADDDF_Financial_Model_2026-11-30.xlsx (Scenarios, DCF & Valuation Summary tabs; audited across all 3 cases) [ASSUMPTION].",
    )

    add_bullet_p(doc, "**Bear Case (20% Weight — €148.00 / $162.39, -14.9%):** Terrace lifestyle fatigue drags FY2027E Footwear negative (-1.0%) while U.S. tariffs escalate without full pricing offset, capping Gross Margin at 50.5% and holding FY2030E EBIT margin flat at 8.3% (€2,464M). Even under this severe downside, positive FCF and low financial leverage provide structural valuation support.", symbol="• ")
    add_bullet_p(doc, "**Base Case (60% Weight — €226.00 / $247.97, +30.0%):** Broadening Running/Football/Apparel momentum compounds revenue at 7.1% CAGR to €34,904M; Gross Margin reaches 52.8% via DTC mix (46%); EBIT margin crosses 10% in FY2028E and reaches 11.0% in FY2030E (€3,847M), driving €16.77 Diluted EPS.", symbol="• ")
    add_bullet_p(doc, "**Bull Case (20% Weight — €312.00 / $342.33, +79.5%):** World Cup 2026 ignites sustained North American and Greater China share capture (+9.5% revenue CAGR to €39.0B), U.S. tariff pressure eases, DTC approaches 49%, and gross/EBIT margins expand to 54.5% / 13.5% (€5,264M EBIT), triggering full multiple re-rating toward growth peers.", symbol="• ")

    add_figure_chart(
        doc, "chart_21_scenario_revenue_ebit_comparison.png",
        "Bear / Base / Bull Scenario Revenue & Operating Margin Comparison (FY2025A–FY2030E)",
        "adidas AG AR2025; internal 3-scenario financial model [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & Investment Recommendation", level=1)

    add_body_p(
        doc,
        "We value adidas AG natively in **EUR** (matching its primary XETRA listing `ADS.DE` and audited IFRS cash flows) using a disciplined multi-methodology framework weighting **50% Intrinsic EUR DCF (Perpetuity Growth)**, **30% Trading Comps EV / FY2026E EBITDA (11.0x)**, and **20% Trading Comps Forward P/E (17.5x FY2027E Diluted EPS)**, with **DCF Exit Multiple (11.5x FY30E EBITDA)** and **Precedent Transactions** retained at **0% weight** as independent cross-checks. All per-share EUR targets convert cleanly to `OTCMKTS: ADDDF` at `1:1` ordinary share parity using live `EURUSD=X = 1.097213` (as of November 27, 2026).",
    )

    add_section_heading(doc, "4.1 EUR Gross-Capitalization WACC Build (7.97%)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund)", "Rf", fmt_pct(ws_wacc["C6"].value, 2), "German 10-Year Bund yield (2026-11-26/27, Bundesbank / Trading Economics)"],
        ["Raw 5Y Monthly Levered Beta", "β_raw", f"{float(ws_wacc['C7'].value):.3f}", "Yahoo Finance 5Y monthly beta for XETRA: ADS.DE (2026-11-30)"],
        ["Blume Adjusted Equity Beta", "β_adj", f"{float(ws_wacc['C8'].value):.3f}", "(2/3) × 1.134 + (1/3) × 1.000"],
        ["EUR Equity Risk Premium", "ERP", fmt_pct(ws_wacc["C9"].value, 2), "Damodaran mature EUR ERP + revenue-weighted EM/China/LatAm CRP [ASSUMPTION]"],
        ["Cost of Equity (CAPM)", "Ke", fmt_pct(ws_wacc["C10"].value, 2), "Rf + β_adj × ERP = 3.26% + 1.089 × 5.25%"],
        ["Pre-Tax Cost of Debt", "Kd_pre", fmt_pct(ws_wacc["C13"].value, 2), "Marginal IG EUR bond yield + IFRS 16 IBR (~Bund + 59 bps; Note 16) [ASSUMPTION]"],
        ["Marginal Corporate Tax Rate", "t", fmt_pct(ws_wacc["C14"].value, 2), "Aligned with 9M 2026 actual (25.0%) & normalized global tax rate"],
        ["After-Tax Cost of Debt", "Kd", fmt_pct(ws_wacc["C15"].value, 2), "Kd_pre × (1 - t) = 3.85% × 75.0%"],
        ["Market Value of Equity (E)", "E", f"€{float(ws_wacc['C20'].value):,.1f}M", f"Weight We = {float(ws_wacc['C25'].value)*100:.2f}% (172.41M diluted shares × €173.85)"],
        ["Total Gross Debt incl. IFRS 16 Leases (D)", "D", f"€{float(ws_wacc['C21'].value):,.1f}M", f"Weight Wd = {float(ws_wacc['C26'].value)*100:.2f}% (€3,079M borrowings + €2,905M leases)"],
        ["Weighted Average Cost of Capital", "WACC", fmt_pct(ws_wacc["C30"].value, 2), "Gross-Cap WACC = 83.36% × 8.98% + 16.64% × 2.89% (Preferred = €0M)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Symbol", "Value", "Source & Methodology"], wacc_rows,
        col_widths=[2.2, 0.65, 0.95, 3.2], right_align_from=2,
        bold_row_indices={4, 7, 10}, shade_row_indices={10}, font_size=7.6,
        caption="EUR Gross-Capitalization WACC Build (WACC Tab)",
        source="adidas AG Q3 2026 Balance Sheet, Yahoo Finance (2026-11-27), Bundesbank, internal draft model [ASSUMPTION].",
    )

    add_section_heading(doc, "4.2 Explicit 5-Year UFCF Schedule, Terminal Value & Equity Bridge", level=2)
    add_body_p(
        doc,
        "Because we include **€2,905M of IFRS 16 Lease Liabilities in Total Gross Debt** in both our Gross-Cap WACC and our Enterprise-to-Equity bridge, our explicit Unlevered Free Cash Flow (UFCF) strictly deducts recurring **IFRS 16 Lease Principal / ROU Asset Replacement** (`2.3%–2.4%` of sales, offsetting ROU depreciation embedded in D&A) alongside tangible/intangible CapEx (`1.9%–2.0%` of sales). Explicit UFCFs are discounted via the **mid-year convention** (`t - 0.5`, periods `0.5` to `4.5`). Primary Perpetuity Terminal Value (`g = 2.50%`) uses mid-year discounting (`(1 + WACC)^4.5`), while our Exit Multiple cross-check (`11.5x` FY2030E EBITDA) applies strict end-of-year discounting (`(1 + WACC)^5.0`).",
    )

    # Explicit UFCF Table from DCF tab (cols C..G = FY26E..FY30E, col H = Sum)
    ufcf_cols = [3, 4, 5, 6, 7, 8]
    ufcf_hdrs = ["Base Case UFCF Schedule (€M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total"]
    ufcf_spec = [
        (27, "Net Sales", "num", False, False, False),
        (28, "Operating Profit (EBIT, IFRS — Post-SBC)", "num", True, False, False),
        (30, "Less: Cash Taxes on EBIT (25.0%)", "num", False, False, False),
        (31, "Net Operating Profit After Tax (NOPAT)", "num", True, True, False),
        (32, "Plus: Total D&A & Net Impairments (incl. ROU)", "num", False, False, False),
        (33, "Less: Capital Expenditures (PP&E & Intang.)", "num", False, False, False),
        (34, "Less: IFRS 16 Lease Principal / ROU Renewal", "num", False, False, False),
        (35, "Plus / (Less): Net Working Capital Cash Flow", "num", False, False, False),
        (36, "Unlevered Free Cash Flow (UFCF)", "num", True, True, False),
        (39, "Mid-Year Discount Period (Years)", "dec1", False, False, True),
        (41, "Present Value of Explicit UFCF (at 7.97% WACC)", "num", True, True, False),
    ]
    ufcf_rows, u_b, u_s, u_i = [], set(), set(), set()
    for idx, (r, lbl, kind, b, s, it) in enumerate(ufcf_spec):
        vals = []
        for c in ufcf_cols:
            v = ws_dcf.cell(r, c).value
            if v is None:
                vals.append("—")
            elif kind == "dec1":
                vals.append(f"{float(v):.1f}")
            else:
                vals.append(fmt_num(v, 1))
        ufcf_rows.append([lbl] + vals)
        if b:
            u_b.add(idx)
        if s:
            u_s.add(idx)
        if it:
            u_i.add(idx)

    add_styled_table(
        doc, ufcf_hdrs, ufcf_rows,
        col_widths=[2.50, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75], right_align_from=1,
        bold_row_indices=u_b, shade_row_indices=u_s, italic_row_indices=u_i,
        font_size=7.4, caption="Explicit 5-Year Unlevered Free Cash Flow & Present Value Schedule (Base Case)",
        source="ADDDF_Financial_Model_2026-11-30.xlsx (DCF tab, rows 27–41; SBC strictly expensed) [ASSUMPTION].",
    )

    # Enterprise-to-Equity Bridge Table (Perpetuity Primary vs. Exit Cross-Check)
    br_spec = [
        (45, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", "num", False, False),
        (46, "Undiscounted Terminal Value", "num", False, False),
        (47, "Terminal Value Discount Factor (7.97% WACC)", "dec4", False, False),
        (48, "PV of Terminal Value", "num", True, False),
        (49, "Implied Enterprise Value (EV, €M)", "num", True, True),
        (50, "  Terminal Value % of EV (Diagnostic)", "pct", False, False),
        (51, "  Implied Exit EV/EBITDA (x) / Implied g (%)", "cross", False, False),
        (52, "Less: Total Gross Debt (Borrowings + IFRS 16 Leases)", "num", False, False),
        (54, "Less: Non-Controlling Interests (Agron Inc.)", "num", False, False),
        (55, "Plus: Cash and Cash Equivalents (Q3 2026A)", "num", False, False),
        (57, "Implied Equity Value (€M)", "num", True, True),
        (58, "Fully Diluted Shares Outstanding (Millions)", "dec2", False, False),
        (59, "Implied Share Price — Primary (ADS.DE, EUR)", "eur", True, True),
        (60, "Implied Share Price — US OTC (ADDDF, USD)", "usd", True, False),
        (61, "Implied Upside vs. €173.85 Spot", "pct_s", True, False),
    ]
    br_rows, br_b, br_s = [], set(), set()
    for idx, (r, lbl, kind, b, s) in enumerate(br_spec):
        vb, vc = ws_dcf.cell(r, 2).value, ws_dcf.cell(r, 3).value
        if kind == "num":
            s1, s2 = fmt_num(vb, 1), fmt_num(vc, 1)
        elif kind == "dec4":
            s1, s2 = f"{float(vb):.4f} (4.5y)", f"{float(vc):.4f} (5.0y)"
        elif kind == "dec2":
            s1, s2 = f"{float(vb):.2f}", f"{float(vc):.2f}"
        elif kind == "pct":
            s1, s2 = fmt_pct(vb, 1), fmt_pct(vc, 1)
        elif kind == "pct_s":
            s1, s2 = fmt_pct(vb, 1, signed=True), fmt_pct(vc, 1, signed=True)
        elif kind == "eur":
            s1, s2 = fmt_eur(vb, 2), fmt_eur(vc, 2)
        elif kind == "usd":
            s1, s2 = fmt_usd(vb, 2), fmt_usd(vc, 2)
        elif kind == "cross":
            s1, s2 = fmt_mult(vb, 1), fmt_pct(vc, 2)
        br_rows.append([lbl, s1, s2])
        if b:
            br_b.add(idx)
        if s:
            br_s.add(idx)

    add_styled_table(
        doc, ["DCF Valuation Bridge (€M, except per-share)", "Perpetuity Growth (Primary, g=2.50%)", "Exit Multiple (Cross-Check, 11.5x)"],
        br_rows, col_widths=[3.4, 1.8, 1.8], right_align_from=1,
        bold_row_indices=br_b, shade_row_indices=br_s, font_size=7.6,
        caption="Enterprise-to-Equity Valuation Bridge & Per-Share Implied Value (Base Case)",
        source="ADDDF_Financial_Model_2026-11-30.xlsx (DCF tab, rows 45–61; Q3 2026A BS bridge) [ASSUMPTION].",
    )

    add_body_p(
        doc,
        "**Terminal Value Concentration Diagnostic (`79.1%` of EV):** Perpetuity Terminal Value accounts for **79.1%** of Implied EV (`80.6%` under Exit Multiple), above the 50%–70% mature-company diagnostic benchmark flagged by automated DCF diagnostics. We intentionally do **not** manipulate WACC or terminal growth `g` to artificially compress this share. Elevated TV share is economically grounded for adidas because: (i) explicit FY2026E–FY2030E represents an active multi-year margin expansion phase (9.2% to 11.0% EBIT) rather than steady-state harvest; (ii) working capital and store lease renewals absorb cash during 7% annual top-line growth; and (iii) the perpetuity value implies a conservative **10.1x exit EV/EBITDA**—a **2.6x discount** to today's 12.7x peer median.",
    )

    add_figure_chart(
        doc, "chart_22_wacc_and_ufcf_pv_bridge.png",
        "Base Case EUR DCF Enterprise-to-Equity Value Waterfall Bridge",
        "Internal draft DCF model (7.97% WACC, 2.50% g, Q3 2026A BS bridge; 172.41M diluted shares) [ASSUMPTION].",
    )

    # 5x5 Sensitivity Table from Excel DCF!B65:G70
    sens_hdrs = ["WACC \\ Terminal g"] + [fmt_pct(ws_dcf.cell(65, c).value, 2) for c in range(3, 8)]
    sens_rows = []
    for r in range(66, 71):
        row_lbl = fmt_pct(ws_dcf.cell(r, 2).value, 2) + (" (Base)" if r == 68 else "")
        vals = [fmt_eur(ws_dcf.cell(r, c).value, 2) for c in range(3, 8)]
        if r == 68:
            vals[2] = f"[{vals[2]}]"
        sens_rows.append([row_lbl] + vals)

    add_styled_table(
        doc, sens_hdrs, sens_rows, col_widths=[1.75] + [1.05] * 5, right_align_from=1,
        bold_row_indices={2}, shade_row_indices={2}, font_size=7.8,
        caption="Live 5×5 DCF Sensitivity Matrix — Implied Share Price in EUR (WACC vs. Terminal Growth g)",
        source="ADDDF_Financial_Model_2026-11-30.xlsx (DCF tab, live formula grid C66:G70; Center = €249.35) [ASSUMPTION].",
    )

    add_figure_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "DCF 5×5 Two-Way Sensitivity Heatmap — WACC vs. Terminal Growth (EUR/sh)",
        "Internal live-formula DCF model (Center cell: 7.97% WACC, 2.50% g = €249.35/sh) [ASSUMPTION].",
    )

    add_section_heading(doc, "4.3 Comparable Company Valuation (50% Combined Weight)", level=2)
    add_body_p(
        doc,
        "We benchmark adidas against nine global public sportswear peers (`NKE`, `2020.HK`, `7936.T`, `AS`, `LULU`, `DECK`, `ONON`, `PUM.DE`, `UAA`), with all market capitalizations, gross debt, cash, NCI, and LTM financials converted uniformly to **EUR millions** at November 27, 2026 live FX rates (`EURUSD=X = 1.097213`). Distressed peer `PUM.DE` (negative LTM EBITDA of -€23M, net loss) is marked `NM` on earnings/EBITDA multiples so outliers do not distort statistical medians.",
    )

    comp_hdrs = ["Company", "Ticker", "MCap (€M)", "EV (€M)", "LTM Rev", "Rev Gr.", "GM %", "EBITDA %", "EV/Rev", "EV/EBITDA", "LTM P/E", "Fwd P/E"]
    comp_rows, comp_b, comp_s = [], set(), set()
    comp_row_indices = list(range(6, 15)) + [16, 17, 18, 19, 20, 22]
    for idx, r in enumerate(comp_row_indices):
        name = str(ws_comp.cell(r, 1).value)
        if r == 22:
            name = "adidas AG (Subject)"
        elif r == 18:
            name = "Peer Median"
        tk = str(ws_comp.cell(r, 2).value or "—")
        if r == 22:
            tk = "ADS.DE"
        is_stat = r in (16, 17, 18, 19, 20)
        row_v = [
            name[:22],
            tk if not is_stat else "—",
            "—" if is_stat else fmt_num(ws_comp.cell(r, 3).value, 0),
            "—" if is_stat else fmt_num(ws_comp.cell(r, 7).value, 0),
            "—" if is_stat else fmt_num(ws_comp.cell(r, 8).value, 0),
            fmt_pct(ws_comp.cell(r, 9).value, 1, signed=True),
            fmt_pct(ws_comp.cell(r, 10).value, 1),
            fmt_pct(ws_comp.cell(r, 12).value, 1),
            fmt_mult(ws_comp.cell(r, 13).value, 1),
            fmt_mult(ws_comp.cell(r, 14).value, 1),
            fmt_mult(ws_comp.cell(r, 15).value, 1),
            fmt_mult(ws_comp.cell(r, 16).value, 1),
        ]
        comp_rows.append(row_v)
        if r in (18, 22):
            comp_b.add(idx)
            comp_s.add(idx)

    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.22, 0.56, 0.60, 0.60, 0.58, 0.50, 0.46, 0.52, 0.46, 0.54, 0.48, 0.48],
        right_align_from=2, bold_row_indices=comp_b, shade_row_indices=comp_s,
        font_size=6.5, caption="Global Sportswear & Athletic Footwear Comparable Companies (EUR Millions, As of 2026-11-27)",
        source="Yahoo Finance (2026-11-27), adidas AG Q3 2026 Release, ADDDF_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).",
    )

    add_body_p(
        doc,
        "**Multiple Selection & Premium/Discount Justification:** (i) **EV / FY2026E EBITDA (30% Weight):** We apply **11.0x Base** (range `9.5x–12.5x`) to FY2026E IFRS EBITDA of **€3,668.2M**, representing a disciplined **1.7x discount** to the **12.7x** peer median to reflect adidas's higher wholesale share (57.5%) and lower near-term EBITDA margin (13.5% vs. 17.5% median), yielding **€174.64 – €206.55 – €238.47/sh**. (ii) **Forward P/E (20% Weight):** We apply **17.5x Base** (range `15.0x–20.0x`, in line with the **17.3x** peer median) to FY2027E Continuing Operations Diluted EPS of **€11.15**, yielding **€167.26 – €195.13 – €223.01/sh**. (iii) **Precedent Transactions (0% Weight):** Given adidas's €30B+ DAX-40 scale, M&A takeout is not a base-case catalyst; historical sportswear transactions (~15x EBITDA for Amer Sports) serve solely as qualitative downside context.",
    )

    add_figure_chart(
        doc, "chart_19_peer_ev_ebitda_comparison.png",
        "Global Sportswear Comparable Companies — LTM EV/EBITDA Multiples",
        "Yahoo Finance (2026-11-27), adidas Q3 2026 Release (PUMA negative EBITDA excluded as NM).",
    )
    add_figure_chart(
        doc, "chart_20_peer_forward_pe_comparison.png",
        "Global Sportswear Comparable Companies — Forward P/E Multiples",
        "Yahoo Finance consensus NTM P/E (2026-11-27); adidas on FY27E Diluted EPS €11.15 [ASSUMPTION] (PUMA NM).",
    )

    add_section_heading(doc, "4.4 Blended Valuation Summary, Football Field & 12-Month Target Price", level=2)

    val_rows = []
    for r in range(20, 26):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_eur(ws_val.cell(r, 2).value, 2),
            fmt_eur(ws_val.cell(r, 3).value, 2),
            fmt_eur(ws_val.cell(r, 4).value, 2),
            fmt_pct(ws_val.cell(r, 5).value, 0),
            fmt_eur(ws_val.cell(r, 6).value, 2),
            fmt_pct(ws_val.cell(r, 7).value, 1, signed=True),
        ])
    val_rows.append([
        "Headline 12-Month Target Price (Rounded)", "—", fmt_eur(tp_eur, 2), "—", "100%", fmt_usd(tp_usd, 2) + " (ADDDF)", fmt_pct(ret_pct, 1, signed=True),
    ])

    add_styled_table(
        doc, ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Weighted Base", "Implied Upside"],
        val_rows, col_widths=[2.50, 0.72, 0.75, 0.72, 0.56, 0.95, 0.80], right_align_from=1,
        bold_row_indices={5, 6}, shade_row_indices={5, 6}, italic_row_indices={3, 4},
        font_size=7.4, caption="Multi-Methodology Blended Valuation Summary & 12-Month Target Price",
        source="ADDDF_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; EURUSD=X = 1.097213 as of 2026-11-27) [ASSUMPTION].",
    )

    add_body_p(
        doc,
        "Cross-checking our blended **€226.00** (`$247.97` USD) target price against our **20% Bear / 60% Base / 20% Bull** probability-weighted expected value yields **€227.60/sh** (`$249.73` USD, +30.9% upside), confirming strong alignment between deterministic valuation weighting and scenario risk/reward.",
    )

    add_figure_chart(
        doc, "chart_32_valuation_football_field.png",
        "Valuation Football Field Summary — DCF, Trading Comps & 52W Range (EUR/sh)",
        "Internal draft valuation model & Yahoo Finance (as of 2026-11-27) [ASSUMPTION].",
    )

    add_section_heading(doc, "4.5 Key Upcoming Catalysts & Risks to Price Target (Next 12 Months)", level=2)
    cats = [
        "**Q4 2026 Preliminary Results & FY2027 Guidance (Late Jan / Early Mar 2027):** Confirmation of European Q4 high-single-digit shipment recovery post-SAP ERP cutover, delivery of **~€2.5B FY2026 EBIT**, formal FY2027 high-single-digit revenue / mid-teens EBIT outlook, and announcement of a **FY2027 share buyback tranche** (~€600M–€1.0B).",
        "**CFO Transition & Working Capital Roadmap (Jan–Mar 2027):** Incoming CFO **Birgit Kretschmer** (25-year adidas alumna, former C&A Group CFO) outlining concrete inventory normalization (DIO toward <160d) and structural G&A leverage following Q4 2026's €100M efficiency investments.",
        "**2027 Annual General Meeting & Dividend Expansion (May 2027):** Expected dividend hike from €2.80 (FY2025) toward ~€3.30–€3.40/share (+18%–21% YoY), reinforcing capital-return discipline under Chairman Nassef Sawiris.",
        "**Running & Superstar Franchise Scaling (H1 2027):** Sustained double-digit *Adizero* (*Evo SL*, *Adios Pro 5*) market-share gains and global *Superstar* scaling offsetting Terrace maturation.",
        "**U.S. Tariff Policy & Litigation Clarity (2027):** Final resolution of remaining U.S. tariff refund claims and stabilization of Vietnam/Indonesia footwear import duties.",
    ]
    for c_txt in cats:
        add_bullet_p(doc, c_txt, symbol="• ", space_after=3.2, size=9.2)

    add_body_p(
        doc,
        "**Primary Downside Risks to Target Price:** (1) Terrace footwear saturation without sufficient Running/Superstar offset pushing FY2027E growth below 4% (Bear Case €148.00, -14.9%); (2) unmitigated 10%–20% incremental U.S. tariffs on Vietnam/Indonesia footwear cutting gross margin by 100–150 bps; and (3) faster-than-expected wholesale recovery by Nike in North America and Europe during 2027.",
    )

    # =========================================================================
    # APPENDICES (MANDATORY: A MODEL TABLES, B DATA SOURCES, C DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Tables (Balance Sheet & Cash Flow)", level=1)

    # Full Consolidated Balance Sheet (FY22A–FY30E incl. Q3 2026A)
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_hdrs = ["IFRS Balance Sheet (€M)"] + [str(ws_bs.cell(4, c).value).replace("FY20", "FY").replace("Q3 2026A", "Q3 26A") for c in bs_cols]
    bs_spec = [
        (6, "Cash & Cash Equivalents", False, False),
        (7, "Accounts Receivable", False, False),
        (8, "Inventories", False, False),
        (9, "Other Current Assets", False, False),
        (10, "Total Current Assets", True, False),
        (12, "PP&E (Net)", False, False),
        (13, "Right-of-Use Assets (IFRS 16)", False, False),
        (14, "Goodwill", False, False),
        (15, "Other Intangible Assets", False, False),
        (16, "DTA & Other Non-Current", False, False),
        (17, "Total Non-Current Assets", True, False),
        (18, "Total Assets", True, True),
        (20, "Short-Term Borrowings", False, False),
        (21, "Accounts Payable", False, False),
        (22, "Current Lease Liabilities", False, False),
        (23, "Accrued & Other Curr. Liab.", False, False),
        (24, "Total Current Liabilities", True, False),
        (25, "Long-Term Borrowings", False, False),
        (26, "Non-Current Lease Liab.", False, False),
        (27, "Pensions, DTL & Other NC", False, False),
        (28, "Total Non-Current Liab.", True, False),
        (29, "Total Liabilities", True, False),
        (32, "Shareholders' Equity", True, False),
        (33, "Non-Controlling Interests", False, False),
        (34, "Total Equity", True, False),
        (35, "Total Liab. & Equity", True, True),
        (36, "Balance Sheet Check (0.00)", True, False),
        (39, "Total Gross Debt (w/ Leases)", True, False),
        (42, "Net Debt (incl. Leases)", False, False),
    ]
    bs_rows, bs_b, bs_s = [], set(), set()
    for idx, (r, lbl, b, s) in enumerate(bs_spec):
        bs_rows.append([lbl] + [fmt_num(ws_bs.cell(r, c).value, 0) for c in bs_cols])
        if b:
            bs_b.add(idx)
        if s:
            bs_s.add(idx)

    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[1.75] + [0.525] * 10, right_align_from=1,
        bold_row_indices=bs_b, shade_row_indices=bs_s, font_size=6.6,
        caption="Appendix Table A1 — Consolidated IFRS Balance Sheet (FY2022A–FY2030E, incl. Q3 2026A)",
        source="adidas AG AR2022–AR2025, Q3 2026 Release (p. 14), ADDDF_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )

    # Full Consolidated Cash Flow Statement (FY22A–FY30E)
    cf_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    cf_hdrs = ["IFRS Cash Flow Statement (€M)"] + [str(ws_cf.cell(4, c).value).replace("FY20", "FY") for c in cf_cols]
    cf_spec = [
        (6, "Net Income (Total Consolidated)", False, False),
        (7, "D&A & Net Impairments (incl. ROU)", False, False),
        (8, "Equity-Settled SBC", False, False),
        (9, "Other Non-Cash & Tax Timing", False, False),
        (10, "Change in Accounts Receivable", False, False),
        (11, "Change in Inventories", False, False),
        (12, "Change in Accounts Payable", False, False),
        (13, "Change in Other WC & Op. Items", False, False),
        (14, "Cash Flow from Operations (CFO)", True, True),
        (17, "Capital Expenditures (PP&E & Intang.)", False, False),
        (18, "Disposals, Investments & Other CFI", False, False),
        (19, "Cash Flow from Investing (CFI)", True, False),
        (22, "Net Debt Issuance / (Repayment)", False, False),
        (23, "IFRS 16 Lease Principal Repayments", False, False),
        (24, "Dividends Paid (Parent Shareholders)", False, False),
        (25, "Dividends Paid (NCI)", False, False),
        (26, "Share Repurchases (Buybacks)", False, False),
        (27, "Interest Paid & Other CFF", False, False),
        (28, "Cash Flow from Financing (CFF)", True, False),
        (29, "FX Effect on Cash", False, False),
        (30, "Net Change in Cash", True, False),
        (32, "Ending Cash & Equivalents", True, True),
        (35, "Standard Free Cash Flow (CFO - CapEx)", True, False),
        (37, "Adjusted FCF (Post-IFRS 16 Leases)", True, True),
    ]
    cf_rows, cf_b, cf_s = [], set(), set()
    for idx, (r, lbl, b, s) in enumerate(cf_spec):
        cf_rows.append([lbl] + [fmt_num(ws_cf.cell(r, c).value, 0) for c in cf_cols])
        if b:
            cf_b.add(idx)
        if s:
            cf_s.add(idx)

    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.05] + [0.55] * 9, right_align_from=1,
        bold_row_indices=cf_b, shade_row_indices=cf_s, font_size=6.7,
        caption="Appendix Table A2 — Consolidated IFRS Cash Flow Statement & Post-Lease FCF Reconciliation (FY2022A–FY2030E)",
        source="adidas AG AR2022–AR2025 (p. 314), ADDDF_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    add_body_p(
        doc,
        "All historical financial statements, segment/channel breakdowns, balance sheet footnotes, and governance disclosures in this draft initiation report are sourced directly from audited adidas AG EU-endorsed IFRS regulatory filings and official Investor Relations releases (zero third-party scraped estimates; zero external Drive URLs):",
    )

    refs = [
        ("adidas AG — Q3 2026 / Nine Months 2026 Results Press Release & Condensed IFRS Statements (Published Oct 29, 2026)",
         "https://res.cloudinary.com/confirmed-web/image/upload/v1793253420/adidas-group/press-releases/2026/EN_Q3_2026_Results_Final_sgrtti.pdf"),
        ("adidas AG — Annual Report 2025 (Audited Consolidated IFRS Financial Statements, Notes 16/19/25–27/31–36 & Ten-Year Overview; Published Mar 4, 2026)",
         "https://report.adidas-group.com/2025/en/_assets/downloads/annual-report-adidas-ar25.pdf"),
        ("adidas AG — Annual Report 2024 (Consolidated Income Statement & Restated IFRS 8 Geographic Segments; Published Mar 5, 2025)",
         "https://report.adidas-group.com/2024/en/group-management-report-financial-review/business-performance/income-statement.html"),
        ("adidas AG — Annual Report 2023 (Audited IFRS Income Statement & Turnaround Review; Published Mar 2024)",
         "https://report.adidas-group.com/2023/en/group-management-report-financial-review/business-performance/income-statement.html"),
        ("adidas AG — Annual Report 2022 (Audited IFRS Income Statement & Yeezy Termination Impact; Published Mar 2023)",
         "https://report.adidas-group.com/2022/en/group-management-report-financial-review/business-performance/income-statement.html"),
        ("adidas AG Ad-Hoc Release — CEO Bjørn Gulden Contract Extension to Dec 31, 2030 & Supervisory Board Chair Transition to Nassef Sawiris (Mar 4, 2026)",
         "https://company.adidas.com/en/media/press-releases/adidas-ag-extends-bjorn-guldens-contract-as-chief-executive-officer-and-initiates-transition-at-the-helm-of-the-supervisory-board"),
        ("adidas AG Press Release — Birgit Kretschmer Appointed CFO Succeeding Harm Ohlmeyer Effective Jan 1, 2027 (Jul 30, 2026)",
         "https://company.adidas.com/en/media/press-releases/birgit-kretschmer-to-succeed-harm-ohlmeyer-as-cfo-of-adidas"),
        ("adidas AG Investor Relations — 2026 Share Buyback Program & Share Cancellation Disclosures",
         "https://www.adidas-group.com/en/investors/share/share-buyback"),
        ("Yahoo Finance — Live Market Data & Peer Comps (ADS.DE, ADDDF, EURUSD=X, ^GDAXI, NKE, 2020.HK, 7936.T, AS, LULU, DECK, ONON, PUM.DE, UAA; As of Nov 27, 2026)",
         "https://finance.yahoo.com/quote/ADS.DE/"),
        ("Deutsche Bundesbank / Trading Economics — German 10-Year Bund Benchmark Yield (~3.26%, As of Nov 26–27, 2026)",
         "https://tradingeconomics.com/germany/government-bond-yield"),
    ]
    for idx, (label, url) in enumerate(refs, start=1):
        rp = doc.add_paragraph()
        rp.paragraph_format.left_indent = Inches(0.24)
        rp.paragraph_format.first_line_indent = Inches(-0.24)
        rp.paragraph_format.space_before = Pt(0)
        rp.paragraph_format.space_after = Pt(3.5)
        r_num = rp.add_run(f"{idx}. {label}: ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.6)
        r_num.font.color.rgb = RGB_DARK
        add_hyperlink(rp, url, url, font_size=8.3)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)

    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed equity research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon as a final institutional research report.",
        "**Not Investment Advice / No Solicitation:** This draft is provided strictly for internal informational and analytical review purposes. It does not constitute personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to enter into any transaction in securities of adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF / ADR: ADDYY) or any comparable company mentioned herein.",
        "**Accounting Basis, Data & Assumption Notice:** Historical financial figures for adidas AG are sourced from audited EU-endorsed IFRS Annual Reports (FY2021–FY2025) and condensed interim IFRS disclosures (Q3/9M 2026 Results Release, October 29, 2026). All forward financial projections, scenario trajectories, WACC inputs, and valuation multiples represent illustrative draft analyst assumptions tagged [ASSUMPTION] subject to independent human verification. Any figure that could not be verified from a primary source is explicitly marked [UNSOURCED]. Stock-Based Compensation is strictly expensed in IFRS Operating Profit and DCF Unlevered Free Cash Flow; Non-IFRS metrics (Adjusted Operating Profit ex-Yeezy/tariff refund, Adjusted Post-Lease FCF) are explicitly reconciled to statutory IFRS measures.",
        "**Standardized Investment Rating Scale:** Ratings are assigned solely on implied 12-month price appreciation (primary listing ADS.DE in EUR, reconciled 1:1 to ADDDF in USD via spot FX): Buy = Implied 12-month return >= +15.0%; Hold = Implied 12-month return between -10.0% and +15.0%; Sell = Implied 12-month return <= -10.0%. Target prices and ratings are subject to material change without notice based on quarterly earnings, macroeconomic conditions, FX/tariff movements, and human analyst review.",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.5, size=8.6)

    # Review & Sign-Off Block
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Human Sign-Off"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending Approval"],
        ["Draft Preparation Date / Market Anchor", "2026-11-30 / 2026-11-27", "DRAFT — INTERNAL REVIEW ONLY"],
    ]
    add_styled_table(
        doc, ["Review Role", "Designated Reviewer / Date", "Approval Status"], sign_rows,
        col_widths=[2.3, 2.7, 2.0], right_align_from=99, bold_row_indices=set(),
        font_size=8.2, caption="Internal Analyst Review & Sign-Off Control Block",
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Successfully assembled {OUT_DOCX} with {FIG_COUNTER} sequential figures.")


if __name__ == "__main__":
    main()

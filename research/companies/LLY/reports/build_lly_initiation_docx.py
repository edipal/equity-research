#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage Report (.docx) for
Eli Lilly and Company (NYSE: LLY) as of November 28, 2026.

Reads cached values directly from the LibreOffice-recalculated Excel workbook
(LLY_Financial_Model_2026-11-28.xlsx), integrates Task 1 Company Research prose,
Task 3 Valuation Analysis, all 20 Task 4 300 DPI PNG charts, clickable external
hyperlinks, Word TOC/PAGE/NUMPAGES XML fields, and mandatory Disclosures.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, List, Sequence

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

ROOT = Path("research/companies/LLY")
MODEL_PATH = ROOT / "models/LLY_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = ROOT / "reports/LLY_Research_Document_2026-11-28.md"
VALUATION_MD = ROOT / "reports/LLY_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/LLY_Initiation_Report_2026-11-28.docx"

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_LIGHT_BLUE = "D9E1F2"
HEX_ICE = "EEF4FA"
HEX_GRAY = "F2F2F2"
HEX_BORDER = "BFBFBF"
HEX_RED_BG = "FCE4D6"
HEX_RED = "C00000"
HEX_GREEN = "2E8B57"
HEX_SLATE = "595959"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1F, 0x1F, 0x1F)
RGB_SLATE = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x2E, 0x8B, 0x57)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / Styling Helpers
# ---------------------------------------------------------------------------

def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color: str = HEX_BORDER, sz: str = "4", inside_h: bool = True, inside_v: bool = False) -> None:
    tblPr = table._tbl.tblPr
    iv = f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>' if inside_v else '<w:insideV w:val="none"/>'
    ih = f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>' if inside_h else '<w:insideH w:val="none"/>'
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  {ih}{iv}'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_table_no_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/><w:bottom w:val="none"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_paragraph_bottom_border(p, color: str = HEX_NAVY, sz: str = "12") -> None:
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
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


def add_styled_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = RGB_DARK) -> None:
    """Parse lightweight markdown inline formatting (**bold**, *italic*, `code`) with ZERO raw tokens left."""
    # Strip backticks cleanly
    cleaned = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(cleaned):
        if m.start() > pos:
            r = p.add_run(cleaned[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(cleaned):
        r = p.add_run(cleaned[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    if level == 1:
        p = doc.add_heading(title, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY
        add_paragraph_bottom_border(p, HEX_NAVY, "12")
    elif level == 2:
        p = doc.add_heading(title, level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11.5)
            r.font.bold = True
            r.font.color.rgb = RGB_BLUE
    else:
        p = doc.add_heading(title, level=3)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(10.5)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "• ", space_after: float = 3.0, size: float = 9.3) -> None:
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
    rb.font.color.rgb = RGB_NAVY
    add_styled_runs(p, text, base_size=size)


def add_callout_box(doc: Document, title: str, body: str, fill_hex: str = HEX_ICE, border_hex: str = HEX_NAVY) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.0)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=70, bottom=70, left=110, right=110)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + ": ")
    rt.bold = True
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.font.color.rgb = RGB_NAVY if border_hex == HEX_NAVY else RGB_RED
    add_styled_runs(p, body, base_size=9.2)
    set_row_cant_split(tbl.rows[0])
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_data_table(
    doc: Document,
    title: str,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    source: str,
    col_widths: Sequence[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    left_align_cols: set[int] | None = None,
    cell_pad_v: int = 30,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    left_align_cols = left_align_cols if left_align_cols is not None else {0}

    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.bold = True
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.color.rgb = RGB_NAVY

    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color="D9D9D9", sz="4", inside_h=True, inside_v=False)

    # Header Row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=cell_pad_v + 6, bottom=cell_pad_v + 6, left=45, right=45)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_align_cols else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    # Data Rows
    for i, row_vals in enumerate(rows):
        r_obj = tbl.rows[i + 1]
        set_row_cant_split(r_obj)
        is_hl = i in highlight_rows
        is_bold = (i in bold_rows) or is_hl
        bg = HEX_LIGHT_BLUE if is_hl else (HEX_GRAY if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = r_obj.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=45, right=45)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_align_cols else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("`", "").replace("**", ""))
            r.bold = is_bold
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.6)
        sr.font.color.rgb = RGB_SLATE


class FigureCounter:
    def __init__(self, start: int = 1):
        self.n = start

    def next(self) -> int:
        val = self.n
        self.n += 1
        return val


def add_chart(doc: Document, fig_counter: FigureCounter, fname: str, title: str, source: str, width_inches: float = 5.95) -> None:
    fnum = fig_counter.next()
    img_path = CHARTS_DIR / fname
    assert img_path.exists(), f"Missing chart PNG: {img_path}"

    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cap_r = cap_p.add_run(f"Figure {fnum} - {title}")
    cap_r.bold = True
    cap_r.font.name = "Calibri"
    cap_r.font.size = Pt(9.5)
    cap_r.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    src_r = src_p.add_run(f"Source: {source}")
    src_r.italic = True
    src_r.font.name = "Calibri"
    src_r.font.size = Pt(8.0)
    src_r.font.color.rgb = RGB_SLATE


# ---------------------------------------------------------------------------
# Markdown Section Parser (Clean conversion to native Word styles)
# ---------------------------------------------------------------------------

def extract_md_section(md_text: str, start_heading: str, end_heading: str | None = None) -> str:
    lines = md_text.splitlines()
    start_idx = None
    end_idx = len(lines)
    for idx, line in enumerate(lines):
        if start_idx is None and line.strip().startswith(start_heading):
            start_idx = idx
            continue
        if start_idx is not None and end_heading and line.strip().startswith(end_heading):
            end_idx = idx
            break
    if start_idx is None:
        return ""
    return "\n".join(lines[start_idx:end_idx])


def render_md_block(doc: Document, md_block: str, heading_offset: int = 0) -> None:
    """Convert markdown text (headings, paragraphs, bullets, pipe tables) to native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        raw = lines[i]
        s = raw.strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith(">"):
            quote_txt = s.lstrip(">").strip()
            add_callout_box(doc, "Note", quote_txt)
            i += 1
            continue
        if s.startswith("### "):
            add_section_heading(doc, s[4:].replace("`", ""), level=min(3, 2 + heading_offset))
            i += 1
            continue
        if s.startswith("## "):
            # Skip top-level section title if handled externally
            i += 1
            continue
        # Pipe Table detection
        if s.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            headers = [c.strip().replace("**", "").replace("`", "") for c in s.strip("|").split("|")]
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                r_cells = [c.strip().replace("**", "").replace("`", "") for c in lines[i].strip("|").split("|")]
                while len(r_cells) < len(headers):
                    r_cells.append("")
                rows.append(r_cells[:len(headers)])
                i += 1
            ncols = len(headers)
            if ncols == 2:
                widths = [2.2, 4.8]
            elif ncols == 3:
                widths = [1.8, 2.2, 3.0]
            elif ncols == 4:
                widths = [1.5, 1.5, 1.5, 2.5]
            elif ncols == 5:
                widths = [1.6, 1.2, 1.2, 1.2, 1.8]
            elif ncols == 6:
                widths = [1.7, 0.95, 0.95, 0.95, 0.95, 1.5]
            else:
                widths = [7.0 / ncols] * ncols
            # Detect bold summary rows
            b_rows = {idx for idx, rv in enumerate(rows) if any(k in rv[0].lower() for k in ("total", "blended", "probability", "median", "eli lilly"))}
            add_data_table(doc, "", headers, rows, "", col_widths=widths, bold_rows=b_rows, font_size=7.8 if ncols >= 6 else 8.2)
            continue
        # Bullet or numbered list
        if s.startswith("- ") or s.startswith("* "):
            add_bullet_p(doc, s[2:], bullet_char="• ")
            i += 1
            continue
        num_m = re.match(r"^(\d+\.)\s+(.*)$", s)
        if num_m:
            add_bullet_p(doc, num_m.group(2), bullet_char=f"{num_m.group(1)} ")
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, s)
        i += 1


# ---------------------------------------------------------------------------
# Formatting Helpers for Excel Data
# ---------------------------------------------------------------------------

def fm(v: Any, dec: int = 0) -> str:
    if v is None or isinstance(v, str):
        return "-" if v is None else str(v)
    if dec == 0:
        return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
    return f"${v:,.{dec}f}" if v >= 0 else f"(${abs(v):,.{dec}f})"


def fn(v: Any, dec: int = 0) -> str:
    if v is None or isinstance(v, str):
        return "-" if v is None else str(v)
    if dec == 0:
        return f"{v:,.0f}" if v >= 0 else f"({abs(v):,.0f})"
    return f"{v:,.{dec}f}" if v >= 0 else f"({abs(v):,.{dec}f})"


def fp(v: Any, dec: int = 1) -> str:
    if v is None or isinstance(v, str):
        return "-" if v is None else str(v)
    return f"{v * 100:.{dec}f}%"


def fx(v: Any, dec: int = 1) -> str:
    if v is None or isinstance(v, str):
        return "-" if v is None else str(v)
    return f"{v:.{dec}f}x"


# ---------------------------------------------------------------------------
# Main Document Assembly
# ---------------------------------------------------------------------------

def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    research_text = RESEARCH_MD.read_text(encoding="utf-8")
    valuation_text = VALUATION_MD.read_text(encoding="utf-8")

    # Key headline numbers read directly from recalculated Excel workbook
    cur_px = float(ws_val["C15"].value)       # 1392.38
    pt_unr = float(ws_val["C16"].value)       # 1459.64
    pt_rnd = float(ws_val["C17"].value)       # 1460.00
    imp_ret = float(ws_val["C18"].value)      # 0.0486
    div_yld = float(ws_val["C19"].value)      # 0.0050
    tot_ret = float(ws_val["C20"].value)      # 0.0535
    rating = str(ws_val["C21"].value).upper() # HOLD
    mkt_cap_b = float(ws_wacc["C20"].value) / 1000.0   # 1243.5B
    ev_b = float(ws_comps["F21"].value)                # 1284.1B
    wacc_val = float(ws_wacc["C30"].value)             # 0.077816
    perp_px = float(ws_dcf["C64"].value)               # 1362.55
    exit_px = float(ws_dcf["C77"].value)               # 1635.05
    tv_pct = float(ws_dcf["C70"].value)                # 0.829
    prob_ev = float(ws_val["F28"].value)               # 1457.62

    doc = Document()
    fig_counter = FigureCounter(1)

    # Page Setup (Letter, 0.75" L/R, 0.65" T/B)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.top_margin = Inches(0.50)
    sec.bottom_margin = Inches(0.55)
    sec.different_first_page_header_footer = True

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Running Header (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run(f"Eli Lilly and Company (NYSE: LLY)  |  INITIATING COVERAGE — {rating} (12M PT: ${pt_rnd:,.0f})  |  November 28, 2026")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.0)
    hr.font.color.rgb = RGB_SLATE
    add_paragraph_bottom_border(hp, HEX_BORDER, "4")

    # Running Footer (Pages 2+ AND First Page)
    for ftr in (sec.first_page_footer, sec.footer):
        fp_tbl = ftr.add_table(rows=1, cols=2, width=Inches(7.0))
        set_table_no_borders(fp_tbl)
        c0, c1 = fp_tbl.rows[0].cells
        c0.width = Inches(5.4)
        c1.width = Inches(1.6)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
        r0.font.name = "Calibri"
        r0.font.size = Pt(7.5)
        r0.font.bold = True
        r0.font.color.rgb = RGB_RED

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        r1a = p1.add_run("Page ")
        r1a.font.name = "Calibri"
        r1a.font.size = Pt(7.5)
        r1a.font.color.rgb = RGB_SLATE
        r1p = p1.add_run()
        r1p.font.name = "Calibri"
        r1p.font.size = Pt(7.5)
        r1p.font.color.rgb = RGB_SLATE
        add_field(r1p, "PAGE")
        r1b = p1.add_run(" of ")
        r1b.font.name = "Calibri"
        r1b.font.size = Pt(7.5)
        r1b.font.color.rgb = RGB_SLATE
        r1n = p1.add_run()
        r1n.font.name = "Calibri"
        r1n.font.size = Pt(7.5)
        r1n.font.color.rgb = RGB_SLATE
        add_field(r1n, "NUMPAGES")

    # =======================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =======================================================================
    # 1. Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    bc = b_tbl.cell(0, 0)
    bc.width = Inches(7.0)
    set_cell_shading(bc, HEX_RED_BG)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = RGB_RED

    # 2. Initiating Coverage Navy Header Bar
    h_tbl = doc.add_table(rows=1, cols=1)
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    h_tbl.autofit = False
    hc = h_tbl.cell(0, 0)
    hc.width = Inches(7.0)
    set_cell_shading(hc, HEX_NAVY)
    set_cell_margins(hc, top=60, bottom=60, left=100, right=100)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_before = Pt(0)
    hp1.paragraph_format.space_after = Pt(1)
    hr1 = hp1.add_run("INITIATING COVERAGE  |  Eli Lilly and Company (NYSE: LLY)")
    hr1.bold = True
    hr1.font.name = "Calibri"
    hr1.font.size = Pt(14.5)
    hr1.font.color.rgb = RGB_WHITE
    hp2 = hc.add_paragraph()
    hp2.paragraph_format.space_before = Pt(0)
    hp2.paragraph_format.space_after = Pt(0)
    hr2 = hp2.add_run("Healthcare — Global Biopharmaceuticals  |  USD (US GAAP, FY End Dec 31)  |  November 28, 2026")
    hr2.font.name = "Calibri"
    hr2.font.size = Pt(8.5)
    hr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2)
    sp0.paragraph_format.space_after = Pt(2)

    # 3. Two-Column Top Panel: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    set_table_no_borders(top_tbl)
    top_tbl.columns[0].width = Inches(2.68)
    top_tbl.columns[1].width = Inches(4.32)
    lc, rc = top_tbl.rows[0].cells
    lc.width = Inches(2.68)
    rc.width = Inches(4.32)
    set_cell_margins(lc, top=10, bottom=10, left=0, right=50)
    set_cell_margins(rc, top=10, bottom=10, left=20, right=0)

    # Nested Rating Box inside left cell
    rbox = lc.add_table(rows=9, cols=2)
    # Remove default empty leading paragraph in lc so rbox sits flush with Figure 1
    lc.paragraphs[0]._element.getparent().remove(lc.paragraphs[0]._element)
    rbox.autofit = False
    set_table_borders(rbox, color="D9D9D9", sz="4", inside_h=True, inside_v=False)
    rating_kv = [
        ("Rating", f"{rating}"),
        ("Price (Nov 27, 2026)", f"${cur_px:,.2f}"),
        ("12M Price Target", f"${pt_rnd:,.2f} (+{imp_ret*100:.1f}%)"),
        ("12M Total Return (incl. Div)", f"+{tot_ret*100:.1f}% (0.50% yld)"),
        ("52-Week Range", "$850.51 – $1,475.25"),
        ("Market Cap (Diluted)", f"${mkt_cap_b:,.1f}B"),
        ("Enterprise Value", f"${ev_b:,.1f}B"),
        ("Bear / Bull Targets", "$920 (-34%) / $1,990 (+43%)"),
        ("Moody's Credit Rating", "Aa2 (Stable, Nov 2026)"),
    ]
    for idx_r, (k, v) in enumerate(rating_kv):
        row_c = rbox.rows[idx_r]
        c_k, c_v = row_c.cells
        c_k.width = Inches(1.36)
        c_v.width = Inches(1.22)
        bg = HEX_NAVY if idx_r == 0 else (HEX_ICE if idx_r == 2 else (HEX_GRAY if idx_r % 2 == 1 else "FFFFFF"))
        set_cell_shading(c_k, bg)
        set_cell_shading(c_v, bg)
        set_cell_margins(c_k, top=16, bottom=16, left=40, right=20)
        set_cell_margins(c_v, top=16, bottom=16, left=20, right=40)
        pk = c_k.paragraphs[0]
        pk.paragraph_format.space_before = Pt(0)
        pk.paragraph_format.space_after = Pt(0)
        rk = pk.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.5)
        rk.bold = idx_r in (0, 2)
        rk.font.color.rgb = RGB_WHITE if idx_r == 0 else RGB_DARK
        pv = c_v.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pv.paragraph_format.space_before = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.8 if idx_r == 0 else 7.5)
        rv.bold = idx_r in (0, 1, 2)
        rv.font.color.rgb = RGB_WHITE if idx_r == 0 else (RGB_NAVY if idx_r == 2 else RGB_DARK)

    # Analyst Review Placeholder Block
    ap = lc.add_paragraph()
    ap.paragraph_format.space_before = Pt(3)
    ap.paragraph_format.space_after = Pt(0)
    ap.paragraph_format.line_spacing = 1.03
    ar1 = ap.add_run("Prepared for Review By: ")
    ar1.bold = True
    ar1.font.name = "Calibri"
    ar1.font.size = Pt(7.2)
    ar1.font.color.rgb = RGB_NAVY
    ar2 = ap.add_run("[ANALYST NAME — REVIEW REQUIRED]\nReview Date: Nov 28, 2026 | DRAFT — INTERNAL REVIEW\nScale: Buy ≥+15% | Hold -10% to +15% | Sell ≤-10%")
    ar2.font.name = "Calibri"
    ar2.font.size = Pt(7.0)
    ar2.font.color.rgb = RGB_SLATE

    # Right Column: Figure 1 Stock Price Chart (sized cleanly inside 4.32" cell with zero clipping)
    f1_num = fig_counter.next()
    rp_cap = rc.paragraphs[0]
    rp_cap.paragraph_format.space_before = Pt(0)
    rp_cap.paragraph_format.space_after = Pt(1)
    r_cap = rp_cap.add_run(f"Figure {f1_num} - Eli Lilly (LLY) 24-Month Stock Price Performance vs. S&P 500")
    r_cap.bold = True
    r_cap.font.name = "Calibri"
    r_cap.font.size = Pt(8.0)
    r_cap.font.color.rgb = RGB_NAVY

    rp_img = rc.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rp_img.paragraph_format.space_before = Pt(0)
    rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.48))

    rp_src = rc.add_paragraph()
    rp_src.paragraph_format.space_before = Pt(0)
    rp_src.paragraph_format.space_after = Pt(0)
    r_src = rp_src.add_run("Source: Macrotrends NYSE closes through Nov 27, 2026 (LLY +77.4% vs. S&P 500 +21.0% over 24M).")
    r_src.italic = True
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(6.8)
    r_src.font.color.rgb = RGB_SLATE

    # 4. Thesis Headline Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bar_tbl.autofit = False
    bar_c = bar_tbl.cell(0, 0)
    bar_c.width = Inches(7.0)
    set_cell_shading(bar_c, HEX_LIGHT_BLUE)
    set_cell_margins(bar_c, top=24, bottom=24, left=75, right=75)
    bar_p = bar_c.paragraphs[0]
    bar_p.paragraph_format.space_before = Pt(0)
    bar_p.paragraph_format.space_after = Pt(0)
    bar_r = bar_p.add_run(f"INITIATING COVERAGE — {rating}  |  UNRIVALED INCRETIN SCALE & MOAT, BUT VALUATION PRICED FOR PERFECTION")
    bar_r.bold = True
    bar_r.font.name = "Calibri"
    bar_r.font.size = Pt(8.8)
    bar_r.font.color.rgb = RGB_NAVY

    # 5. Four Quantified Page-1 Thesis Bullets
    p1_bullets = [
        "**Unmatched Dual-Agonist Leadership & 10-Year Exclusivity.** Tirzepatide (Mounjaro + Zepbound) reached $43.77B in 9M 2026 (+77% YoY; 65.2% of revenue per Q3 2026 10-Q filed Oct 29, 2026), lifting Q3 sales +39% YoY to $24.40B (+53% volume vs. -15% realized price) and FY26 guidance to $91.0B–$92.0B. With U.S. exclusivity through 2036 (FY2025 10-K pp. 12–13), revenue compounds at a 12.5% 5Y CAGR to $164.7B by FY31E [ASSUMPTION].",
        "**>$55B U.S. Manufacturing Moat Unlocks FCF Inflection.** Lilly has committed >$55B across 10 new U.S. plants since 2020, creating a capital-intensive supply barrier. As annual CapEx peaks ($11.5B–$12.2B in FY26E–FY27E) and normalizes to 5.0% of sales by FY31E, Levered FCF surges from $8.97B (FY25A) to $32.9B (FY27E) and $67.2B (FY31E; 40.8% margin), shifting $44.6B net debt to $90.5B net cash [ASSUMPTION].",
        "**Next-Wave Pipeline (Foundayo & Retatrutide) vs. Early Friction.** Foundayo (orforglipron) won FDA approval Apr 1, 2026 (first oral GLP-1 without food/water restrictions), while triple-agonist retatrutide delivered up to 30.3% weight loss in Phase 3 TRIUMPH-1. However, Foundayo's early sales ($184M Q3 2026; trailing oral Wegovy >4:1), -15% global net pricing, and $7.54B 9M26 acquired IPR&D warrant execution discipline.",
        "**Initiate at HOLD with $1,460.00 12M Target Price (+4.9% / +5.4% TSR).** After rallying +77.4% over 24M, LLY trades at $1,392.38 (28.4x FY27E Non-GAAP EPS vs. 8-peer median 17.8x; 21.0x FY27E Core EV/EBITDA). Our blended PT (45% Perp DCF $1,362.55 at 7.78% WACC / 3.00% g; 25% Exit DCF $1,635.05; 15% NTM EBITDA $1,496.17; 15% NTM P/E $1,421.99) shows balanced risk/reward (Bear $920 / Bull $1,990). Upgrade to Buy below $1,265.",
    ]
    for btxt in p1_bullets:
        bp_item = doc.add_paragraph()
        bp_item.paragraph_format.left_indent = Inches(0.16)
        bp_item.paragraph_format.first_line_indent = Inches(-0.12)
        bp_item.paragraph_format.space_before = Pt(2.0)
        bp_item.paragraph_format.space_after = Pt(1.0)
        bp_item.paragraph_format.line_spacing = 1.03
        sq = bp_item.add_run("■ ")
        sq.font.name = "Calibri"
        sq.font.size = Pt(7.6)
        sq.font.color.rgb = RGB_NAVY
        add_styled_runs(bp_item, btxt, base_size=7.7)

    # 6. Bottom Financial & Valuation Summary Table (FY2024A–FY2028E — compact single-line rows fit 100% on Page 1)
    p1_cols = [4, 5, 6, 7, 8]
    p1_hdrs = ["Summary Financials ($M, ex. per-share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    rev_p1 = [ws_is.cell(6, c).value for c in p1_cols]
    revg_p1 = [ws_is.cell(7, c).value for c in p1_cols]
    gm_p1 = [ws_is.cell(10, c).value for c in p1_cols]
    geb_p1 = [ws_is.cell(36, c).value for c in p1_cols]
    ceb_p1 = [ws_is.cell(40, c).value for c in p1_cols]
    cpm_p1 = [ws_is.cell(39, c).value for c in p1_cols]
    geps_p1 = [ws_is.cell(30, c).value for c in p1_cols]
    neps_p1 = [ws_is.cell(44, c).value for c in p1_cols]
    fcf_p1 = [ws_cf.cell(30, c).value for c in p1_cols]
    ev_m = ev_b * 1000.0

    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fm(v, 0) for v in rev_p1],
        ["Revenue YoY Growth (%)"] + [fp(v, 1) for v in revg_p1],
        ["GAAP Gross Margin (%)"] + [fp(v, 1) for v in gm_p1],
        ["GAAP EBITDA ($M, incl. IPR&D)"] + [fm(v, 0) for v in geb_p1],
        ["Core EBITDA ($M, ex-IPR&D)"] + [fm(v, 0) for v in ceb_p1],
        ["Core Performance Margin (Non-GAAP)"] + [fp(v, 1) for v in cpm_p1],
        ["GAAP Diluted EPS ($/sh)"] + [fm(v, 2) for v in geps_p1],
        ["Non-GAAP Diluted EPS ($/sh)"] + [fm(v, 2) for v in neps_p1],
        ["Levered Free Cash Flow ($M)"] + [fm(v, 0) for v in fcf_p1],
        ["P / Non-GAAP Diluted EPS (x)"] + [fx(cur_px / v, 1) for v in neps_p1],
        ["EV / Revenue (x)"] + [fx(ev_m / v, 1) for v in rev_p1],
        ["EV / Core EBITDA (x)"] + [fx(ev_m / v, 1) for v in ceb_p1],
    ]
    add_data_table(
        doc,
        "",
        p1_hdrs,
        p1_rows,
        "Eli Lilly FY2025 10-K (Feb 12, 2026), Q3 2026 10-Q (Oct 29, 2026), internal Base Case model [ASSUMPTION]. 'A'=actual; 'E'=estimate. Multiples at $1,392.38 & $1,284.1B EV (Nov 27, 2026). GAAP vs. Non-GAAP reconciled in Section 3.",
        col_widths=[2.50, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_rows={0, 4, 7, 8},
        highlight_rows=set(),
        font_size=7.3,
        cell_pad_v=14,
    )

    # =======================================================================
    # PAGE 2: TABLE OF CONTENTS (use page_break_before to avoid any blank page!)
    # =======================================================================
    add_section_heading(doc, "Table of Contents", level=1)
    doc.paragraphs[-1].paragraph_format.page_break_before = True
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4)
    toc_p.paragraph_format.space_after = Pt(8)
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    add_callout_box(
        doc,
        "Report Architecture & Model Linkage",
        "This draft initiating coverage package integrates primary SEC filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A), "
        "a 9-tab audited financial and valuation model (LLY_Financial_Model_2026-11-28.xlsx — 1,538 live formulas, 0 errors, validate_dcf.py PASS), "
        "and 20 publication-grade 300 DPI charts. All forward projections ('26E–'31E) are explicitly tagged [ASSUMPTION], and GAAP vs. Non-GAAP "
        "metrics are separated and reconciled throughout. Update TOC fields in Word/LibreOffice if pagination changes upon editorial review.",
    )

    # Report Quick Guide Table
    guide_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "HOLD rating, $1,460 PT (+4.9%), 4 thesis bullets, Figure 1 stock chart, FY24A–FY28E financial summary"],
        ["Section 1", "Investment Thesis & Risk Assessment", "4 core thesis pillars, disconfirming counter-thesis evidence, 12 categorized risks (4 categories)"],
        ["Section 2", "Company Overview (Company 101)", "Business model, history, 4 DEF 14A executive bios, products/pipeline, GTM, industry, 8 peers, TAM"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY22A–FY31E product/geo revenue, GAAP vs. Non-GAAP bridge, CapEx/FCF inflection, Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis", "7.78% gross-debt WACC, mid-year Perp DCF vs. end-of-year Exit DCF, 5×5 sensitivity, 8-peer comps, Football Field"],
        ["Appendix A", "Extended Financial Model Tables", "Full 10-year Income Statement, Cash Flow Statement, and Balance Sheet extracts from audited Excel"],
        ["Appendix B", "Data Sources & References", "Dated primary SEC EDGAR filings, IR releases, and market data sources with clickable hyperlinks"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory draft notice, not investment advice, [ASSUMPTION] policy, analyst review sign-off block"],
    ]
    add_data_table(
        doc,
        "Initiating Coverage Package Roadmap",
        ["Section", "Title", "Key Analytical Contents & Verified Exhibits"],
        guide_rows,
        "Internal draft initiating coverage package, November 28, 2026.",
        col_widths=[1.0, 2.2, 3.8],
        font_size=8.2,
        left_align_cols={0, 1, 2},
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =======================================================================
    add_section_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)

    add_section_heading(doc, "1.1 Core Investment Thesis — World-Class Franchise, Full Valuation (HOLD, $1,460 PT)", level=2)
    add_body_p(
        doc,
        "We initiate coverage of **Eli Lilly and Company (NYSE: LLY)** with a **HOLD** rating and a **12-month blended price target of $1,460.00**, "
        "implying **+4.9% price upside** (**+5.4% total return** including the $6.92/share annualized dividend, 0.50% yield) from the November 27, 2026 "
        "NYSE closing price of **$1,392.38**. Eli Lilly has engineered the most consequential commercial and financial transformation in modern pharmaceutical "
        "history — scaling from $28.54B in FY2022A revenue to $65.18B in FY2025A (+31.7% 3-year CAGR) and an estimated **$91.56B in FY2026E** (+40.5% YoY; "
        "aligned to raised management guidance of $91.0B–$92.0B per the Q3 2026 earnings release dated October 29, 2026). Yet following a **+77.4% share price "
        "rally over the past 24 months** (vs. +21.0% for the S&P 500), Lilly's **$1.24 trillion market capitalization** (28.4x FY2027E Non-GAAP EPS; 21.0x "
        "FY2027E Core EV/EBITDA) already capitalizes multi-year incretin dominance, margin expansion above 55%, and smooth pipeline execution. In a higher "
        "risk-free rate environment (10-Year US Treasury yield at 4.92% on November 27, 2026), our multi-methodology valuation signals balanced risk/reward "
        "rather than an asymmetric entry point.",
    )

    add_chart(
        doc,
        fig_counter,
        "chart_02_revenue_growth_trajectory.png",
        "Eli Lilly Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E)",
        "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Base Case model [ASSUMPTION].",
    )

    thesis_pillars = [
        "**Pillar 1 — Unrivaled Dual-Agonist Commercial Leadership & Decade-Long Exclusivity:** Tirzepatide (**Mounjaro** for Type 2 diabetes and ex-U.S. obesity; **Zepbound** for U.S. obesity and obstructive sleep apnea) generated **$43.77B in 9M 2026** (+77% YoY; 65.2% of consolidated revenue), expanding Lilly's U.S. and global incretin share even as Novo Nordisk launched oral Wegovy. In Q3 2026 alone, volume surged **+53% YoY**, overwhelming a **-15% global realized net price decline** to drive +39% top-line growth. Critically, tirzepatide holds U.S. compound patent exclusivity through **2036** (FY2025 10-K pp. 12–13) — a full decade of protected cash generation while peers confront steep 2026–2031 LOE cliffs (Merck Keytruda 2028; Novo semaglutide ex-U.S. 2026 / U.S. 2031–2032).",
        "**Pillar 2 — >$55B Capital-Intensive Manufacturing Moat & FCF Inflection:** Unlike software or conventional small-molecule pharma, sterile peptide API synthesis and high-speed autoinjector fill-finish require multi-billion-dollar, multi-year greenfield investments. Lilly has committed **>$55B across 10 new U.S. manufacturing sites since 2020** (Lebanon, IN; Concord & RTP, NC; Virginia; Texas; Alabama; Pennsylvania; Puerto Rico) alongside European fill-finish expansions (FY2025 10-K; Q3 2026 Release). Annual CapEx peaks at **$11.54B (FY26E)** and **$12.15B (FY27E)** `[ASSUMPTION]` before normalizing toward 5.0% of revenue by FY31E, unleashing a dramatic Levered Free Cash Flow surge from **$8.97B (FY25A)** to **$32.91B (FY27E)** and **$67.17B (FY31E; 40.8% FCF margin)**.",
        "**Pillar 3 — Multi-Wave Incretin & Specialty Pipeline Bridging Beyond 2036:** Lilly is aggressively layering second- and third-generation obesity modalities atop tirzepatide. **Foundayo (orforglipron)** earned FDA approval on **April 1, 2026** under the National Priority Voucher pathway as the only small-molecule oral GLP-1 without food or water restrictions, priced at $149–$349/month cash-pay via LillyDirect. Behind it, triple-agonist **retatrutide** (GIP/GLP-1/glucagon) delivered up to **30.3% average weight loss** in Phase 3 TRIUMPH-1 and >2x weight loss vs. Ozempic 2 mg, positioning for a late-2027/early-2028 launch. Meanwhile, non-incretin franchises — Oncology (Verzenio $4.35B 9M26, Jaypirca, Inluriyo), Immunology (Taltz $2.69B, Ebglyss, Omvoh), and Neuroscience (Kisunla) — scale toward **$32.5B by FY31E** `[ASSUMPTION]`.",
        "**Pillar 4 — Valuation Discipline & Asymmetric Rate Sensitivity at $1.24T Scale:** Our Base Case Perpetuity DCF (`WACC 7.78%`, `g 3.00%`, mid-year convention) produces **$1,362.55 (-2.1%)**, while Exit Multiple DCF (20.0x FY31E GAAP EBITDA, strict end-of-year discounting) produces **$1,635.05 (+17.4%)**, and growth-adjusted NTM peer multiples (22.5x FY27E Core EBITDA / 29.0x FY27E Non-GAAP EPS) yield **$1,496.17** and **$1,421.99**. Because **82.9%** of Perpetuity DCF Enterprise Value resides in terminal value (typical of hyper-growth reinvestment franchises), each +50 bps rise in WACC trims intrinsic value by ~$135/share. At $1,392.38, the stock offers modest upside (+4.9% to $1,460) vs. sharp Bear downside ($920, -33.9%) if pricing or oral execution disappoints.",
    ]
    for ptxt in thesis_pillars:
        add_bullet_p(doc, ptxt, bullet_char="■ ")

    add_section_heading(doc, "1.2 Disconfirming Evidence & Counter-Thesis Watch Items", level=2)
    add_body_p(
        doc,
        "In accordance with institutional research objectivity standards, we highlight five material counter-thesis data points already evidenced in 2026 primary filings that temper our rating to **HOLD**:",
    )
    disconfirming = [
        "**Foundayo Early Commercial Lag vs. Oral Wegovy:** Despite convenience advantages (no fasting/water window), Foundayo generated **$98M in Q2 2026** and **$184M in Q3 2026** ($281M YTD; Q3 2026 10-Q), trailing Novo Nordisk's oral Wegovy pill by **>4:1** in Q3 2026 sales. Commercial PBM formulary expansion in H1 2027 is essential to validate our $2.85B FY27E / $15.5B FY31E forecast `[ASSUMPTION]`.",
        "**Accelerating Net Price Compression (-15% Global in Q3 2026):** Lilly's Q3 2026 growth (+39%) masked a **-15% global realized price headwind** (vs. +53% volume), reflecting LillyDirect self-pay tiers, Medicare GLP-1 Bridge discounts (~$50/mo beneficiary copay effective Jul 1, 2026), and China NRDL concessions. Faster-than-modeled U.S. net price erosion (-20%/yr in our Bear Case) would compress gross margins below 82%.",
        "**Recurring Acquired IPR&D Cash Outflows ($7.54B in 9M 2026):** Lilly expensed **$7,541M** in acquired IPR&D across 9M 2026 (Centessa $6.59B, Kelonia $4.90B, AtaiBeckley $2.61B, Ventyx $1.18B, Curevo, Merida, LoQus23 $725M; Q3 2026 10-Q Note 3). Unlike consensus 'core performance' margins that look past IPR&D, we treat ongoing external pipeline replenishment ($2.8B–$3.3B/yr `[ASSUMPTION]`) as a real cash operating expense inside GAAP EBIT and DCF Unlevered FCF.",
        "**Extreme Single-Molecule Concentration (65.2% Tirzepatide):** Tirzepatide represents nearly two-thirds of total revenue and >75% of incremental operating profit. Any unexpected long-term pharmacovigilance signal, sterile manufacturing disruption, or disruptive next-gen rival carries outsized equity impact.",
        "**Post-2027 Medicare & IRA Policy Uncertainty:** On November 24, 2026, CMS revealed 40%–50% negotiated Medicare price cuts for **Trulicity** effective 2028. While tirzepatide (first approved May 2022) is shielded from IRA negotiation until the early 2030s, the Medicare GLP-1 Bridge demonstration expires December 31, 2027, creating legislative renewal risk for permanent Part D obesity reimbursement.",
    ]
    for dtxt in disconfirming:
        add_bullet_p(doc, dtxt, bullet_char="▸ ")

    add_section_heading(doc, "1.3 Investment Risk Matrix (12 Categorized Risks)", level=2)
    risk_md = extract_md_section(research_text, "## 9. RISK ASSESSMENT", "## 10. DATA SOURCES")
    render_md_block(doc, risk_md, heading_offset=1)

    doc.add_page_break()

    # =======================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — FULL TASK 1 CONTENT + CHARTS)
    # =======================================================================
    add_section_heading(doc, "2. Company Overview (Company 101)", level=1)

    # 2.1 Overview & Business Model
    add_section_heading(doc, "2.1 Business Description & Economic Architecture", level=2)
    render_md_block(doc, extract_md_section(research_text, "## 1. COMPANY OVERVIEW", "## 2. COMPANY HISTORY"), heading_offset=1)
    add_chart(
        doc,
        fig_counter,
        "chart_07_manufacturing_capex_moat.png",
        "Eli Lilly Manufacturing CapEx Surge & Normalization Moat (FY2022A–FY2031E)",
        "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Cash Flow model [ASSUMPTION].",
    )

    # 2.2 History & Strategic Transformation
    add_section_heading(doc, "2.2 Company History & Strategic Transformation", level=2)
    render_md_block(doc, extract_md_section(research_text, "## 2. COMPANY HISTORY", "## 3. MANAGEMENT TEAM"), heading_offset=1)

    # 2.3 Management & Governance
    add_section_heading(doc, "2.3 Management Team & Corporate Governance (2026 DEF 14A)", level=2)
    render_md_block(doc, extract_md_section(research_text, "## 3. MANAGEMENT TEAM", "## 4. PRODUCTS, PIPELINE"), heading_offset=1)

    # 2.4 Products, Pipeline & Patent Runway
    add_section_heading(doc, "2.4 Products, Clinical Pipeline & Exclusivity Runway", level=2)
    render_md_block(doc, extract_md_section(research_text, "## 4. PRODUCTS, PIPELINE", "## 5. CUSTOMERS & GO-TO-MARKET"), heading_offset=1)
    add_chart(
        doc,
        fig_counter,
        "chart_03_revenue_by_product_stacked_area.png",
        "Revenue by Product & Therapeutic Area — Stacked Evolution (FY2022A–FY2031E)",
        "Eli Lilly FY2023 & FY2025 Form 10-K Note 2, Q3 2026 Form 10-Q, internal draft Base Case model [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_09_key_products_q3_2026_growth.png",
        "9M 2026 Key Products Commercial Scale & YoY Revenue Momentum",
        "Eli Lilly Q3 2026 Earnings Release & Form 10-Q (filed October 29, 2026).",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_05_tirzepatide_concentration_and_diversification.png",
        "Tirzepatide Concentration vs. Next-Wave & Non-Incretin Diversification (FY2022A–FY2031E)",
        "Eli Lilly FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Base Case Revenue Model [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_06_patent_cliff_runway_timeline.png",
        "Eli Lilly U.S. Patent & Regulatory Exclusivity Runway Timeline by Key Franchise",
        "Eli Lilly FY2025 Form 10-K (pp. 12–13, filed February 12, 2026) and company disclosures.",
    )

    # 2.5 Customers & Go-To-Market
    add_section_heading(doc, "2.5 Customers, Payer Access & Go-to-Market Strategy", level=2)
    render_md_block(doc, extract_md_section(research_text, "## 5. CUSTOMERS & GO-TO-MARKET", "## 6. INDUSTRY OVERVIEW"), heading_offset=1)
    add_chart(
        doc,
        fig_counter,
        "chart_04_revenue_by_geography_stacked_bar.png",
        "Revenue by Geographic Region — International Expansion Mix (FY2022A–FY2031E)",
        "Eli Lilly FY2023 & FY2025 Form 10-K Note 2, Q3 2026 Form 10-Q (9M26 U.S. 62.0%), internal draft Base Case [ASSUMPTION].",
    )

    # 2.6 Industry Overview, Competitive Landscape & TAM
    add_section_heading(doc, "2.6 Industry Overview, Competitive Landscape & Market Opportunity (TAM)", level=2)
    render_md_block(doc, extract_md_section(research_text, "## 6. INDUSTRY OVERVIEW", "## 7. COMPETITIVE LANDSCAPE"), heading_offset=1)
    render_md_block(doc, extract_md_section(research_text, "## 7. COMPETITIVE LANDSCAPE", "## 8. MARKET OPPORTUNITY"), heading_offset=1)
    render_md_block(doc, extract_md_section(research_text, "## 8. MARKET OPPORTUNITY", "## 9. RISK ASSESSMENT"), heading_offset=1)
    add_chart(
        doc,
        fig_counter,
        "chart_08_glp1_tam_and_penetration.png",
        "Global GLP-1 / Obesity TAM Street Forecasts (2030–2035) vs. LLY FY2031E Cardiometabolic Revenue",
        "J.P. Morgan (Feb 2026), Morgan Stanley, IQVIA, Goldman Sachs, and internal draft Base Case model [ASSUMPTION].",
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =======================================================================
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenarios", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance (FY2022A–FY2025A & 9M/Q3 2026A)", level=2)
    add_body_p(
        doc,
        "Between FY2022A and FY2025A, Eli Lilly expanded consolidated revenue **2.28x** from **$28,541M** to **$65,179M** (+31.7% 3Y CAGR), "
        "propelled by the global commercial ramp of Mounjaro ($483M in FY22A → $22,966M in FY25A) and Zepbound ($176M in FY23A → $13,542M in FY25A). "
        "Momentum accelerated into 2026: **9M 2026 revenue reached $67,170M** (+46.4% YoY), already surpassing full-year 2025 sales, with **Q3 2026 revenue "
        "of $24,397M** (+39% YoY; +53% volume, -15% realized price; U.S. $15,136M +34%, ex-U.S. $9,261M +47% including China NRDL volume ramp) and "
        "**LTM Q3 2026 revenue of $86,462M** (Q3 2026 Form 10-Q filed October 29, 2026).",
    )
    add_body_p(
        doc,
        "Favorable incretin product mix drove **+626 bps of GAAP gross margin expansion** from **76.8% (FY22A)** to **83.0% (FY25A)** and **84.2% (FY26E)** `[ASSUMPTION]`. "
        "Simultaneously, R&D and SG&A demonstrated dramatic operating leverage — declining from a combined **47.8% of revenue in FY22A** to **37.5% in FY25A** "
        "and an estimated **31.9% in FY26E**. Consequently, **Core Performance Margin** (Non-GAAP, excluding acquired IPR&D and restructuring/asset impairments) "
        "surged from **29.0% (FY22A)** to **45.6% (FY25A)** and an estimated **52.3% in FY26E** (dead-center inside management's raised 52.0%–52.5% guidance).",
    )

    add_callout_box(
        doc,
        "Explicit GAAP vs. Non-GAAP Reconciliation Policy",
        "Eli Lilly incurs substantial, recurring Acquired In-Process R&D (IPR&D) charges from biotech acquisitions and licensing deals ($909M FY22A, "
        "$3,800M FY23A, $3,280M FY24A, $2,910M FY25A, and $7,541M in 9M 2026A alone; $8,515M FY26E [ASSUMPTION]). While Lilly's headline Non-GAAP EPS "
        "($35.00–$36.00 FY26 guidance; Base $35.02) includes acquired IPR&D per SEC guidance, management's 'Performance Margin' excludes acquired IPR&D and "
        "restructuring. In our model and DCF valuation, we keep BOTH Stock-Based Compensation ($626M FY25A; 0.85% of revenue) AND ongoing acquired IPR&D "
        "($2.8B–$3.3B/yr FY27E–FY31E) as real cash operating expenses inside GAAP EBIT, GAAP EBITDA, and Unlevered Free Cash Flow.",
    )

    # Table: Revenue by Product & Geography (FY2023A–FY2031E; 8 columns for clean fit: 23A, 24A, 25A, 26E, 27E, 28E, 29E, 31E)
    rev_cols = [3, 4, 5, 6, 7, 8, 9, 11]  # C=23A, D=24A, E=25A, F=26E, G=27E, H=28E, I=29E, K=31E
    rev_hdrs = ["Revenue Mix ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY31E"]
    rev_row_defs = [
        (6, "Mounjaro (T2D / ex-US Obesity)"),
        (7, "Zepbound (US/CA/JP Obesity)"),
        (8, "Foundayo (Oral GLP-1)"),
        (9, "Retatrutide (Triple Agonist)"),
        (10, "Jardiance (BI Collab.)"),
        (11, "Trulicity (2027 US LOE)"),
        (12, "Other Cardiometabolic"),
        (13, "Total Cardiometabolic Health"),
        (16, "Total Oncology (Verzenio/Jaypirca)"),
        (19, "Total Immunology (Taltz/Ebglyss)"),
        (20, "Neuroscience (Kisunla/Emgality)"),
        (21, "Other Products"),
        (22, "Consolidated Revenue ($M)"),
        (23, "YoY Revenue Growth (%)"),
        (24, "Tirzepatide % of Revenue"),
        (28, "United States"),
        (29, "Europe"),
        (30, "Japan"),
        (31, "China"),
        (32, "Rest of World"),
    ]
    rev_tbl_rows = []
    for r_idx, lbl in rev_row_defs:
        is_pct = r_idx in (23, 24)
        vals = [fp(ws_rev.cell(r_idx, c).value, 1) if is_pct else fn(ws_rev.cell(r_idx, c).value, 0) for c in rev_cols]
        rev_tbl_rows.append([lbl] + vals)
    add_data_table(
        doc,
        "Table 1 — Revenue Model by Product, Therapeutic Area & Geography (FY2023A–FY2031E, $M)",
        rev_hdrs,
        rev_tbl_rows,
        "Eli Lilly FY2023 & FY2025 Form 10-K Note 2, Q3 2026 Form 10-Q, internal draft Revenue Model tab [ASSUMPTION]. Product vs. Geography reconciliation check = $0 every period.",
        col_widths=[1.96, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
        bold_rows={7, 12, 13},
        highlight_rows={12},
        font_size=7.4,
    )

    add_section_heading(doc, "3.2 Key Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    proj_bullets = [
        "**Product & Pricing Trajectory:** We model FY2026E revenue of **$91,560M** (+40.5% YoY; Mounjaro $40.19B, Zepbound $19.64B, Foundayo $600M), tapering to **+18.5% in FY27E ($108.49B)** and **+7.5% by FY31E ($164.66B; 12.5% 5Y CAGR)**. Net price erosion of -10% to -15% annually in global incretins is offset by sustained volume growth, international expansion (ex-U.S. share rises from 33.3% in FY25A to 43.0% by FY31E), Foundayo ramping to **$15.50B**, and retatrutide launching in FY28E to reach **$14.50B by FY31E**. Legacy LOEs are modeled explicitly: Trulicity declines from $4.28B (FY25A) to $0.63B (FY31E) post-2027 LOE and 2028 IRA price cut; Jardiance declines post-2028 LOE; Taltz declines post-2030 LOE.",
        "**Gross Margin & OpEx Operating Leverage:** GAAP Gross Margin expands from **83.0% (FY25A)** to **85.0% peak (FY28E–FY29E)** as greenfield peptide plants reach high utilization, then moderates modestly to **84.5% (FY31E)** on sustained GLP-1 price concessions. R&D scales from $13.34B (20.5% of sales in FY25A) to **$26.35B (16.0% in FY31E)**, while SG&A leverages from 17.0% to **12.5%**. Ongoing acquired IPR&D normalizes from $8.52B (FY26E) to **2.0%–2.6% of revenue ($2.82B–$3.29B/yr)**. GAAP EBIT margin expands from **40.4% (FY25A)** to **53.7% (FY31E)**; Core Performance Margin reaches **56.0%**.",
        "**CapEx Normalization, Working Capital & Capital Allocation:** Annual CapEx peaks at **$11.54B (12.6% of sales, FY26E)** and **$12.15B (11.2%, FY27E)** to complete the 10-site U.S. manufacturing buildout before stepping down to **5.0% of revenue ($8.23B) by FY31E**. Working capital intensity (DSO ~72 days, DIO ~315 days, DPO ~180 days) moderates as incremental revenue growth normalizes, lifting **Levered FCF from $8.97B (FY25A) to $67.17B (FY31E; 40.8% margin)**. We model annual share repurchases stepping up from $5.5B (FY26E) to $18.0B/yr by FY30E–FY31E alongside 8%–15% annual dividend growth, while gross debt declines from $49.85B (FY26E) to **$37.00B (FY31E)** and ending cash builds to **$127.55B** ($90.55B net cash).",
    ]
    for ptxt in proj_bullets:
        add_bullet_p(doc, ptxt, bullet_char="• ")

    add_chart(
        doc,
        fig_counter,
        "chart_10_gross_margin_evolution.png",
        "GAAP Gross Profit ($B) & Gross Margin Evolution (FY2022A–FY2031E)",
        "Eli Lilly FY2023 & FY2025 Form 10-K, internal draft Income Statement model [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_11_ebit_ebitda_margins.png",
        "GAAP EBIT, GAAP EBITDA & Core Performance Margin Expansion (FY2022A–FY2031E)",
        "Eli Lilly SEC filings & internal draft Income Statement model (GAAP vs. Non-GAAP explicitly separated) [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_13_opex_leverage_profile.png",
        "Operating Expense Leverage (R&D, SG&A) & Acquired IPR&D Normalization (% of Revenue)",
        "Eli Lilly SEC filings & internal draft Income Statement model [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_14_eps_gaap_vs_nongaap.png",
        "GAAP vs. Non-GAAP Diluted EPS & Annual Dividend per Share Trajectory (FY2022A–FY2031E)",
        "Eli Lilly SEC filings, Q3 2026 Guidance ($35–$36 Non-GAAP EPS), internal draft Base Case model [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_12_fcf_and_conversion.png",
        "Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow Inflection (FY2022A–FY2031E)",
        "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Cash Flow Statement [ASSUMPTION].",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_15_balance_sheet_leverage_cash.png",
        "Gross Debt, Cash Balance & Net Debt / (Net Cash) Deleveraging Trajectory (FY2022A–FY2031E)",
        "Eli Lilly SEC filings (Q3 2026A $49.5B Gross Debt, $4.9B Cash) & internal draft Balance Sheet [ASSUMPTION].",
    )

    add_section_heading(doc, "3.3 Scenario Analysis — Bear / Base / Bull Framework [ASSUMPTION]", level=2)
    add_body_p(
        doc,
        "Because Lilly's valuation is highly sensitive to long-term GLP-1 net pricing, oral adoption velocity, and retatrutide commercialization, "
        "we embed a single dynamic Case selector (`Scenarios!C5`: `1 = Bear`, `2 = Base`, `3 = Bull`) that flows live through the Revenue Model, "
        "3-Statement Model, and DCF tab. Across all three scenarios, the Balance Sheet balances (`Assets - (L+E) = $0.00`) in every historical and projected period.",
    )
    scen_rows = []
    for r_idx in (25, 26, 27, 28):
        scen_rows.append([
            str(ws_val.cell(r_idx, 1).value),
            fp(ws_val.cell(r_idx, 2).value, 0),
            fp(ws_val.cell(r_idx, 3).value, 1),
            fp(ws_val.cell(r_idx, 4).value, 1),
            fm(ws_val.cell(r_idx, 5).value, 2),
            fm(ws_val.cell(r_idx, 6).value, 2),
            f"{(ws_val.cell(r_idx, 6).value / cur_px - 1)*100:+.1f}%",
        ])
    add_data_table(
        doc,
        "Table 2 — Bear / Base / Bull Scenario Matrix & Probability-Weighted Expected Value",
        ["Scenario", "Prob.", "FY26E–31E Rev CAGR", "FY31E GAAP EBITDA Mgn", "Perp. DCF ($/sh)", "Blended PT ($/sh)", "Implied Return"],
        scen_rows,
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]. Implied return vs. $1,392.38 close (Nov 27, 2026).",
        col_widths=[1.80, 0.55, 0.95, 1.00, 0.90, 0.95, 0.85],
        bold_rows={1, 3},
        highlight_rows={3},
        font_size=7.8,
    )
    add_chart(
        doc,
        fig_counter,
        "chart_16_bear_base_bull_scenarios.png",
        "Bear / Base / Bull Scenario Comparison — FY2031E Revenue & Blended Implied Target Prices",
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =======================================================================
    add_section_heading(doc, "4. Valuation Analysis", level=1)

    add_section_heading(doc, "4.1 Weighted Average Cost of Capital (WACC = 7.78%)", level=2)
    add_body_p(
        doc,
        "We derive Eli Lilly's WACC of **7.78%** using strict **gross-capitalization weights** (`E + D + P = $1,292,968M`), never subtracting cash "
        "or double-counting ASC 842 operating lease liabilities. Using the November 27, 2026 10-Year US Treasury yield (**4.92%** per FRED/YCharts), "
        "a Blume-adjusted equity beta of **0.60** (reverted from Lilly's 5-year raw beta of 0.39 to reflect long-term systematic risk), and an "
        "institutional 5.00% U.S. equity risk premium yields a **7.92% Cost of Equity**. Following Moody's **November 2026 credit rating upgrade to Aa2 (Stable)**, "
        "pre-tax cost of debt is **5.45%** (4.31% after-tax at the 21.0% federal statutory marginal rate).",
    )
    wacc_rows = []
    for r_idx in (6, 7, 8, 9, 13, 14, 15, 20, 21, 23, 24, 25, 30):
        lbl = str(ws_wacc.cell(r_idx, 1).value)
        sym = str(ws_wacc.cell(r_idx, 2).value or "")
        val = ws_wacc.cell(r_idx, 3).value
        src = str(ws_wacc.cell(r_idx, 4).value or "")
        if r_idx in (20, 21, 23):
            vstr = fm(val, 0)
        elif r_idx == 7:
            vstr = f"{val:.2f}"
        else:
            vstr = fp(val, 2)
        wacc_rows.append([lbl, sym, vstr, src])
    add_data_table(
        doc,
        "Table 3 — Gross-Capitalization WACC Build (WACC Tab)",
        ["WACC Component", "Symbol", "Value", "Source / Methodology"],
        wacc_rows,
        "FRED/YCharts (Nov 27, 2026), StockAnalysis 5Y beta, Moody's Aa2 rating (Nov 2026), Q3 2026 Form 10-Q, internal WACC tab.",
        col_widths=[2.45, 0.55, 0.90, 3.10],
        bold_rows={3, 6, 9, 12},
        highlight_rows={12},
        font_size=7.6,
        left_align_cols={0, 1, 3},
    )

    add_section_heading(doc, "4.2 Discounted Cash Flow (DCF) Analysis & Sensitivity", level=2)
    add_body_p(
        doc,
        "Our 5-year DCF projects explicit **Unlevered Free Cash Flows (FY2027E–FY2031E)** directly from the Base Case operating model, "
        "treating both **Stock-Based Compensation** and **Acquired IPR&D** as real operating expenses and applying a **mid-year discounting convention (`t - 0.5`)** "
        "to explicit cash flows (`Σ PV UFCF = $214,771M`). For our primary **Perpetuity Growth Method (`g = 3.00%`)**, terminal value is discounted at "
        "mid-year `N - 0.5 = 4.5` (`PV TV = $1,042,662M`), yielding an **Enterprise Value of $1,257,433M**, **Implied Equity Value of $1,216,828M** "
        "(subtracting $49,503M gross debt and adding $4,885M cash plus $4,013M noncurrent equity/marketable investments per Q3 2026 10-Q), and an "
        "**implied share price of $1,362.55 (-2.1% vs. current price)** across **893.05M TSM diluted shares** (890.75M economic basic + 2.30M RSUs; "
        "50.00M Employee Benefit Trust shares excluded per FY2025 10-K Note 13).",
    )
    add_body_p(
        doc,
        "**Terminal Value Concentration Disclosure & Exit Multiple Cross-Check:** Terminal value represents **82.9%** of Perpetuity Enterprise Value — "
        "above the 50%–70% mature-company heuristic because Lilly is executing peak manufacturing CapEx ($12.2B in FY27E) during the early explicit period "
        "while scaling multi-decade incretin cash flows (implying a conservative **16.2x** end-of-year FY31E GAAP EBITDA exit multiple). We explicitly disclose "
        "this concentration rather than tuning WACC or `g` to clear diagnostics. Cross-checking via our **Exit Multiple Method** (applying **20.0x** to "
        "FY31E GAAP EBITDA of $93,527M and discounting strictly end-of-year by `(1 + WACC)^5.0`) yields **$1,635.05 (+17.4%)**.",
    )

    # DCF Bridge Table
    dcf_bridge_rows = [
        ["Sum of PV of Explicit 5Y UFCFs (FY27E–FY31E, Mid-Year t - 0.5)", fm(ws_dcf["C54"].value, 0), "17.1% of Perp. EV; FY27E $34.2B → FY31E $67.8B UFCF"],
        ["PV of Terminal Value — Perpetuity Growth (g = 3.00%, t = 4.5)", fm(ws_dcf["C55"].value, 0), "82.9% of Perp. EV (high-growth reinvestment profile)"],
        ["Implied Enterprise Value (Perpetuity Growth Method)", fm(ws_dcf["C56"].value, 0), "Implies 21.7x FY27E GAAP EBITDA & 16.2x FY31E Exit"],
        ["Less: Total Gross Debt (Q3 2026A; excludes ASC 842 op leases)", fm(-ws_dcf["C57"].value, 0), "Q3 2026 Form 10-Q ($2,517M ST + $46,986M LT)"],
        ["Less: Preferred Stock & Non-Controlling Interest", "$0", "None outstanding per Q3 2026 Form 10-Q"],
        ["Plus: Cash & Cash Equivalents (Q3 2026A)", fm(ws_dcf["C60"].value, 0), "Q3 2026 Form 10-Q Balance Sheet"],
        ["Plus: Noncurrent Equity & Marketable Investments (Q3 2026A)", fm(ws_dcf["C61"].value, 0), "$3,574M equity/equity-method + $439M AFS debt"],
        ["Implied Equity Value (Perpetuity Growth Method)", fm(ws_dcf["C62"].value, 0), "Complete Enterprise-to-Equity Bridge"],
        ["Fully Diluted Shares Outstanding (TSM, Millions)", f"{ws_dcf['C63'].value:.2f}M", "890.75M basic economic + 2.30M RSUs (0 options)"],
        ["Implied Share Price — Perpetuity Growth DCF (45% Weight)", fm(perp_px, 2), f"{(perp_px/cur_px - 1)*100:+.1f}% vs. $1,392.38 (Range: $1,178–$1,615)"],
        ["Implied Share Price — Exit Multiple DCF (20.0x FY31E, 25% Weight)", fm(exit_px, 2), f"{(exit_px/cur_px - 1)*100:+.1f}% vs. $1,392.38 (Strict t = 5.0 discounting)"],
    ]
    add_data_table(
        doc,
        "Table 4 — Base Case DCF Enterprise-to-Equity Valuation Bridge (DCF Tab)",
        ["DCF Bridge Line Item ($M, except per-share)", "Base Case", "Methodology / Primary Source"],
        dcf_bridge_rows,
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (DCF tab); Q3 2026 Form 10-Q (filed Oct 29, 2026).",
        col_widths=[3.10, 1.05, 2.85],
        bold_rows={2, 7, 9, 10},
        highlight_rows={9, 10},
        font_size=7.8,
        left_align_cols={0, 2},
    )

    # 5x5 DCF Sensitivity Matrix Table (read live from DCF!B83:G88)
    s_hdrs = ["WACC \\ Terminal g"] + [fp(ws_dcf.cell(83, c).value, 2) for c in range(3, 8)]
    s_rows = []
    for r_idx in range(84, 89):
        w_lbl = fp(ws_dcf.cell(r_idx, 2).value, 2) + (" (Base)" if r_idx == 86 else "")
        s_rows.append([w_lbl] + [fm(ws_dcf.cell(r_idx, c).value, 2) for c in range(3, 8)])
    add_data_table(
        doc,
        "Table 5 — Live 5×5 Perpetuity DCF Sensitivity Matrix (WACC × Terminal Growth g, $/share)",
        s_hdrs,
        s_rows,
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (DCF!B83:G88 live SUMPRODUCT grid). Center cell = $1,362.55 (WACC 7.78%, g 3.00%).",
        col_widths=[1.50, 1.10, 1.10, 1.10, 1.10, 1.10],
        bold_rows={2},
        highlight_rows={2},
        font_size=8.0,
    )
    add_chart(
        doc,
        fig_counter,
        "chart_28_dcf_sensitivity_heatmap.png",
        "DCF 5×5 Sensitivity Heatmap — Implied Share Price Across WACC & Terminal Growth (g)",
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (DCF!B83:G88). Green > $1,392.38; Red < $1,392.38.",
    )

    add_section_heading(doc, "4.3 Comparable Companies Analysis (8 Large-Cap Biopharma Peers)", level=2)
    add_body_p(
        doc,
        "We benchmark Eli Lilly against **8 global large-cap biopharmaceutical peers** (**NVO, JNJ, ABBV, MRK, NVS, AZN, AMGN, VRTX**; S&P Global Market "
        "Intelligence via StockAnalysis as of November 25–27, 2026). Lilly commands a substantial trading premium — **28.4x FY2027E Non-GAAP P/E** and "
        "**27.6x LTM EV/EBITDA** (21.0x FY2027E Core EV/EBITDA) vs. peer medians of **17.8x Forward P/E** and **15.6x LTM EV/EBITDA**. That premium is "
        "fundamentally warranted by Lilly's **14.9% 3-year consensus revenue CAGR** (2.4x the 6.2% peer median), **53.8% LTM Core EBITDA margin** (+1,090 bps "
        "above the 42.9% median), and **49.7% ROIC** (2.4x the 21.0% median). Applying growth-adjusted target multiples of **22.5x FY2027E Core EBITDA** "
        "($61,189M) and **29.0x FY2027E Non-GAAP EPS** ($49.03) yields **$1,496.17** and **$1,421.99**, respectively.",
    )

    # Full Comps Table (8 peers + mandatory Max/75th/Median/25th/Min + LLY Subject Row)
    c_hdrs = ["Company", "Ticker", "Mkt Cap ($B)", "EV ($B)", "LTM Rev ($B)", "EBITDA Mgn", "3Y Rev CAGR", "ROIC", "LTM EV/Rev", "LTM EV/EBITDA", "Fwd P/E"]
    c_rows = []
    for r_idx in list(range(6, 14)) + [15, 16, 17, 18, 19, 21]:
        name = str(ws_comps.cell(r_idx, 1).value)
        if "Eli Lilly" in name:
            name = "Eli Lilly (Subject)"
        elif "Peer Group — " in name:
            name = name.replace("Peer Group — ", "Peer ")
        c_rows.append([
            name,
            str(ws_comps.cell(r_idx, 2).value or "-"),
            fm(ws_comps.cell(r_idx, 4).value, 1),
            fm(ws_comps.cell(r_idx, 6).value, 1),
            fm(ws_comps.cell(r_idx, 7).value, 1),
            fp(ws_comps.cell(r_idx, 9).value, 1),
            fp(ws_comps.cell(r_idx, 10).value, 1),
            fp(ws_comps.cell(r_idx, 11).value, 1),
            fx(ws_comps.cell(r_idx, 12).value, 1),
            fx(ws_comps.cell(r_idx, 13).value, 1),
            fx(ws_comps.cell(r_idx, 14).value, 1),
        ])
    add_data_table(
        doc,
        "Table 6 — Large-Cap Biopharma Comparable Companies & Statistical Summary (Nov 2026)",
        c_hdrs,
        c_rows,
        "S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026); LLY subject row uses Q3 2026 LTM Core EBITDA ($46.5B) & FY27E Non-GAAP EPS ($49.03).",
        col_widths=[1.46, 0.48, 0.62, 0.62, 0.58, 0.56, 0.56, 0.48, 0.54, 0.58, 0.52],
        bold_rows={8, 9, 10, 11, 12, 13},
        highlight_rows={10, 13},
        font_size=7.0,
    )
    add_chart(
        doc,
        fig_counter,
        "chart_20_peer_ev_ebitda_vs_growth.png",
        "Large-Cap Biopharma Relative Valuation — LTM EV/EBITDA vs. 3-Year Revenue CAGR",
        "S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026); Comparable Companies tab.",
    )
    add_chart(
        doc,
        fig_counter,
        "chart_21_peer_valuation_multiples.png",
        "Peer Trading Multiples Comparison — Forward P/E & LTM EV/EBITDA (Nov 2026)",
        "S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026); Comparable Companies tab.",
    )

    add_section_heading(doc, "4.4 Multi-Methodology Valuation Summary, Price Target & Catalysts", level=2)
    vs_rows = []
    for r_idx in range(6, 13):
        vs_rows.append([
            str(ws_val.cell(r_idx, 1).value),
            fm(ws_val.cell(r_idx, 2).value, 2),
            fm(ws_val.cell(r_idx, 3).value, 2),
            fm(ws_val.cell(r_idx, 4).value, 2),
            fp(ws_val.cell(r_idx, 5).value, 0),
            fm(ws_val.cell(r_idx, 6).value, 2),
            f"{ws_val.cell(r_idx, 7).value * 100:+.1f}%",
        ])
    add_data_table(
        doc,
        "Table 7 — Multi-Methodology Valuation Reconciliation & Blended 12-Month Target Price",
        ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Wtd Base", "Implied Return"],
        vs_rows,
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (Valuation Summary tab). Blended Base $1,459.64 rounds to $1,460.00 (+4.9% price / +5.4% TSR → HOLD).",
        col_widths=[2.50, 0.78, 0.78, 0.78, 0.56, 0.78, 0.82],
        bold_rows={6},
        highlight_rows={6},
        font_size=7.6,
    )
    add_chart(
        doc,
        fig_counter,
        "chart_32_valuation_football_field.png",
        "Eli Lilly (NYSE: LLY) — Valuation Football Field Summary ($/share)",
        "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (Valuation Summary tab), S&P Global, Macrotrends as of Nov 27, 2026.",
    )

    # Catalysts & Risks to Target Price from Valuation Analysis
    cat_md = extract_md_section(valuation_text, "## 5. KEY CATALYSTS & RISKS TO TARGET PRICE")
    render_md_block(doc, cat_md, heading_offset=1)

    doc.add_page_break()

    # =======================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (10-YEAR EXTRACTS)
    # =======================================================================
    add_section_heading(doc, "Appendix A: Extended Financial Model Tables (FY2022A–FY2031E)", level=1)
    add_body_p(
        doc,
        "All tables below are extracted programmatically from the LibreOffice-recalculated, QA-audited Excel workbook "
        "`LLY_Financial_Model_2026-11-28.xlsx` (Base Case `Case = 2`; `recalc_xlsx.py` exit 0, 1,538 formulas, 0 errors; `validate_dcf.py` PASS).",
    )

    # A.1 Full 10-Year Income Statement (FY22A–FY31E)
    is_cols = list(range(2, 12))  # B..K
    is_hdrs = ["Income Statement ($M)", "'22A", "'23A", "'24A", "'25A", "'26E", "'27E", "'28E", "'29E", "'30E", "'31E"]
    is_defs = [
        (6, "Consolidated Revenue", False),
        (7, "  YoY Growth (%)", True),
        (8, "Cost of Sales", False),
        (9, "GAAP Gross Profit", False),
        (10, "  GAAP Gross Margin (%)", True),
        (11, "R&D Expense", False),
        (13, "SG&A Expense", False),
        (15, "Acquired IPR&D", False),
        (16, "Asset Impair. / Restruct.", False),
        (18, "GAAP EBIT", False),
        (19, "  GAAP EBIT Margin (%)", True),
        (22, "Pre-Tax Income (EBT)", False),
        (23, "Income Tax Expense", False),
        (25, "GAAP Net Income", False),
        (30, "GAAP Diluted EPS ($)", "eps"),
        (36, "GAAP EBITDA", False),
        (38, "Core Operating Income", False),
        (39, "  Core Perf. Margin (%)", True),
        (40, "Core EBITDA", False),
        (44, "Non-GAAP Diluted EPS ($)", "eps"),
        (31, "Dividends / Share ($)", "eps"),
    ]
    is_rows = []
    for r_idx, lbl, mode in is_defs:
        vals = []
        for c in is_cols:
            v = ws_is.cell(r_idx, c).value
            if mode is True:
                vals.append(fp(v, 1))
            elif mode == "eps":
                vals.append(fm(v, 2))
            else:
                vals.append(fn(v, 0))
        is_rows.append([lbl] + vals)
    add_data_table(
        doc,
        "Table A1 — Consolidated Income Statement & GAAP / Non-GAAP Reconciliation (FY2022A–FY2031E, $M)",
        is_hdrs,
        is_rows,
        "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Income Statement tab [ASSUMPTION].",
        col_widths=[1.60] + [0.54] * 10,
        bold_rows={0, 3, 9, 13, 14, 15, 16, 18, 19},
        highlight_rows={0, 13, 19},
        font_size=6.8,
    )

    # A.2 Full 10-Year Cash Flow Statement
    cf_defs = [
        (6, "GAAP Net Income", False),
        (7, "Depreciation & Amortization", False),
        (8, "Stock-Based Compensation", False),
        (9, "Deferred Taxes & Other Tax", False),
        (10, "Working Capital Changes", False),
        (12, "Cash Flow from Operations (CFO)", False),
        (14, "Capital Expenditures (CapEx)", False),
        (15, "Acquisitions & Intangibles", False),
        (17, "Cash Flow from Investing (CFI)", False),
        (19, "Debt Issuance", False),
        (20, "Debt Repayments", False),
        (21, "Share Repurchases", False),
        (22, "Dividends Paid", False),
        (24, "Cash Flow from Financing (CFF)", False),
        (28, "Ending Cash & Equivalents", False),
        (30, "Levered Free Cash Flow (FCF)", False),
        (31, "  Levered FCF Margin (%)", True),
    ]
    cf_rows = []
    for r_idx, lbl, is_pct in cf_defs:
        vals = [fp(ws_cf.cell(r_idx, c).value, 1) if is_pct else fn(ws_cf.cell(r_idx, c).value, 0) for c in is_cols]
        cf_rows.append([lbl] + vals)
    add_data_table(
        doc,
        "Table A2 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2022A–FY2031E, $M)",
        ["Cash Flow Statement ($M)"] + is_hdrs[1:],
        cf_rows,
        "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Cash Flow Statement tab [ASSUMPTION].",
        col_widths=[1.60] + [0.54] * 10,
        bold_rows={5, 8, 13, 14, 15},
        highlight_rows={5, 15},
        font_size=6.8,
    )

    # A.3 Balance Sheet Summary (Selected 10 Columns incl. Q3 2026A)
    # BS columns: 2=22A, 3=23A, 4=24A, 5=25A, 6=Q3'26A, 7=26E, 8=27E, 9=28E, 10=29E, 11=30E, 12=31E
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    bs_hdrs = ["Balance Sheet ($M)", "'23A", "'24A", "'25A", "Q3'26A", "'26E", "'27E", "'28E", "'29E", "'30E", "'31E"]
    # Find row numbers dynamically from Balance Sheet labels
    bs_map = {}
    for r_idx in range(1, ws_bs.max_row + 1):
        val = str(ws_bs.cell(r_idx, 1).value or "").strip()
        if val:
            bs_map[val] = r_idx

    def find_bs_row(prefix: str) -> int:
        for k, v in bs_map.items():
            if k.lower().startswith(prefix.lower()):
                return v
        raise KeyError(f"BS row not found: {prefix}")

    bs_defs = [
        (find_bs_row("Cash and Cash Equivalents"), "Cash & Equivalents"),
        (find_bs_row("Accounts Receivable"), "Accounts Receivable, Net"),
        (find_bs_row("Inventories"), "Inventories"),
        (find_bs_row("Total Current Assets"), "Total Current Assets"),
        (find_bs_row("Noncurrent Investments"), "Noncurrent Investments"),
        (find_bs_row("Property and Equipment"), "Property & Equipment, Net"),
        (find_bs_row("Total Assets"), "Total Assets"),
        (find_bs_row("Total Current Liabilities"), "Total Current Liabilities"),
        (find_bs_row("Long-Term Debt"), "Long-Term Debt"),
        (find_bs_row("Total Liabilities"), "Total Liabilities"),
        (find_bs_row("Total Shareholders"), "Total Shareholders' Equity"),
        (find_bs_row("Balance Check"), "Balance Check (A - L - E)"),
        (find_bs_row("Total Gross Debt"), "Memo: Total Gross Debt"),
        (find_bs_row("Net Debt"), "Memo: Net Debt / (Cash)"),
    ]
    bs_rows = []
    for r_idx, lbl in bs_defs:
        vals = [fn(ws_bs.cell(r_idx, c).value, 0) for c in bs_cols]
        bs_rows.append([lbl] + vals)
    add_data_table(
        doc,
        "Table A3 — Consolidated Balance Sheet & Leverage Profile (FY2023A–Q3 2026A–FY2031E, $M)",
        bs_hdrs,
        bs_rows,
        "Eli Lilly FY2025 Form 10-K, Q3 2026 Form 10-Q (as of Sep 30, 2026), internal draft Balance Sheet tab [ASSUMPTION]. Balance Check = $0 every period.",
        col_widths=[1.60] + [0.54] * 10,
        bold_rows={3, 6, 9, 10, 11, 12, 13},
        highlight_rows={6, 10, 11},
        font_size=6.8,
    )

    doc.add_page_break()

    # =======================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =======================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    add_body_p(
        doc,
        "Every historical financial figure, clinical readout, regulatory date, and market multiple cited in this draft report is verified directly "
        "from the primary public filings and dated data feeds listed below. Public URLs are formatted as clickable external hyperlinks.",
    )

    sources_grouped = [
        ("SEC Filings (Primary Sources — SEC EDGAR, CIK 0000059478)", [
            ("Eli Lilly and Company FY2025 Form 10-K (filed February 12, 2026)", "https://www.sec.gov/Archives/edgar/data/59478/000005947826000013/lly-20251231.htm"),
            ("Eli Lilly and Company Q3 2026 Form 10-Q (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/59478/000005947826000108/lly-20260930.htm"),
            ("Eli Lilly and Company 2026 Definitive Proxy Statement — DEF 14A (filed March 20, 2026)", "https://www.sec.gov/Archives/edgar/data/59478/000005947826000029/lly-20260317.htm"),
            ("Eli Lilly and Company FY2023 Form 10-K (filed February 21, 2024)", "https://www.sec.gov/Archives/edgar/data/59478/000005947824000065/lly-20231231.htm"),
            ("SEC EDGAR XBRL CompanyFacts API — CIK 0000059478 (accessed November 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000059478.json"),
        ]),
        ("Company Investor Relations & Press Releases", [
            ("Q3 2026 Financial Results & Raised Full-Year 2026 Guidance (October 29, 2026)", "https://investor.lilly.com/news-releases/news-release-details/lilly-reports-third-quarter-2026-financial-results-raises-full"),
            ("Q4 2025 Financial Results & Initial 2026 Guidance (February 4, 2026)", "https://lilly.gcs-web.com/news-releases/news-release-details/lilly-reports-fourth-quarter-2025-financial-results-and-provides"),
            ("FDA Approval of Foundayo (orforglipron) Oral GLP-1 Pill (April 1, 2026)", "https://investor.lilly.com/news-releases/news-release-details/fda-approves-lillys-foundayotm-orforglipron-only-glp-1-pill"),
            ("Retatrutide Phase 3 TRIUMPH-1/-2/-3 & Head-to-Head Clinical Readouts (May–Sep 2026)", "https://investor.lilly.com/news-releases/news-release-details/lillys-triple-agonist-retatrutide-delivered-substantial-weight"),
            ("U.S. Manufacturing Expansion Announcements ($55B+ Commitment, 2025–2026)", "https://investor.lilly.com/news-releases/news-release-details/lilly-build-6-billion-facility-manufacture-active-pharmaceutical"),
        ]),
        ("Market Data, Regulatory & Industry Research", [
            ("S&P Global Market Intelligence via StockAnalysis — LLY & 8-Peer Valuation Statistics (Nov 25–27, 2026; full institutional feed subscription required)", "https://stockanalysis.com/stocks/lly/statistics/"),
            ("Macrotrends Historical NYSE Closing Prices — LLY & S&P 500 (through November 27, 2026)", "https://www.macrotrends.net/stocks/charts/LLY/eli-lilly/stock-price-history"),
            ("Federal Reserve Economic Data (FRED) — 10-Year US Treasury Yield DGS10 (4.92%, Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
            ("J.P. Morgan Global Research — Global Obesity & Incretin Market Outlook (February 27, 2026)", "https://www.jpmorgan.com/insights/global-research/current-events/obesity-drugs"),
            ("CMS 2028 Medicare Drug Price Negotiation Announcement (Trulicity) — FiercePharma (November 24, 2026)", "https://www.fiercepharma.com/pharma/medicare-projects-92b-drug-cost-savings-latest-round-price-negotiations"),
            ("Global Location Strategies — Life Science Manufacturing Investment Analysis (November 11, 2026)", "https://globallocationstrategies.com/insights/the-next-wave-of-life-science-manufacturing-investment/"),
        ]),
    ]

    for grp_title, items in sources_grouped:
        add_section_heading(doc, grp_title, level=2)
        for label, url in items:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.20)
            p.paragraph_format.first_line_indent = Inches(-0.12)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2.5)
            rb = p.add_run("• ")
            rb.font.name = "Calibri"
            rb.font.size = Pt(9.0)
            rb.font.bold = True
            rb.font.color.rgb = RGB_NAVY
            add_hyperlink(p, label, url, font_size=9.0)

    # =======================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =======================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)

    add_callout_box(
        doc,
        "DRAFT STATUS NOTICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has NOT "
        "been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, "
        "published to clients, or relied upon for trading or portfolio execution prior to complete human verification and supervisory sign-off.",
        fill_hex=HEX_RED_BG,
        border_hex=HEX_RED,
    )

    disc_items = [
        "**Not Investment Advice / No Offer or Solicitation:** This internal draft is prepared strictly for analytical review and informational discussion. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, derivative, or financial instrument.",
        "**Data Sources, Forward Assumptions & Unverified Figures:** Historical financial figures are extracted from primary SEC filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, FY2023 Form 10-K) and dated market data sources cited in Appendix B. All forward projections (FY2026E–FY2031E), scenario cases (Bear/Base/Bull), WACC inputs, and target multiples represent illustrative analyst draft assumptions explicitly tagged [ASSUMPTION] and are subject to substantial clinical, regulatory, commercial, and macroeconomic uncertainty. Any figure that could not be verified from a primary source is explicitly marked [UNSOURCED].",
        "**GAAP vs. Non-GAAP Accounting Policy:** GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout this report and its accompanying Excel model (LLY_Financial_Model_2026-11-28.xlsx). Notably, Lilly's Core Performance Margin excludes acquired IPR&D and asset impairments/restructuring, whereas our DCF Unlevered Free Cash Flow conservatively treats both Stock-Based Compensation and ongoing acquired IPR&D as real cash expenses.",
        "**Standardized Rating Definitions:** Ratings reflect expected 12-month price return relative to the current share price as of the report date: **Buy** (≥ +15.0% expected return), **Hold** (-10.0% to +15.0% expected return), and **Sell** (≤ -10.0% expected return).",
    ]
    for dtxt in disc_items:
        add_bullet_p(doc, dtxt, bullet_char="■ ")

    # Mandatory Analyst Review Sign-Off Table
    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Review"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending Sign-Off"],
        ["Draft Preparation Date", "November 28, 2026", "Internal Draft v1.0"],
        ["Linked Audited Model", "LLY_Financial_Model_2026-11-28.xlsx", "recalc_xlsx PASS | validate_dcf PASS"],
    ]
    add_data_table(
        doc,
        "Internal Analyst Review & Sign-Off Block",
        ["Role / Field", "Identifier / Placeholder", "Verification Status"],
        signoff_rows,
        "Mandatory compliance sign-off block per Equity Research Integrity Guardrails.",
        col_widths=[2.20, 2.80, 2.00],
        bold_rows={0, 1},
        font_size=8.2,
        left_align_cols={0, 1, 2},
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Saved DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) | Embedded Figures: {fig_counter.n - 1}")


if __name__ == "__main__":
    main()

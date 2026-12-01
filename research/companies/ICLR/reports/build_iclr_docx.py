#!/usr/bin/env python3
"""
Assemble the institutional Initiating Coverage DOCX report for ICON plc (NASDAQ: ICLR).
Canonical output: research/companies/ICLR/reports/ICLR_Initiation_Report_2026-11-30.docx

Reads:
  - Task 1 prose: research/companies/ICLR/reports/ICLR_Research_Document_2026-11-30.md
  - Task 2/3 cached Excel model: research/companies/ICLR/models/ICLR_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 3 valuation narrative: research/companies/ICLR/reports/ICLR_Valuation_Analysis_2026-11-30.md
  - Task 4 300 DPI PNG charts: research/companies/ICLR/reports/charts/*.png
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
BASE_DIR = REPO_ROOT / "research/companies/ICLR"
MODEL_PATH = BASE_DIR / "models/ICLR_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = BASE_DIR / "reports/ICLR_Research_Document_2026-11-30.md"
TASK3_PATH = BASE_DIR / "reports/ICLR_Valuation_Analysis_2026-11-30.md"
CHART_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/ICLR_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
COL_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
HIGH_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_bg(cell, hex_color: str) -> None:
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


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


def prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(color)
    r_pr.append(underline)
    r_pr.append(sz)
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


def clean_inline_md(text: str) -> list[tuple[str, bool, bool]]:
    """Parse inline **bold**, *italic*, and `code` cleanly into (segment, bold, italic) tuples with zero raw tokens left."""
    # Remove backticks around inline metrics/tickers cleanly
    text = text.replace("`", "")
    # Split on **...** first
    parts: list[tuple[str, bool, bool]] = []
    tokens = re.split(r"(\*\*[^*]+\*\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            parts.append((tok[2:-2], True, False))
        else:
            # Handle *italic*
            sub_toks = re.split(r"(\*[^*]+\*)", tok)
            for st in sub_toks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    parts.append((st[1:-1], False, True))
                else:
                    parts.append((st.replace("*", ""), False, False))
    return parts


def add_rich_paragraph(doc: Document, text: str, *, size: float = 9.5, space_after: float = 4.5, bold_prefix: str = "", bullet_char: str = "", italic_all: bool = False) -> docx.text.paragraph.Paragraph:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bullet_char:
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        rb = p.add_run(f"{bullet_char} ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.font.bold = True
        rb.font.color.rgb = NAVY_RGB
    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.font.name = "Calibri"
        rp.font.size = Pt(size)
        rp.font.bold = True
        rp.font.color.rgb = DARK_RGB
    for seg, b, it in clean_inline_md(text):
        r = p.add_run(seg)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.bold = b
        r.font.italic = it or italic_all
        r.font.color.rgb = GRAY_RGB if italic_all else DARK_RGB
    return p


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    if level == 1:
        p = doc.add_paragraph()
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p = doc.add_paragraph()
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p = doc.add_paragraph()
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    highlight_rows: set[int] | None = None,
    subtotal_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str = "",
    source: str = "",
) -> None:
    highlight_rows = highlight_rows or set()
    subtotal_rows = subtotal_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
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
    for c_idx, h in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for r_idx, row_data in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        prevent_row_split(row)
        is_hi = r_idx in highlight_rows
        is_sub = r_idx in subtotal_rows
        bg = HIGH_HEX if is_hi else (COL_HEX if is_sub else (LIGHT_HEX if r_idx % 2 == 1 else "FFFFFF"))
        for c_idx, val in enumerate(row_data):
            cell = row.cells[c_idx]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or is_sub or (c_idx == 0 and str(val).startswith("**"))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row.cells[c_idx].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GRAY_RGB


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.85) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = GRAY_RGB


def render_markdown_section(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullet lists, and tables into native Word elements with ZERO raw markdown tokens."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Skip raw markdown tables -> parse into styled Word tables!
        if ln.startswith("|") and ln.endswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hi = set()
                for row_l in tbl_lines[2:]:
                    cells = [c.strip() for c in row_l.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(k in cells[0].lower() for k in ["total", "median", "icon plc", "blended", "probability-weighted"]):
                            hi.add(len(body))
                        body.append(cells)
                if body:
                    add_styled_table(doc, hdrs, body, right_align_from=1, highlight_rows=hi, font_size=7.8)
            continue

        if ln.startswith("#### "):
            add_section_heading(doc, ln[5:].strip().replace("**", "").replace("`", ""), level=3)
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip().replace("**", "").replace("`", "")
            add_section_heading(doc, title, level=2)
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip().replace("**", "").replace("`", "")
            add_section_heading(doc, title, level=1)
            for key, (fn, cap, src) in list(chart_hooks.items()):
                if key.lower() in title.lower():
                    add_chart(doc, fn, cap, src)
                    chart_hooks.pop(key, None)
            i += 1
            continue
        if ln.startswith("# "):
            i += 1
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_rich_paragraph(doc, ln[2:].strip(), size=9.3, space_after=3.5, bullet_char="▪")
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", ln)
        if m_num:
            add_rich_paragraph(doc, m_num.group(2).strip(), size=9.3, space_after=3.5, bold_prefix=f"{m_num.group(1)} ")
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            add_rich_paragraph(doc, ln.strip("*"), size=8.2, space_after=4.5, italic_all=True)
            i += 1
            continue
        add_rich_paragraph(doc, ln, size=9.5, space_after=4.5)
        i += 1


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_d2(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v * 100:.1f}%"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.1f}x"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Page setup: Letter with clean 0.70" margins (usable width = 7.10", all charts <= 5.85")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | ICON plc (NASDAQ: ICLR) — Initiating Coverage | Nov 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.italic = True
        hr.font.color.rgb = GRAY_RGB

        # Footer with dynamic Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = GRAY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

    # Set default Normal font = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE COVER & EXECUTIVE SUMMARY
    # =========================================================================
    # Draft Banner
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    set_cell_bg(dc, "FFF2CC")
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.font.bold = True
    dr.font.color.rgb = RED_RGB

    # Main Title Banner
    hdr_tbl = doc.add_table(rows=2, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c00, c01 = hdr_tbl.rows[0].cells
    c10, c11 = hdr_tbl.rows[1].cells
    for c in (c00, c01):
        set_cell_bg(c, NAVY_HEX)
        set_cell_margins(c, top=60, bottom=40, left=90, right=90)
    for c in (c10, c11):
        set_cell_bg(c, COL_HEX)
        set_cell_margins(c, top=40, bottom=40, left=90, right=90)

    p00 = c00.paragraphs[0]; p00.paragraph_format.space_after = Pt(0)
    r00 = p00.add_run("INITIATING COVERAGE  |  ICON plc (NASDAQ: ICLR)")
    r00.font.name = "Calibri"; r00.font.size = Pt(15); r00.font.bold = True; r00.font.color.rgb = WHITE_RGB

    p01 = c01.paragraphs[0]; p01.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p01.paragraph_format.space_after = Pt(0)
    r01 = p01.add_run("RATING: HOLD  |  12M TARGET: $227.00 (+12.4%)")
    r01.font.name = "Calibri"; r01.font.size = Pt(11.5); r01.font.bold = True; r01.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)

    p10 = c10.paragraphs[0]; p10.paragraph_format.space_after = Pt(0)
    r10 = p10.add_run("Healthcare | Clinical Research Organizations (CRO) | Dublin, Ireland (U.S. GAAP, USD)")
    r10.font.name = "Calibri"; r10.font.size = Pt(9.0); r10.font.bold = True; r10.font.color.rgb = NAVY_RGB

    p11 = c11.paragraphs[0]; p11.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p11.paragraph_format.space_after = Pt(0)
    r11 = p11.add_run("Report Date: Nov 30, 2026 | Market Anchor: Nov 27, 2026 ($201.87)")
    r11.font.name = "Calibri"; r11.font.size = Pt(8.5); r11.font.italic = True; r11.font.color.rgb = DARK_RGB

    for row in hdr_tbl.rows:
        row.cells[0].width = Inches(4.35)
        row.cells[1].width = Inches(2.75)

    # Headline Hook
    hp_sub = doc.add_paragraph()
    hp_sub.paragraph_format.space_before = Pt(5)
    hp_sub.paragraph_format.space_after = Pt(4)
    r_hook = hp_sub.add_run("Clearing Event Complete & Bookings Surging ($24.5B Backlog), but +203% Rebound Leaves Risk/Reward Balanced")
    r_hook.font.name = "Calibri"; r_hook.font.size = Pt(11.0); r_hook.font.bold = True; r_hook.font.color.rgb = NAVY_RGB

    # Key Snapshot Grid (4x4 compact box)
    snap_rows = [
        ["Current Price (Nov 27, 2026)", f"${ws_val['B15'].value:.2f}", "12M Target Price (Rounded)", f"${ws_val['B17'].value:.2f} (+12.4%)"],
        ["52-Week Trading Range", "$66.57 – $219.04", "Bear / Base / Bull Targets", "$166 / $227 / $275"],
        ["Market Cap (TSM 75.91M sh)", f"${ws_val['B23'].value:,.1f}M", "Enterprise Value (Net Debt $2.59B)", f"${ws_val['B24'].value:,.1f}M"],
        ["WACC / Terminal g / Exit Mult", "9.71% / 2.75% / 12.0x", "FY27E EV/Adj. EBITDA & Adj. P/E", "11.8x / 15.6x (Spot)"],
    ]
    add_styled_table(
        doc,
        ["Market & Valuation Metric", "Value", "Target & Model Metric", "Value"],
        snap_rows,
        col_widths=[1.95, 1.55, 2.05, 1.55],
        right_align_from=1,
        font_size=8.0,
    )

    # Figure 1 on Page 1 (compact height so Page 1 fits cleanly)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — ICON plc (ICLR) 24-Month Share Price vs. S&P 500 & Health Care Select (XLV)",
        "Yahoo Finance (yfinance) daily close through November 27, 2026; Equity Research Model.",
        width_inches=5.4,
    )

    # 4 Quantified Square Bullets
    p1_bullets = [
        ("2026 Clearing Event Decisively Resolved: ", "ICON cleared its Audit Committee revenue-recognition investigation on May 27, 2026 with a minor restatement (-0.8% FY23 / -1.1% FY24 revenue; zero cash-flow or customer impact), divested loss-making Symphony Health on May 8, 2026, added audit/finance veterans Kevin Egan and Jeff Elliott to the Board, and issued $2.15B of unsecured investment-grade notes in August 2026 (releasing all liens and clearing debt maturities until May 2029)."),
        ("Explosive Commercial Rebound & Record $24.5B Backlog: ", "Four consecutive quarters of surging bookings (1.36x Q425 → 1.42x Q126 → 1.51x Q226 → 1.56x Q326; 1.49x 9M26 YTD) lifted closing backlog to $24.5B (+12.4% vs. Dec 2025) and signed ASC 606 RPO to $16.4B (47% converting in 12M), underpinning our forecast revenue inflection from -1.1% in FY26E ($8,163M) to +5.5% in FY27E ($8,614M) and +7.2% in FY28E ($9,237M)."),
        ("Margin Dilution & OECD Pillar Two Cap Near-Term Upside: ", "Elevated reimbursable pass-through activity compressed Adjusted EBITDA margins from 20.4% (FY24A) to 16.0% (9M26; sequentially improving 15.6% → 15.9% → 16.6%), while OECD Pillar Two 15% global minimum tax structurally raised effective cash taxes to ~18.2%. Our Base Case models disciplined recovery to 17.5% (FY27E) and 20.1% (FY30E) Adjusted EBITDA margins alongside $550M–$700M/yr accretive share repurchases."),
        ("Initiating at Hold ($227 Target, +12.4%) After +203% Trough Rebound: ", "Our blended target (50% DCF Perpetuity $224.69 + 25% Comps EV/EBITDA $225.61 + 25% Comps NTM P/E $232.94) equals $226.98 ($227.00 rounded), corroborated by our Exit Multiple cross-check ($230.44) and probability-weighted scenario expected value ($221.51). Wait for FY26 SOX 404 ICFR sign-off, proof of 18%+ FY27E margins, or a pullback toward $180–$185 for an asymmetric Buy entry."),
    ]
    for pref, body in p1_bullets:
        add_rich_paragraph(doc, body, size=8.6, space_after=3.0, bold_prefix=pref, bullet_char="■")

    # Page 1 Financial Summary Table (FY2023A–FY2028E)
    p1_cols = ["B", "C", "D", "F", "G", "H"]
    p1_hdrs = ["Summary Financials ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Revenue", *[fmt_m(ws_is[f"{c}5"].value) for c in p1_cols]],
        ["  YoY Growth (%)", *[fmt_pct(ws_rev[f"{c}27"].value) for c in p1_cols]],
        ["Direct Contribution Margin (excl. D&A)", *[fmt_pct(ws_is[f"{c}8"].value) for c in p1_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is[f"{c}18"].value) for c in p1_cols]],
        ["Adjusted EBITDA (Non-GAAP)", *[fmt_m(ws_is[f"{c}39"].value) for c in p1_cols]],
        ["  Adjusted EBITDA Margin (%)", *[fmt_pct(ws_is[f"{c}40"].value) for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_d2(ws_is[f"{c}31"].value) for c in p1_cols]],
        ["Adjusted Diluted EPS ($)", *[fmt_d2(ws_is[f"{c}42"].value) for c in p1_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_m(ws_cf[f"{c}19"].value) for c in p1_cols]],
    ]
    add_styled_table(
        doc,
        p1_hdrs,
        p1_rows,
        col_widths=[2.30, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        highlight_rows={4, 7},
        subtotal_rows={0, 8},
        font_size=7.8,
        source="ICON plc FY2025 Form 20-F (Restated, filed May 27, 2026), Q3 2026 Form 6-K, and Equity Research Model [ASSUMPTION for FY26E–FY28E].",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_rich_paragraph(
        doc,
        "Note: Right-click and select 'Update Field' in Microsoft Word to refresh page numbers. LibreOffice PDF conversion automatically populates section pagination.",
        size=8.2,
        italic_all=True,
    )

    # Roadmap table on Page 2
    roadmap = [
        ["Section 1", "Investment Thesis, Bull/Bear Debate & Risk Matrix", "Core thesis pillars, disconfirming evidence, catalyst calendar, and 12-risk assessment"],
        ["Section 2", "Company 101 — Business, History, Management & Competitive Moat", "Verbatim primary research: operations, PRA merger, 2026 reset, executive bios, services, customers, industry, peers & TAM"],
        ["Section 3", "Financial Analysis, CRO KPIs, Model Projections & Scenarios", "Full historical/projected statements, backlog/BtB architecture, pass-throughs, Pillar Two tax, debt refi, buybacks & Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis & Recommendation", "Gross-cap WACC (9.71%), live DCF & 5×5 sensitivities, 8-peer Trading Comps, Precedent M&A cross-check & Football Field"],
        ["Appendix A", "Data Sources & Primary Filing References", "Dated SEC EDGAR Form 20-F / Form 6-K hyperlinks and market data feeds"],
        ["Appendix B", "Disclosures & Important Disclaimers (Mandatory)", "Draft notice, non-advice disclaimer, GAAP/Non-GAAP policy & analyst sign-off block"],
    ]
    add_styled_table(
        doc,
        ["Section", "Title", "Analytical Scope"],
        roadmap,
        col_widths=[1.05, 2.55, 3.50],
        right_align_from=99,
        font_size=8.5,
        caption="Report Navigation & Analytical Architecture",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "SECTION 1: INVESTMENT THESIS & RISK SUMMARY", level=1)
    add_rich_paragraph(
        doc,
        "We initiate coverage of ICON public limited company (NASDAQ: ICLR) with a Hold rating and a 12-month Price Target of $227.00, representing +12.4% implied upside from the November 27, 2026 closing price of $201.87. As the world's largest pure-play global clinical Contract Research Organization ($8.23 billion LTM revenue; 40,250 employees across 55 countries), ICON occupies a mission-critical position in global biopharmaceutical R&D. Over the past twelve months, ICON underwent a dramatic operational and governance reset—emerging with cleaner financials, a streamlined pure-play clinical portfolio, an unencumbered investment-grade balance sheet, and record $24.5 billion backlog. Yet because the equity has already rallied +203% from its $66.57 accounting-investigation trough, current valuation (15.6x FY2027E Adjusted EPS; 11.8x FY2027E Adjusted EBITDA) fairly balances strong commercial momentum against ongoing pass-through margin dilution, OECD Pillar Two tax friction, and pending SOX 404 internal-control audit remediation.",
    )

    add_section_heading(doc, "1.1 Four Core Investment Thesis Pillars", level=2)
    pillars = [
        ("Pillar 1 — Backlog Inflection Provides Multi-Year Revenue Visibility: ",
         "Following an October 1, 2025 tightening of cancellation and backlog policies, ICON delivered four consecutive quarters of accelerating net bookings: 1.36x in Q4 2025 ($2,868M), 1.42x in Q1 2026 ($2,880M), 1.51x in Q2 2026 ($3,120M; 1.2x direct-fee book-to-bill), and 1.56x in Q3 2026 ($3,150M, gross awards +26.9% YoY). Closing backlog expanded +12.4% in nine months from $21.8B to $24.5B, while strictly signed ASC 606 Remaining Performance Obligations reached $16.4B (47% converting within 12 months). As FY2025's elevated cancellations ($2,834M, 23.9% of gross wins) give way to normalized LTM cancellations (14.0%), we model revenue inflecting from -1.1% in FY2026E ($8,162.6M, squarely within updated $8,100–$8,200M guidance) to +5.5% in FY2027E ($8,613.9M) and +7.2% in FY2028E ($9,236.6M) [ASSUMPTION]."),
        ("Pillar 2 — Sequential Margin Recovery & Symphony Divestiture Sharpen Earnings Quality: ",
         "Pass-through investigator cost inflation drove Direct Costs from 71.0% of revenue in FY2024 to 76.3% in 9M 2026, pulling Adjusted EBITDA margins down from 20.4% to 16.0%. Importantly, margins have begun inflecting sequentially (15.6% Q1 2026 → 15.9% Q2 → 16.6% Q3), aided by cost restructuring ($79M FY25; $42M YTD26), the May 8, 2026 divestiture of loss-making Symphony Health Solutions, and AI-enabled workflow deployment across FIRECREST and One Search. Alongside PRA Health Sciences PPA intangible amortization stepping down from $459.9M (FY23) to $190.6M (FY26E) and $176.8M (FY30E), GAAP EBIT is projected to more than double from $803.0M in FY26E to $1,634.9M in FY30E [ASSUMPTION]."),
        ("Pillar 3 — Fortress Unsecured Balance Sheet Fuels Accretive Share Shrinkage: ",
         "ICON's August 13, 2026 issuance of $2.15B senior unsecured notes (5.064%–5.995%) retired all secured term loans, bridge debt, and May 2027 secured notes—releasing all collateral and leaving ZERO debt maturities until May 2029 ($3,400M total principal at 5.66% weighted coupon; $2.59B net debt; ~1.8x Net Debt/Adjusted EBITDA). Generating $932M–$1,533M in annual Levered FCF (11.4%–14.5% FCF margin), ICON has aggressively shrunk basic shares by 9.2% since FY2023 (including $400M bought back in Q3 2026 at $170/share) and expanded its buyback authorization to $750M in October 2026."),
        ("Pillar 4 — Balanced Valuation Limits Asymmetric Upside Until Margin & ICFR Proof Points Land: ",
         "At $201.87, ICON trades at 13.6x LTM Adjusted EBITDA and 15.6x our FY2027E Adjusted EPS ($12.94)—a 25%–35% discount to the broader CRO/life-science peer median (21.4x EV/EBITDA, 23.3x NTM P/E) and a ~12% discount to direct Tier-1 rival IQVIA (17.6x NTM P/E). While discounted optically, ICON's ~16%–17.5% near-term Adjusted EBITDA margins lag peers (median 21.1%), OECD Pillar Two structurally lifted effective cash taxes to ~18.2%, and EY's FY2025 adverse ICFR audit opinion awaits formal FY2026 remediation sign-off—justifying a measured Hold rating with a $227.00 target (+12.4%)."),
    ]
    for pref, body in pillars:
        add_rich_paragraph(doc, body, size=9.3, space_after=4.5, bold_prefix=pref)

    add_section_heading(doc, "1.2 Bull vs. Bear Debate & Disconfirming Evidence", level=2)
    debate_rows = [
        ["Bookings Quality & Growth", "1.49x YTD BtB and $24.5B backlog drive +7–9% growth in FY27–29E as biotech funding recovers and new Big Pharma partnerships ramp.", "Headline 1.56x BtB is inflated by low-margin pass-throughs (Q2 direct-fee BtB was 1.2x); pharma IRA/patent-cliff pruning could reignite cancellations."],
        ["Margin Trajectory", "Symphony exit, AI automation, and pass-through mix normalization restore Adjusted EBITDA margins above 20% by FY29–30E (Bull: 21.7%).", "FSP pricing pressure and structural investigator cost inflation trap Direct Costs >=75% of revenue and Adjusted EBITDA margins below 17% (Bear: 17.2%)."],
        ["Governance & Multiple", "Clean FY2026 EY SOX 404 ICFR audit opinion closes valuation gap toward IQVIA (17.6x–20x P/E), unlocking $260–$275/share.", "Prolonged ICFR remediation or adverse putative securities class-action settlement sustains a structural governance discount ($141–$166 Bear case)."],
        ["Tax & Macro Rates", "18% Pillar Two ETR remains advantaged vs. U.S. peers (21–25%), and falling 10Y Treasury yields (<4.5%) expand DCF value >$250.", "Further OECD/EU transfer-pricing scrutiny against ICON's Irish hub pushes ETR >=20% while 5%+ Treasury yields keep WACC near 10%."],
    ]
    add_styled_table(
        doc,
        ["Debate Dimension", "Bull Case View ($275 Target, +36.2%)", "Bear Case View ($166 Target, -17.8%)"],
        debate_rows,
        col_widths=[1.40, 2.85, 2.85],
        right_align_from=99,
        font_size=8.2,
        caption="Table 1 — Core Investment Debate: Bull vs. Bear Scenarios",
        source="Equity Research Model Scenarios Tab & SEC Filings.",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "SECTION 2: COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & MOAT", level=1)

    task1_raw = TASK1_PATH.read_text(encoding="utf-8")
    # Strip top header block up to "## 1. COMPANY OVERVIEW" and strip "## 10. DATA SOURCES" (placed in Appendix A)
    s_idx = task1_raw.find("## 1. COMPANY OVERVIEW")
    e_idx = task1_raw.find("## 10. DATA SOURCES")
    task1_body = task1_raw[s_idx:e_idx] if s_idx >= 0 and e_idx > s_idx else task1_raw

    task1_charts = {
        "2. COMPANY HISTORY": ("chart_08_company_scale_milestones.png", "Figure 8 — ICON plc Corporate Evolution & 2025–2026 Strategic Reset Milestones", "ICON FY2025 Form 20-F (Item 4 & Note 6) and 2026 Form 6-K filings."),
        "4. PRODUCTS & SERVICES": ("chart_07_direct_fee_vs_passthrough.png", "Figure 7 — Analytical Decomposition: Direct Service Fees vs. Pass-Through Revenue [ASSUMPTION]", "Calibrated to FY2025 20-F Note 4 investigator payables & Q1–Q3 2026 management commentary."),
        "5. CUSTOMERS & GO-TO-MARKET": ("chart_09_customer_tier_mix_shift.png", "Figure 9 — Customer Concentration Tier Mix Evolution & Top-Client De-Risking", "ICON FY2025 Form 20-F Note 3 (Restated) & Model Revenue Model Tab."),
        "8. MARKET OPPORTUNITY": ("chart_15_cro_tam_sam_som.png", "Figure 15 — Global Biopharma R&D, Clinical CRO TAM/SAM & ICON Share [ASSUMPTION]", "Industry R&D & outsourcing penetration estimates [ASSUMPTION] and ICON Q3 2026 LTM revenue."),
    }
    render_markdown_section(doc, task1_body, chart_hooks=task1_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, MODEL PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "SECTION 3: FINANCIAL ANALYSIS, MODEL PROJECTIONS & SCENARIOS", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & FY2023–FY2024 Restatement Context", level=2)
    add_rich_paragraph(
        doc,
        "ICON's audited FY2025 Form 20-F (filed May 27, 2026) restated FY2023 and FY2024 financials following the Audit Committee's independent review of percentage-of-completion revenue recognition on long-term clinical trials. Crucially, the restatement proved quantitatively minor—reducing FY2023 revenue by $65.3 million (-0.8% to $8,054.9 million) and FY2024 revenue by $92.7 million (-1.1% to $8,189.0 million), while adjusting Direct Costs downward by $13.8 million and $27.3 million respectively—with ZERO impact on customer contracts, cash collections, or Cash from Operations ($1,161.0M FY23; $1,286.7M FY24; $1,036.2M FY25). In FY2025, GAAP Operating Income fell 57.1% YoY to $442.8 million solely because of $465.3 million in non-cash Q3 2025 impairments ($364.2M goodwill + $101.0M non-financial assets) on the subsequently divested Symphony Health Data Solutions unit; excluding one-time impairments, SBC, and restructuring, FY2025 Adjusted EBITDA was $1,530.7 million (18.6% margin) and Adjusted Diluted EPS was $12.53.",
    )
    add_chart(doc, "chart_02_revenue_trajectory_growth.png", "Figure 2 — Consolidated Revenue Trajectory ($M) & YoY Growth (FY2021A–FY2030E)", "SEC XBRL (FY21–22), FY2025 20-F Restated (FY23–25), Model Base Case (FY26E–30E) [ASSUMPTION].")

    add_section_heading(doc, "3.2 CRO Bookings, Backlog Architecture & Revenue Disaggregation", level=2)
    add_rich_paragraph(
        doc,
        "Our Revenue Model anchors explicitly to ICON's primary SEC Note 3 (Customer Concentration Tiers) and Note 22 (Geographic Transfer-Pricing) disclosures—reconciled to 0.00 across every historical and projected period—paired with ICON's post-October 1, 2025 Backlog & Book-to-Bill architecture. Following four consecutive blowout bookings quarters (1.36x Q4 2025, 1.42x Q1 2026, 1.51x Q2 2026, 1.56x Q3 2026), LTM net business wins reached $12,017 million (1.46x LTM book-to-bill) with cancellations falling sharply from 23.9% of gross awards in FY2025 to 14.0% over LTM Q3 2026. In our Base Case [ASSUMPTION], we project FY2026E revenue of $8,162.6 million (-1.1% YoY, matching updated $8,100–$8,200M guidance), accelerating to +5.5% in FY2027E ($8,613.9M) and +7.2% in FY2028E ($9,236.6M) as $24.5 billion of closing backlog converts into active Phase II–III trial burn, producing a 5.1% FY2025–FY2030E revenue CAGR (6.7% FY2026E–FY2030E).",
    )
    add_chart(doc, "chart_05_cro_backlog_book_to_bill.png", "Figure 5 — Quarterly CRO Commercial Inflection: Gross Wins, Cancellations & Book-to-Bill", "ICON Q4 2025 – Q3 2026 Earnings Releases (Form 6-K, under Oct 1, 2025 backlog policy).")
    add_chart(doc, "chart_06_backlog_rpo_forecast.png", "Figure 6 — Closing Backlog & Signed ASC 606 RPO Trajectory ($B, FY2025A–FY2030E)", "ICON FY2025 20-F Note 4, Q3 2026 6-K Note 4 & Model Revenue Model Tab [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Customer Concentration Tier (Note 3 Stacked Area, FY2023A–FY2030E)", "ICON FY2025 20-F Note 3 (Restated) & Model Revenue Model Tab.")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Note 22 Transfer-Pricing Stacked Bar, FY2023A–FY2030E)", "ICON FY2025 20-F Note 22, Q3 2026 6-K Note 15 & Model Revenue Model Tab.")

    # Revenue Disaggregation Table from Excel
    rev_cols = ["B", "C", "D", "E", "F", "G", "H", "I", "J"]
    rev_hdrs = ["Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Clients 1–5 (Top-5 Pharma)", *[fmt_m(ws_rev[f"{c}19"].value) for c in rev_cols]],
        ["Clients 6–10 (Large Pharma)", *[fmt_m(ws_rev[f"{c}20"].value) for c in rev_cols]],
        ["Clients 11–25 (Mid/Large)", *[fmt_m(ws_rev[f"{c}21"].value) for c in rev_cols]],
        ["Other Clients (Biotech/Dev.)", *[fmt_m(ws_rev[f"{c}22"].value) for c in rev_cols]],
        ["Total Consolidated Revenue", *[fmt_m(ws_rev[f"{c}26"].value) for c in rev_cols]],
        ["  YoY Growth (%)", *[fmt_pct(ws_rev[f"{c}27"].value) for c in rev_cols]],
        ["Ireland (Entrepreneur Hub)", *[fmt_m(ws_rev[f"{c}34"].value) for c in rev_cols]],
        ["United States", *[fmt_m(ws_rev[f"{c}35"].value) for c in rev_cols]],
        ["Rest of Europe", *[fmt_m(ws_rev[f"{c}36"].value) for c in rev_cols]],
        ["Rest of World", *[fmt_m(ws_rev[f"{c}37"].value) for c in rev_cols]],
        ["Closing Backlog ($B)", "—", "—", f"${ws_rev['D14'].value/1000:.1f}B", f"${ws_rev['E14'].value/1000:.1f}B", *[f"${ws_rev[f'{c}14'].value/1000:.1f}B" for c in ["F","G","H","I","J"]]],
        ["Net Book-to-Bill (x)", "—", "—", fmt_x(ws_rev["D11"].value), fmt_x(ws_rev["E11"].value), *[fmt_x(ws_rev[f"{c}11"].value) for c in ["F","G","H","I","J"]]],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[1.70, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60],
        highlight_rows={4, 10}, subtotal_rows={11}, font_size=7.2,
        caption="Table 2 — Disaggregated Revenue Model (Customer Tiers & Geography) & Backlog Schedule",
        source="ICLR_Financial_Model_2026-11-30.xlsx (Revenue Model Tab); FY2025 20-F Notes 3 & 22; Q3 2026 6-K.",
    )

    add_section_heading(doc, "3.3 Profitability, Pass-Through Mix, OECD Pillar Two & Income Statement", level=2)
    add_rich_paragraph(
        doc,
        "A central analytical theme of our model is the interplay between pass-through revenue dilution, PPA intangible amortization roll-off, and OECD Pillar Two tax mechanics. Direct Costs (presented excluding D&A per ICON's Form 20-F) climbed from 70.8% of revenue in FY2023 to 76.6% in LTM Q3 2026 as high-cost oncology and cardiometabolic trials lifted reimbursable investigator pass-through share toward ~33% [ASSUMPTION]. As higher-margin direct service fees accelerate out of ICON's $24.5B backlog and AI workflow productivity scales, we model Direct Costs improving 300 bps from 75.5% in FY2026E to 72.5% by FY2030E, driving Adjusted EBITDA margins from 16.3% (FY2026E, $1,330.5M) to 17.5% (FY2027E, $1,507.4M) and 20.1% (FY2030E, $2,122.5M) [ASSUMPTION]. Meanwhile, scheduled PRA PPA amortization falls from $459.9M (FY23) to $190.6M (FY26E) and $176.8M (FY30E), narrowing the GAAP-to-Non-GAAP EPS spread substantially. On taxes, Ireland's adoption of the OECD Pillar Two 15% Global Minimum Tax added $16.7M (FY24) and $13.2M (FY25) of top-up tax; we model a normalized 18.2% effective tax rate across FY2027E–FY2030E (aligned with 9M 2026's 18.1% adjusted ETR).",
    )
    add_chart(doc, "chart_10_direct_contribution_margin.png", "Figure 10 — Direct Contribution ($M) & Margin Recovery Post-Pass-Through Trough", "ICON FY2025 20-F (Restated) & Model Income Statement Tab [ASSUMPTION for FY26E–FY30E].")
    add_chart(doc, "chart_11_ebitda_margin_inflection.png", "Figure 11 — GAAP vs. Adjusted EBITDA ($M) & Margin Trajectory (FY2023A–FY2030E)", "ICON FY2025 20-F, Q4 2025 & Q3 2026 6-K Reconciliations & Model Income Statement Tab.")
    add_chart(doc, "chart_13_gaap_vs_adj_eps_bridge.png", "Figure 13 — GAAP vs. Adjusted Diluted EPS Convergence & PPA Amortization Step-Down", "ICON FY2025 20-F Note 11 & Model Income Statement Tab.")

    # Full Income Statement Table from Excel
    is_rows = [
        ["Revenue", *[fmt_m(ws_is[f"{c}5"].value) for c in rev_cols]],
        ["Direct Costs (excl. D&A)", *[fmt_m(ws_is[f"{c}6"].value) for c in rev_cols]],
        ["Direct Contribution (excl. D&A)", *[fmt_m(ws_is[f"{c}7"].value) for c in rev_cols]],
        ["  Direct Contribution Margin (%)", *[fmt_pct(ws_is[f"{c}8"].value) for c in rev_cols]],
        ["SG&A Expense (incl. SBC)", *[fmt_m(ws_is[f"{c}9"].value) for c in rev_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_is[f"{c}12"].value) for c in rev_cols]],
        ["  of which: PPA Intang. Amort.", *[fmt_m(ws_is[f"{c}11"].value) for c in rev_cols]],
        ["Restruct., Trans., Disp. & Impair.", *[fmt_m(sum((ws_is[f"{c}{r}"].value or 0) for r in (13, 14, 15, 16))) for c in rev_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is[f"{c}18"].value) for c in rev_cols]],
        ["  GAAP Operating Margin (%)", *[fmt_pct(ws_is[f"{c}19"].value) for c in rev_cols]],
        ["Net Interest Expense", *[fmt_m((ws_is[f"{c}20"].value or 0) + (ws_is[f"{c}21"].value or 0)) for c in rev_cols]],
        ["Income Tax Expense", *[fmt_m(ws_is[f"{c}23"].value) for c in rev_cols]],
        ["GAAP Net Income", *[fmt_m(ws_is[f"{c}26"].value) for c in rev_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_d2(ws_is[f"{c}31"].value) for c in rev_cols]],
        ["GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is[f"{c}34"].value) for c in rev_cols]],
        ["Adjusted EBITDA (Non-GAAP)", *[fmt_m(ws_is[f"{c}39"].value) for c in rev_cols]],
        ["  Adjusted EBITDA Margin (%)", *[fmt_pct(ws_is[f"{c}40"].value) for c in rev_cols]],
        ["Adjusted Diluted EPS ($)", *[fmt_d2(ws_is[f"{c}42"].value) for c in rev_cols]],
        ["Diluted Shares (Wtd Avg, M)", *[f"{ws_is[f'{c}29'].value:.1f}" for c in rev_cols]],
    ]
    add_styled_table(
        doc, ["Income Statement ($M, ex EPS)", *rev_hdrs[1:]], is_rows,
        col_widths=[1.70, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60],
        highlight_rows={8, 12, 15, 17}, subtotal_rows={2, 13, 14}, font_size=7.0,
        caption="Table 3 — Consolidated Income Statement (GAAP) & Explicit Non-GAAP Reconciliation",
        source="ICLR_Financial_Model_2026-11-30.xlsx (Income Statement Tab). SBC is strictly expensed in GAAP EBIT and DCF UFCF.",
    )

    add_section_heading(doc, "3.4 Cash Flow, Working Capital Cycle, Deleveraging & Buybacks", level=2)
    add_rich_paragraph(
        doc,
        "ICON's clinical trial contracting model generates structurally robust cash conversion: milestone prepayments created a $704.2 million unearned-over-unbilled working capital surplus at Q3 2026 ($1,727.4M Unearned Revenue vs. $1,023.2M Unbilled Revenue), keeping net contract working capital days tightly managed near ~35–36 days. Capital intensity remains low at ~1.9%–2.0% of revenue ($155M–$211M/yr), translating into Levered Free Cash Flow of $932.2M in FY2026E (11.4% margin) expanding to $1,533.3M by FY2030E (14.5% margin)—generating $6.02 billion in cumulative 5-year FCF. Following the August 13, 2026 $2.15B unsecured investment-grade bond refinancing (zero maturities until May 2029; 5.66% average coupon), management has pivoted capital allocation decisively toward share repurchases ($500M FY24, $750M FY25, $400M Q3 2026 at $170/sh, and $750M authorized). Our Base Case models $550M–$700M/yr in buybacks plus $500M of debt paydown across FY2029E–FY2030E, shrinking diluted shares from 78.97M (FY25) to 64.6M (FY30E) while bringing Net Debt / Adjusted EBITDA down from 1.98x (Q3 2026) to 0.30x by FY2030E.",
    )
    add_chart(doc, "chart_12_fcf_conversion_bridge.png", "Figure 12 — Operating Cash Flow, Levered FCF & FCF Margin (FY2023A–FY2030E)", "ICON FY2025 Form 20-F & Model Cash Flow Statement Tab.")
    add_chart(doc, "chart_16_working_capital_days.png", "Figure 16 — CRO Working Capital Cycle: AR DSO, Unbilled, Unearned & Net Days", "ICON FY2025 20-F Note 4, Q3 2026 6-K & Model Balance Sheet Tab.")
    add_chart(doc, "chart_17_debt_maturity_wall_post_refi.png", "Figure 17 — Post-Aug 2026 Unsecured Maturity Wall ($3.4B IG Notes) & Net Leverage", "ICON Q3 2026 Form 6-K Note 10 & Model Balance Sheet Tab.")
    add_chart(doc, "chart_18_buybacks_share_count_shrinkage.png", "Figure 18 — Aggressive Share Repurchases ($M) & Diluted Share Count Shrinkage", "ICON FY2025 20-F, Q3 2026 6-K & Model Cash Flow / IS Tabs.")

    # Condensed Cash Flow & Balance Sheet Table from Excel
    cfbs_rows = [
        ["Cash from Operations (CFO)", *[fmt_m(ws_cf[f"{c}15"].value) for c in rev_cols]],
        ["Capital Expenditures", *[fmt_m(ws_cf[f"{c}16"].value) for c in rev_cols]],
        ["Levered Free Cash Flow (FCF)", *[fmt_m(ws_cf[f"{c}19"].value) for c in rev_cols]],
        ["  FCF Margin (% of Revenue)", *[fmt_pct(ws_cf[f"{c}20"].value) for c in rev_cols]],
        ["Share Repurchases ($M)", *[fmt_m(ws_cf[f"{c}24"].value) for c in rev_cols]],
        ["Cash & Equivalents (End)", *[fmt_m(ws_bs[f"{c}6"].value) for c in rev_cols]],
        ["Total Gross Debt (Carrying)", *[fmt_m(ws_bs[f"{c}46"].value) for c in rev_cols]],
        ["Net Debt (Carrying Debt - Cash)", *[fmt_m(ws_bs[f"{c}47"].value) for c in rev_cols]],
        ["Net Debt / Adj. EBITDA (x)", *[fmt_x(ws_bs[f"{c}48"].value) for c in rev_cols]],
        ["Total Assets", *[fmt_m(ws_bs[f"{c}18"].value) for c in rev_cols]],
        ["Total Shareholders' Equity", *[fmt_m(ws_bs[f"{c}36"].value) for c in rev_cols]],
        ["Balance Sheet Check (A - L - E)", *[fmt_d2(ws_bs[f"{c}38"].value) for c in rev_cols]],
    ]
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet ($M)", *rev_hdrs[1:]], cfbs_rows,
        col_widths=[1.70, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60],
        highlight_rows={2, 7, 11}, subtotal_rows={0, 8, 10}, font_size=7.0,
        caption="Table 4 — Cash Flow Statement, Balance Sheet & Leverage Highlights (Balance Check = $0.00 All Periods)",
        source="ICLR_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet Tabs).",
    )

    add_section_heading(doc, "3.5 Bear / Base / Bull Scenario Analysis", level=2)
    add_rich_paragraph(
        doc,
        "All three scenarios are governed by a single workbook-wide Case selector (Scenarios!B4: 1=Bear, 2=Base, 3=Bull) with verified $0.00 balance-sheet reconciliation across every period and scenario. In the Bear Case ($166 blended / $141 DCF), persistent pass-through margin drag (Direct Costs ~75%) and muted biotech demand (1.10x–1.12x BtB) restrict FY2025–FY2030E revenue CAGR to 2.2% and FY30E Adjusted EBITDA margin to 17.2%. In the Bull Case ($275 blended / $294 DCF), accelerating biotech funding, AI platform productivity, and rapid pass-through mix normalization propel 6.9% revenue CAGR and 21.7% FY30E Adjusted EBITDA margin ($27.99 Adjusted EPS).",
    )
    add_chart(doc, "chart_14_bear_base_bull_scenarios.png", "Figure 14 — Bear / Base / Bull Scenario Revenue & Adjusted EBITDA Margin Trajectories", "ICLR_Financial_Model_2026-11-30.xlsx (Scenarios Tab, Case=1/2/3 recalculated via LibreOffice).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & RECOMMENDATION
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "SECTION 4: VALUATION ANALYSIS & RECOMMENDATION", level=1)

    task3_raw = TASK3_PATH.read_text(encoding="utf-8")
    t3_start = task3_raw.find("## EXECUTIVE VALUATION SUMMARY")
    task3_body = task3_raw[t3_start:] if t3_start >= 0 else task3_raw
    task3_charts = {
        "2. DISCOUNTED CASH FLOW": ("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — DCF Enterprise-to-Equity Value Bridge Waterfall ($M, Base Case)", "ICLR_Financial_Model_2026-11-30.xlsx (DCF Tab; WACC 9.71%, g 2.75%, SBC expensed)."),
        "3. COMPARABLE COMPANY ANALYSIS": ("chart_30_comps_growth_margin_multiple.png", "Figure 30 — Global CRO & Life Science Services Peer Valuation Multiples (Nov 27, 2026)", "ICLR_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab) & Yahoo Finance."),
        "4. BLENDED VALUATION RECONCILIATION": ("chart_32_valuation_football_field.png", "Figure 32 — ICON plc (ICLR) Institutional Valuation Football Field ($/share)", "ICLR_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab; Hold, $227.00 Target)."),
    }
    render_markdown_section(doc, task3_body, chart_hooks=task3_charts)
    # Also embed the critical 5x5 DCF Sensitivity Heatmap (chart_28) prominently right after Section 4!
    add_chart(
        doc,
        "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 28 — DCF 5×5 Sensitivity Heatmap ($/share): WACC × Terminal Perpetuity Growth Rate (g)",
        "ICLR_Financial_Model_2026-11-30.xlsx (DCF Tab, live SUMPRODUCT matrix; center cell $224.69 boxed).",
        width_inches=5.5,
    )

    # =========================================================================
    # APPENDIX A: DATA SOURCES & CLICKABLE REFERENCES
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources = [
        ("ICON plc FY2025 Annual Report on Form 20-F (filed May 27, 2026; restated FY2023–FY2024 financials, Notes 1–27, Item 4–7 & Item 15)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026038487/iclr-20251231.htm"),
        ("ICON plc Q3 2026 Unaudited Interim Financial Statements on Form 6-K (filed October 27, 2026; period ended September 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026067644/iclr-20260930.htm"),
        ("ICON plc Q3 2026 Earnings Release on Form 6-K (filed October 27, 2026; updated FY2026 guidance, 1.56x BtB, $24.5B backlog, $750M buyback)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026067629/iconplc6kq326.htm"),
        ("ICON plc Senior Unsecured Notes Pricing ($2.15B IG Refinancing) on Form 6-K (filed August 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026053877/icon-pricing6xk.htm"),
        ("ICON plc Q2 2026 Earnings Release on Form 6-K (filed July 29, 2026; Symphony Health divestiture & 1.2x direct-fee BtB)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026050634/iconplc6kq226.htm"),
        ("ICON plc Q1 2026 Earnings Release on Form 6-K (filed June 23, 2026; Oct 2025 backlog policy & strategic partnerships)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026044904/iconplc6kq126.htm"),
        ("ICON plc Q4 & FY2025 Earnings Release on Form 6-K (filed May 27, 2026; investigation outcome & Board appointments)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026038510/iconplc6kq425.htm"),
        ("ICON plc Investor Conference Presentation Notice on Form 6-K (filed November 10, 2026; Jefferies & Evercore Healthcare)", "https://www.sec.gov/Archives/edgar/data/1060955/000162828026072530/icon6-kofpressreleasexupco.htm"),
        ("SEC EDGAR Company Filings & XBRL Company Facts Portal — ICON plc (CIK 0001060955)", "https://www.sec.gov/edgar/browse/?CIK=0001060955"),
        ("Yahoo Finance Market Data (ICLR, IQV, MEDP, CRL, LH, DGX, FTRE, TMO, DHR, ^GSPC, XLV, ^TNX — anchored November 27, 2026)", "https://finance.yahoo.com/quote/ICLR"),
    ]
    for idx, (label, url) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.5)
        r_idx = p.add_run(f"{idx}. {label} — ")
        r_idx.font.name = "Calibri"; r_idx.font.size = Pt(8.8); r_idx.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        ("Draft Status & Internal Review Notice: ", "This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. It has not been approved by supervisory research review, compliance, or legal counsel and must NOT be published externally, emailed to clients, or distributed without formal human analyst sign-off."),
        ("Not Investment Advice / No Solicitation: ", "Nothing in this draft report constitutes personalized investment advice, a recommendation or solicitation to buy, sell, or hold any security (including ICON plc NASDAQ: ICLR), or an offer of any financial product. Readers should conduct independent due diligence and consult qualified financial advisors before making investment decisions."),
        ("Data Provenance, Assumptions & Non-GAAP Policy: ", "All historical financials are sourced directly from ICON plc's audited FY2025 Form 20-F (filed May 27, 2026) and unaudited Q1–Q3 2026 Form 6-K filings under U.S. GAAP, alongside November 27, 2026 closing market data from Yahoo Finance. Forward financial projections, TAM/SAM market sizing, pass-through share estimates, and valuation multiple calibrations are explicit analyst estimates tagged [ASSUMPTION]. GAAP and Non-GAAP metrics (Adjusted EBITDA, Adjusted Net Income, Adjusted Diluted EPS) are explicitly separated and reconciled; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow."),
        ("Standardized Rating Definitions: ", "Ratings are assigned strictly on 12-month expected total return relative to the market anchor price ($201.87): Buy (>= +15.0%), Hold (-10.0% to +15.0%), and Sell (<= -10.0%)."),
    ]
    for pref, body in disclaimers:
        add_rich_paragraph(doc, body, size=8.6, space_after=4.0, bold_prefix=pref)

    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: DRAFT — PENDING HUMAN SIGN-OFF"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Compliance Review: PENDING"],
        ["Publication / Review Date", "[DATE — STAGED 2026-11-30]", "Model Audit: PASS (recalc_xlsx & validate_dcf & verify_coverage)"],
    ]
    add_styled_table(
        doc,
        ["Review Role", "Sign-Off Placeholder", "Verification Status"],
        signoff_rows,
        col_widths=[2.10, 2.50, 2.50],
        right_align_from=99,
        font_size=8.2,
        caption="Internal Draft Review & Sign-Off Block",
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()

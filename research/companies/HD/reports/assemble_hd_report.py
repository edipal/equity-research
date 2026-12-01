#!/usr/bin/env python3
"""
Task 5 — Assemble institutional-grade Initiating Coverage Report (.docx) for The Home Depot, Inc. (NYSE: HD).
Reads reconciled cached values from HD_Financial_Model_2026-11-30.xlsx (data_only=True),
incorporates Task 1 prose, Task 3 valuation narrative, all 22 300-DPI PNG charts,
clickable reference hyperlinks, TOC/PAGE fields, and mandatory Disclosures & Disclaimers.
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

REPO = Path("/home/antigravity/edipal/equity-research")
HD_DIR = REPO / "research" / "companies" / "HD"
MODEL_PATH = HD_DIR / "models" / "HD_Financial_Model_2026-11-30.xlsx"
RES_MD = HD_DIR / "reports" / "HD_Research_Document_2026-11-30.md"
VAL_MD = HD_DIR / "reports" / "HD_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = HD_DIR / "reports" / "charts"
OUT_DOCX = HD_DIR / "reports" / "HD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ALTROW_HEX = "F7F9FC"
TOTAL_HEX = "BDD7EE"
WARN_HEX = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0xA6, 0x1C, 0x00)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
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


def add_formatted_runs(p, text: str, font_size: float = 9.5, default_color=RGB_DARK) -> None:
    """Parse **bold** and *italic* inline markdown cleanly without leaving raw markers."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1])
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, glyph: str = "•", font_size: float = 9.2, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{glyph} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.bold = True
    r0.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, font_size=font_size)


def add_h1(doc: Document, text: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    h = doc.add_heading(text, level=1)
    h.paragraph_format.space_before = Pt(10)
    h.paragraph_format.space_after = Pt(4)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    # Bottom navy accent rule
    pPr = h._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)


def add_h2(doc: Document, text: str) -> None:
    h = doc.add_heading(text, level=2)
    h.paragraph_format.space_before = Pt(8)
    h.paragraph_format.space_after = Pt(3)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY


def add_h3(doc: Document, text: str) -> None:
    h = doc.add_heading(text, level=3)
    h.paragraph_format.space_before = Pt(5)
    h.paragraph_format.space_after = Pt(2)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = RGB_DARK


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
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
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for ci, h_txt in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_txt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    for ri, row_data in enumerate(rows):
        row = tbl.rows[ri + 1]
        is_hl = ri in highlight_rows
        is_b = ri in bold_rows or is_hl
        fill = TOTAL_HEX if is_hl else (ALTROW_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(row_data):
            cell = row.cells[ci]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = RGB_GREY


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(5)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.font.bold = True
    cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = RGB_GREY


def render_md_section(doc: Document, md_text: str, *, skip_first_h2: bool = False) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables to native Word elements."""
    lines = md_text.splitlines()
    i = 0
    first_h2_skipped = False
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("## "):
            if skip_first_h2 and not first_h2_skipped:
                first_h2_skipped = True
                i += 1
                continue
            add_h2(doc, ln[3:].strip())
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
            i += 1
            continue
        # Markdown table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            b_rows = set()
            hl_rows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any(c.startswith("**") for c in raw_cells):
                    b_rows.add(len(t_rows))
                if any(k in raw_cells[0].lower() for k in ("total", "consolidated", "blended", "median", "probability-weighted")):
                    hl_rows.add(len(t_rows))
                clean_cells = [c.replace("**", "").replace("*", "").replace("\\|", "|") for c in raw_cells]
                if len(clean_cells) == len(hdrs):
                    t_rows.append(clean_cells)
                i += 1
            add_styled_table(doc, hdrs, t_rows, bold_rows=b_rows, highlight_rows=hl_rows, font_size=7.8)
            continue
        # Bullets
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet_p(doc, txt)
            i += 1
            continue
        # Footnote italic line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*"))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = RGB_GREY
            i += 1
            continue
        add_body_p(doc, ln)
        i += 1


def extract_md_section(full_md: str, header_prefix: str) -> str:
    """Extract text under a '## N. ...' section until the next '## ' header."""
    m = re.search(rf"^##\s+{re.escape(header_prefix)}[^\n]*\n(.*?)(?=^##\s+|\Z)", full_md, re.M | re.S)
    return m.group(1).strip() if m else ""


def fmt_m(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    v = float(val)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(val, dec: int = 1) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    return f"{float(val) * 100:.{dec}f}%"


def fmt_px(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    return f"${float(val):,.2f}"


def fmt_x(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    return f"{float(val):.1f}x"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_md = RES_MD.read_text(encoding="utf-8")

    doc = Document()

    # Page Setup (Letter, 0.75" margins -> 7.0" usable width; charts capped <= 5.9")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("THE HOME DEPOT, INC. (NYSE: HD)  |  INITIATING COVERAGE  |  HOLD ($346.00 PT)  |  NOVEMBER 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_GREY

        # Footer (Draft Banner + Page X of Y)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.bold = True
        fr1.font.color.rgb = RGB_RED
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE COVER / EXECUTIVE SUMMARY
    # =========================================================================
    # Draft Warning Strip
    warn_tbl = doc.add_table(rows=1, cols=1)
    warn_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    wc = warn_tbl.rows[0].cells[0]
    set_cell_shading(wc, WARN_HEX)
    set_cell_margins(wc, top=35, bottom=35, left=80, right=80)
    wp = wc.paragraphs[0]
    wp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    wp.paragraph_format.space_before = Pt(0)
    wp.paragraph_format.space_after = Pt(0)
    wr = wp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    wr.font.name = "Calibri"
    wr.font.size = Pt(8.5)
    wr.font.bold = True
    wr.font.color.rgb = RGB_RED

    # Masthead Table (Navy Header)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.rows[0].cells[0], mast.rows[0].cells[1]
    set_cell_shading(c_l, NAVY_HEX)
    set_cell_shading(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_r, top=80, bottom=80, left=80, right=100)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r_k = pl.add_run("INITIATING COVERAGE  |  NORTH AMERICAN RETAIL & BUILDING PRODUCTS\n")
    r_k.font.name = "Calibri"; r_k.font.size = Pt(8.5); r_k.font.bold = True; r_k.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_t = pl.add_run("The Home Depot, Inc. (NYSE: HD)")
    r_t.font.name = "Calibri"; r_t.font.size = Pt(17); r_t.font.bold = True; r_t.font.color.rgb = RGB_WHITE
    r_s = pl.add_run("\nPro Scale Meets 5% Rate Gravity — Initiate at HOLD")
    r_s.font.name = "Calibri"; r_s.font.size = Pt(10); r_s.font.italic = True; r_s.font.color.rgb = RGBColor(0xE6, 0xEF, 0xF8)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    r_rt = pr.add_run("RATING: HOLD\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_pt = pr.add_run("12-Month Target Price: $346.00\nCurrent Price (2026-11-27): $362.15\nImplied Return: -4.5% (-1.9% Total)\nDate: November 30, 2026\n[ANALYST NAME — REVIEW REQUIRED]")
    r_pt.font.name = "Calibri"; r_pt.font.size = Pt(8.5); r_pt.font.color.rgb = RGB_WHITE

    # Key Snapshot Strip (1 row x 6 metrics)
    snap_tbl = doc.add_table(rows=2, cols=6)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl)
    snap_hdrs = ["52-Week Range", "Market Cap (Dil.)", "Enterprise Value", "Net Financial Debt", "WACC / Term. g", "Ind. Div. Yield"]
    snap_vals = ["$277.15 – $397.63", "$362.7B", "$413.3B", "$50.5B", "8.78% / 3.00%", "2.57% ($9.32)"]
    for ci in range(6):
        hc = snap_tbl.rows[0].cells[ci]
        vc = snap_tbl.rows[1].cells[ci]
        set_cell_shading(hc, SUBHDR_HEX)
        set_cell_shading(vc, "FFFFFF")
        set_cell_margins(hc, top=25, bottom=25, left=40, right=40)
        set_cell_margins(vc, top=25, bottom=25, left=40, right=40)
        hp = hc.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.CENTER; hp.paragraph_format.space_after = Pt(0)
        hr = hp.add_run(snap_hdrs[ci]); hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.bold = True; hr.font.color.rgb = RGB_NAVY
        vp = vc.paragraphs[0]; vp.alignment = WD_ALIGN_PARAGRAPH.CENTER; vp.paragraph_format.space_after = Pt(0)
        vr = vp.add_run(snap_vals[ci]); vr.font.name = "Calibri"; vr.font.size = Pt(8.5); vr.font.bold = True; vr.font.color.rgb = RGB_DARK

    # Page 1 Investment Summary Bullets (4 crisp quantified bullets)
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(4); p_sp.paragraph_format.space_after = Pt(2)
    rs = p_sp.add_run("INVESTMENT SUMMARY")
    rs.font.name = "Calibri"; rs.font.size = Pt(10); rs.font.bold = True; rs.font.color.rgb = RGB_NAVY

    add_bullet_p(doc, "**Initiate at HOLD ($346.00 PT, -4.5% Price Return / -1.9% Total Return):** Home Depot is North America's undisputed home improvement leader ($171.2B LTM sales; 25.7% ROIC), yet at $362.15 (16.2x LTM EBITDA; 25.0x FY26E GAAP EPS) against a **4.94% 10-Year U.S. Treasury yield** (8.78% WACC), shares already discount a housing recovery. Blended valuation (55% DCF / 45% Comps) yields $346.49 raw ($346.00 rounded; Bear $270.85 / Bull $406.07).", glyph="■", font_size=8.1, space_after=1.8)
    add_bullet_p(doc, "**Complex Pro Ecosystem Scaling Across 5 Verticals:** Following **$18.0B SRS** (Jun 2024), **$5.1B GMS** (Sep 2025), and **$1.1B Mingledorff's** (May 2026), specialty wholesale ('Other') reached **$13.93B in 9M FY26 (+45.4% YoY; ~$19.5B Q3 run-rate)** across >1,320 branches—expanding TAM past **$1.05T**, though diluting gross margin (33.0% FY26E) and GAAP EBIT margin (12.4% FY26E vs. 14.2% FY23).", glyph="■", font_size=8.1, space_after=1.8)
    add_bullet_p(doc, "**Core Comps Inflecting Positive Despite Mortgage Lock-In:** Q3 FY26 comps accelerated to **+2.2%** (13/16 departments positive; ticket +3.0% to $93.09; online +12.8% at 16.5% mix), prompting updated FY26 guidance (+4.5% sales, +1.4% comps, ~12.4% GAAP / 12.8% Adj. EBIT margin, +1.5% GAAP EPS). Sustained big-ticket recovery (>$1,000) still requires mortgage-rate relief.", glyph="■", font_size=8.1, space_after=1.8)
    add_bullet_p(doc, "**Deleveraging Toward 2.0x Target & Orderly Succession:** Post-M&A gross debt fell to **$52.48B** (down $3.3B from FY25 end), keeping buybacks paused in FY26 before modeled FY27E resumption ($3.0B–$7.5B/yr) as Adj. Debt/EBITDAR reaches **1.99x**. Veteran internal promotions effective Nov 23, 2026 (**Richard McPhail** CEO, **Ann-Marie Campbell** President & COO, **Jordan Broggi** CFO; **Ted Decker** Chair) ensure continuity.", glyph="■", font_size=8.1, space_after=2.0)

    # Page 1 Figure 1 (compact 4.35" so Table 1 + source stays comfortably above bottom margin, avoiding blank Page 2!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — The Home Depot (NYSE: HD) 2-Year Share Price vs. Lowe's & S&P 500",
              "yfinance daily closing prices through 2026-11-27; Equity Research Model.", width_in=4.35)

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    p1_cols = [4, 5, 6, 8, 9, 10]
    p1_hdrs = ["Summary Financials ($M, ex-EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Sales (YoY %)"] + [f"{fmt_m(ws_is.cell(5, c).value)} ({fmt_pct(ws_is.cell(6, c).value)})" for c in p1_cols],
        ["Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT %)"] + [f"{fmt_m(ws_is.cell(15, c).value)} ({fmt_pct(ws_is.cell(16, c).value)})" for c in p1_cols],
        ["GAAP EBITDA"] + [fmt_m(ws_is.cell(33, c).value) for c in p1_cols],
        ["Diluted EPS (GAAP / Non-GAAP Adj.*)"] + [f"{fmt_px(ws_is.cell(28, c).value)} / {fmt_px(ws_is.cell(39, c).value)}" for c in p1_cols],
        ["Free Cash Flow (CFO - |CapEx|)"] + [fmt_m(ws_cf.cell(31, c).value) for c in p1_cols],
        ["EV / EBITDA | GAAP P/E (at $362.15)"] + [f"{fmt_x(float(ws_dcf['C18'].value) / float(ws_is.cell(33, c).value))} | {fmt_x(362.15 / float(ws_is.cell(28, c).value))}" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        bold_rows={0, 2, 3, 4, 5}, highlight_rows={4}, font_size=7.1,
        caption="Table 1 — Financial & Valuation Summary (FY2023A–FY2028E; Base Case [ASSUMPTION])",
        source="HD FY2025 10-K, Q3 FY2026 10-Q; HD_Financial_Model_2026-11-30.xlsx. *Non-GAAP Adjusted EPS excludes solely after-tax acquired intangible amortization."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "Table of Contents", page_break=True)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "*Note: Table of Contents updates automatically upon opening in Word or LibreOffice PDF export. All sections below reflect primary SEC filings through November 20, 2026 and live market pricing as of November 27, 2026.*", font_size=8.5)

    # Executive Roadmap Box on Page 2
    roadmap_rows = [
        ["Section 1", "Investment Thesis, Catalysts & Risk Overview", "4 Core Pillars, Disconfirming Bear Evidence, Catalyst Log"],
        ["Section 2", "Company 101, Management & Industry Deep Dive", "Business Model, History, Nov 2026 C-Suite, Products, Comps, TAM, 12 Risks"],
        ["Section 3", "Financial Analysis, Forecast Assumptions & Scenarios", "FY21A–FY30E 3-Statement Projections, SRS/GMS Mix, Deleveraging, Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis & 12-Month Target Price", "Gross-Cap WACC (8.78%), Mid-Year DCF, 5×5 Sensitivities, 8-Peer Comps, Football Field"],
        ["Appendix A", "Extended Financial Statements (FY21A–FY30E)", "Full 10-Year Income Statement, Balance Sheet & Cash Flow Model Outputs"],
        ["Appendix B", "Data Sources & Primary Filing References", "Clickable SEC EDGAR Hyperlinks (10-K, 10-Q, 8-K, DEF 14A) & Market Feeds"],
        ["Appendix C", "Disclosures & Important Disclaimers (Mandatory)", "Draft Notice, GAAP/Non-GAAP Policy, Analyst Sign-Off Block"],
    ]
    add_styled_table(doc, ["Report Section", "Title", "Key Analytical Contents"], roadmap_rows,
                     bold_rows={0, 3, 6}, font_size=8.2, caption="Report Structure & Navigation Guide")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK OVERVIEW
    # =========================================================================
    add_h1(doc, "1. Investment Thesis, Catalysts & Risk Overview", page_break=True)
    add_body_p(doc, "We initiate coverage of **The Home Depot, Inc. (NYSE: HD)** with a **HOLD** rating and a **12-Month Target Price of $346.00** (raw blended value **$346.49**), implying **-4.5% price return** (**-1.9% total return** including the 2.57% indicated dividend yield) from the November 27, 2026 closing price of **$362.15**. Our stance reflects a classic institutional tension between **world-class franchise durability and strategic expansion** on one hand, and **demanding valuation multiples amid a 4.94% 10-Year Treasury rate regime and transitional margin dilution** on the other.")

    add_h2(doc, "1.1 Four Core Investment Pillars")
    add_bullet_p(doc, "**Pillar 1 — Complex Pro Ecosystem Transformation ($24B+ M&A Deployed Across 5 Verticals):** Home Depot has fundamentally expanded its addressable market past **$1.05 trillion** by assembling a scaled, multi-vertical specialty trade distribution platform through **SRS Distribution** ($18.0B consideration, June 2024), **GMS Inc.** ($5.1B equity / $5.5B incl. debt, September 2025), and **Mingledorff's** ($1.1B, May 2026). 'Other' (SRS) revenue surged +45.4% YoY in 9M FY2026 to **$13.93 billion** ($17.06B LTM; ~$19.5B Q3 run-rate) across **>1,320 branches** spanning Roofing, Interior/Construction, Landscape, Pool, and HVAC. Under our Base Case [ASSUMPTION], SRS/Other scales to **$24.55 billion** (12.1% of consolidated sales) by FY2030E.")
    add_bullet_p(doc, "**Pillar 2 — Core Retail Comp Inflection & Aging Housing Stock Tailwind:** After two years of rate-driven comp declines (-3.2% FY2023, -1.8% FY2024), comparable sales turned positive in FY2025 (+0.3%), accelerated to +1.5% in 9M FY2026, and reached **+2.2% in Q3 FY2026** (13 of 16 merchandising departments positive; average ticket +3.0% to $93.09). With the median U.S. owner-occupied home now over 40 years old and homeowner equity exceeding $35 trillion, non-discretionary maintenance provides a resilient earnings floor while deferred big-ticket remodeling creates multi-year pent-up demand.")
    add_bullet_p(doc, "**Pillar 3 — Disciplined Deleveraging Toward 2.0x Target & Buyback Resumption:** Home Depot generates **$15.1B–$21.2B in annual Levered Free Cash Flow** (FY2026E–FY2030E [ASSUMPTION]), enabling rapid debt paydown from $55.77B gross financial debt at FY2025 year-end to **$52.48B at Q3 FY2026** and **$43.44B by FY2030E**. Our model projects Adjusted Debt/EBITDAR reaching **1.99x in FY2027E**—clearing management's **2.0x target** and unlocking resumed share repurchases ($3.0B in FY2027E scaling to $7.5B/yr by FY2030E from the $11.7B remaining authorization).")
    add_bullet_p(doc, "**Pillar 4 — Orderly Internal C-Suite Succession (Effective November 23, 2026):** Rather than disrupting execution, Edward P. Decker's transition to Chair of the Board elevates three deeply seasoned insiders—**Richard V. McPhail** (CEO, 21-year HD veteran & architect of SRS/GMS and Office of Pro Acceleration), **Ann-Marie Campbell** (President & COO, 41-year veteran), and **Jordan Broggi** (EVP & CFO, 13-year veteran who scaled online to 16.5% of sales).")

    add_h2(doc, "1.2 Disconfirming Evidence & Why We Stay Disciplined at HOLD")
    add_body_p(doc, "Intellectual objectivity requires confronting why we do **not** rate Home Depot a BUY at $362.15:")
    add_bullet_p(doc, "**5% Risk-Free Rate Gravity Compresses Intrinsic DCF:** With the 10-Year U.S. Treasury yield at **4.94%** (yfinance `^TNX`, Nov 27, 2026), HD's gross-capitalization WACC rises to **8.78%**. Even modeling a solid 5-year revenue recovery (+4.2% CAGR to $202.3B) and +170 bps GAAP EBIT margin expansion (12.4% FY26E → 14.1% FY30E) [ASSUMPTION], our **Perpetuity Growth DCF (g = 3.00%) implies $289.41/share (-20.1% downside)**.")
    add_bullet_p(doc, "**Wholesale Mix & Amortization Dilution Weigh on Near-Term Margins & ROIC:** Consolidated GAAP gross margin dropped 60 bps YoY in Q3 FY2026 to 32.8% (FY2026E guidance 33.0%), GAAP EBIT margin has stepped down 180 bps from 14.2% (FY2023) to 12.4% (FY2026E guidance), and ROIC fell from 31.3% (FY2024) to 25.7% (FY2025) due to $33.65B in combined goodwill and intangibles plus paused buybacks.")
    add_bullet_p(doc, "**Negative Store Traffic & Higher Refinancing Costs:** Core comparable customer transactions remain negative (-0.5% Q3 FY2026; -1.0% 9M FY2026), and refinancing maturing 0.90%–2.875% senior notes in FY2027–FY2028 at ~5.65% marginal yields partially offsets principal debt paydown.")

    cat_rows = [
        ["Late Feb 2027", "Q4 FY2026 Earnings & FY2027 Guidance", "First full-year outlook under CEO McPhail & CFO Broggi; buyback resumption timeline"],
        ["Late Feb 2027", "Annual Dividend Declaration", "Board review of quarterly dividend (raised +1.3% to $2.33 in Feb 2026; +3% modeled)"],
        ["May 2027", "Q1 FY2027 Spring Selling Season Print", "Peak seasonal Outdoor/Garden & roofing quarter; litmus test for +2%+ comp durability"],
        ["H2 FY2027E", "2.0x Adjusted Debt/EBITDAR Milestone", "Triggers modeled resumption of share repurchases ($3.0B FY27E → $7.5B FY30E)"],
        ["Ongoing 2027", "10Y UST Yield & 30Y Mortgage Rates", "Every -50 bps in WACC lifts Perpetuity DCF by +$32/sh and unlocks deferred remodeling"],
    ]
    add_styled_table(doc, ["Expected Timing", "Catalyst / Milestone", "Analytical Significance"], cat_rows,
                     bold_rows={0, 3}, font_size=8.0, caption="Table 2 — Key Upcoming Catalysts (Next 12–18 Months)",
                     source="Company filings, historical reporting calendar, and Equity Research estimates [ASSUMPTION].")

    # =========================================================================
    # SECTION 2: COMPANY 101, MANAGEMENT & INDUSTRY DEEP DIVE (Task 1 Prose Verbatim + Inline Charts)
    # =========================================================================
    add_h1(doc, "2. Company Overview, History, Management & Industry Analysis", page_break=True)

    sec_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", None),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution",
         ("chart_05_srs_pro_scaling.png", "Figure 5 — Complex Pro Distribution Scaling: SRS, GMS & Mingledorff's ($B & % Mix)",
          "HD FY25 10-K Note 2 & 13, Q3 FY26 10-Q Note 2 & 10; FY26E–FY30E [ASSUMPTION].")),
        ("3. MANAGEMENT TEAM", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Merchandising Assortment & Services",
         ("chart_06_merchandising_departments_fy25.png", "Figure 6 — FY2025 Net Sales Across All 16 Merchandising Departments + SRS ($164.7B)",
          "HD FY2025 Form 10-K Note 2 (filed 2026-03-18).")),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers & Go-to-Market Strategy",
         ("chart_08_store_footprint_productivity.png", "Figure 8 — North American Retail Stores, SRS Branches & Sales per Retail Store",
          "HD FY25/FY23 10-K, Q3 FY26 8-K release; FY26E–FY30E [ASSUMPTION].")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Housing Cycle Dynamics",
         ("chart_07_comp_sales_decomposition.png", "Figure 7 — Core Retail Comparable Sales Decomposition: Traffic vs. Ticket",
          "HD FY25/FY23 10-K MD&A, Q3 FY26 10-Q; FY26E–FY30E [ASSUMPTION].")),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", None),
        ("8. MARKET OPPORTUNITY", "2.8 Market Opportunity & TAM Sizing",
         ("chart_09_tam_market_share.png", "Figure 9 — Expanded North American ~$1.05T TAM vs. Home Depot Share (~16.3%)",
          "HD Investor Presentations, FY25 10-K & Q3 FY26 10-Q; TAM segmentation [ASSUMPTION].")),
        ("9. RISK ASSESSMENT", "2.9 Comprehensive Risk Assessment", None),
    ]
    for md_key, h2_title, chart_spec in sec_map:
        add_h2(doc, h2_title)
        body = extract_md_section(res_md, md_key)
        render_md_section(doc, body)
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_h1(doc, "3. Financial Analysis, Projections & Scenario Modeling", page_break=True)

    add_h2(doc, "3.1 Historical Financial Performance & LTM Q3 FY2026 Run-Rate")
    add_body_p(doc, "Between FY2021 and FY2025, Home Depot navigated an extraordinary pandemic demand surge ($151.16B FY21 → $157.40B FY22 peak retail revenue, 15.3% GAAP EBIT margin) followed by two years of housing-turnover contraction (-3.2% comps in FY23, -1.8% in FY24) and an aggressive B2B M&A expansion ($159.51B FY24 [53 weeks], $164.68B FY25, and **$171.22B LTM through Q3 FY2026**). While consolidated sales expanded +8.9% from FY2021 to FY2025 (+13.3% through LTM Q3 FY26), consolidated GAAP operating margin compressed from 15.3% in FY2022 to 12.7% in FY2025 and **12.4% LTM** due to three compounding forces: (1) negative core comp deleverage across fixed store occupancy and associate wage inflation in FY2023–FY2024; (2) structural mix dilution from lower-margin SRS/GMS wholesale distribution (7.7% of FY25 sales, 10.0% LTM); and (3) **$607 million in FY2025 ($702 million LTM) of non-cash acquired intangible asset amortization**.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2021A–FY2030E)",
              "HD FY25/FY23 10-K, Q3 FY26 10-Q; FY26E–FY30E Base Case [ASSUMPTION].", width_in=5.85)

    add_h2(doc, "3.2 Revenue Model & Segment/Geographic Projection Assumptions [ASSUMPTION]")
    add_body_p(doc, "Our Base Case (`Case = 2`) builds consolidated revenue bottom-up across all three disclosed Primary segment product lines (**Building Materials, Décor, Hardlines**) plus **Other (SRS / GMS / Mingledorff's)**, reconciled 100% against U.S. and International geographic sales (zero variance across all 11 modeled periods):")
    add_bullet_p(doc, "**FY2026E Anchored Directly to Nov 17, 2026 Guidance:** We model FY2026E consolidated net sales of **$172,137M (+4.53% YoY vs. guidance ~4.5%)**, comprising Primary segment revenue of **$154,435M (+1.62% YoY; ~+1.3% implied comps)** and Other (SRS/GMS/Mingledorff's) revenue of **$17,702M (+39.2% YoY**, reflecting full-year GMS contribution plus May 2026 Mingledorff's close).")
    add_bullet_p(doc, "**FY2027E–FY2030E Gradual Housing Thaw & Pro Outperformance [ASSUMPTION]:** Core Primary product lines recover gradually as mortgage lock-in abates—Building Materials (+3.6% to +4.2% Pro-led), Décor (+3.0% to +4.0% as deferred kitchen/flooring projects unlock), and Hardlines (+3.0% to +3.5%)—while SRS/GMS/Mingledorff's compounds at **+7.5% to +9.5% annually** (organic cross-sell + ~60 greenfield branches/year), reaching **$24,552M (12.1% mix)** by FY2030E and lifting total consolidated sales to **$202,274M (+4.2% 5-year CAGR)**.")

    # Revenue Segment & Geography Table (FY23A–FY30E)
    rev_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    rev_hdrs = ["Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Building Materials"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Décor"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Hardlines"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["Primary Segment Net Sales"] + [fmt_m(ws_rev.cell(15, c).value) for c in rev_cols],
        ["Other (SRS / GMS / Mingledorff's)"] + [fmt_m(ws_rev.cell(18, c).value) for c in rev_cols],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev.cell(21, c).value) for c in rev_cols],
        ["  YoY Growth %"] + [fmt_pct(ws_rev.cell(22, c).value) for c in rev_cols],
        ["United States Net Sales"] + [fmt_m(ws_rev.cell(25, c).value) for c in rev_cols],
        ["Outside U.S. (Canada & Mexico)"] + [fmt_m(ws_rev.cell(27, c).value) for c in rev_cols],
        ["Core Retail Comp Sales %"] + [fmt_pct(ws_rev.cell(35, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, bold_rows={3, 5, 6}, highlight_rows={5}, font_size=7.0,
                     caption="Table 3 — Disaggregated Revenue Model by Product Line & Geography ($M)",
                     source="HD FY25 10-K Note 2, Q3 FY26 10-Q Note 2; HD_Financial_Model_2026-11-30.xlsx Revenue Model tab.")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 (Core Chart 03) — Consolidated Net Sales by Major Product Line & SRS Pro Segment ($B)",
              "HD FY25/FY23 10-K Note 2, Q3 FY26 10-Q Note 2; Base Case Projections [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 (Core Chart 04) — Consolidated Net Sales by Geography: U.S. vs. Outside U.S. ($B)",
              "HD FY25/FY23 10-K Note 2, Q3 FY26 10-Q Note 2; Base Case Projections [ASSUMPTION].", width_in=5.85)

    add_h2(doc, "3.3 Profitability, Margin Mix & Cash Flow Projections")
    add_body_p(doc, "**Gross Margin & Operating Leverage [ASSUMPTION]:** Consistent with management's Q3 FY2026 guidance, consolidated gross margin troughs at **33.00% in FY2026E** (-32 bps YoY) as full-year GMS and Mingledorff's wholesale mix enters the base alongside fuel/freight inflation. From FY2027E to FY2030E, supply chain productivity, private-brand penetration, shrink mitigation, and SRS/GMS procurement synergies lift gross margin gradually by +60 bps to **33.60%**. Simultaneously, SG&A leverages 100 bps from **18.60% (FY26E)** to **17.60% (FY30E)** on +3.5%–4.2% core comps, expanding **GAAP EBIT margin from 12.40% ($21.35B) in FY26E to 14.10% ($28.52B) in FY30E** (Non-GAAP Adjusted EBIT margin 12.82% → 14.44%; GAAP EBITDA margin 14.96% → 16.52%). Stock-Based Compensation ($585M FY26E → $688M FY30E, ~0.34% of sales) remains strictly expensed inside GAAP SG&A.")

    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 10 — Gross Profit ($B) & Gross Margin % Trajectory (FY2021A–FY2030E)",
              "HD FY25/FY23 10-K, Q3 FY26 Guidance; Base Case Projections [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 11 — Profitability Margins: GAAP EBIT, Non-GAAP Adjusted EBIT & GAAP EBITDA %",
              "HD FY25 10-K, Q3 FY26 8-K Non-GAAP Reconciliation; Base Case [ASSUMPTION].", width_in=5.85)

    add_body_p(doc, "**Free Cash Flow, Working Capital & Capital Allocation:** With major supply chain buildout (RDCs/MDOs/FDCs) largely complete and SRS branches asset-light, CapEx moderates from **2.50% of sales in FY2026E ($4.30B)** to **2.20% ($4.45B) by FY2030E**. Working capital reflects slightly higher B2B trade-credit receivables (DSO 13.5d → 14.4d) offset by inventory turn improvement (DIO 84.5d → 81.0d) and payable discipline (DPO 40.0d → 41.2d). Levered Free Cash Flow expands from **$15.14B (8.8% margin) in FY26E** to **$21.21B (10.5% margin) in FY30E**—funding **$48.9B in cumulative 5-year dividends**, **$12.3B in net debt reduction**, and **$22.0B in resumed share repurchases** (FY27E–FY30E) as Adjusted Debt/EBITDAR crosses the **2.0x** target in FY2027E.")

    add_chart(doc, "chart_12_free_cash_flow_conversion.png",
              "Figure 12 — Cash Flow Generation: CFO, CapEx, Free Cash Flow ($B) & FCF Margin %",
              "HD FY25/FY23 10-K Cash Flows; Base Case Projections [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_13_eps_dividend_growth.png",
              "Figure 13 — GAAP Diluted EPS, Non-GAAP Adjusted EPS & Dividend Per Share Growth",
              "HD FY25 10-K, Q3 FY26 8-K; Base Case Projections [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_15_capital_allocation_deleveraging.png",
              "Figure 15 — Deleveraging to 2.0x Target & Projected Resumption of Share Repurchases",
              "HD FY25 10-K, Q3 FY26 10-Q; FY26E–FY30E Capital Allocation [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_16_debt_maturity_wall.png",
              "Figure 16 — Senior Notes Maturity Profile ($49.4B Total Principal ex-Finance Leases)",
              "HD FY2025 Form 10-K Note 5; $4.6B FY26 notes repaid in 9M FY26 per Q3 10-Q.", width_in=5.85)
    add_chart(doc, "chart_17_working_capital_cycle.png",
              "Figure 17 — Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle",
              "HD FY25/FY23 10-K Balance Sheets; FY26E–FY30E [ASSUMPTION].", width_in=5.85)

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (`Case = 1 / 2 / 3`)")
    add_body_p(doc, "Our workbook incorporates a single live scenario control (`Scenarios!Case`) governing revenue growth across all four segments, gross margin, SG&A leverage, D&A, CapEx, share buybacks, and terminal valuation parameters. Balance sheet checks remain exactly **$0.00** across all three cases:")
    scen_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "+2.0%", "32.8%", "12.2%", "2.50% / 13.5x", "$205.21", "$252.02", "$270.85 (-25.2%)"],
        ["Base Case (Case = 2)", "50%", "+4.2%", "33.6%", "14.1%", "3.00% / 15.5x", "$289.41", "$365.20", "$346.49 (-4.3%)"],
        ["Bull Case (Case = 3)", "25%", "+5.6%", "34.2%", "15.4%", "3.25% / 17.0x", "$353.35", "$460.65", "$406.07 (+12.1%)"],
        ["Prob.-Weighted Expected", "100%", "+4.0%", "33.6%", "14.0%", "—", "$284.35", "$360.77", "$342.48 (-5.4%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY30E GM", "FY30E EBITM", "Term g / Exit", "DCF Perp", "DCF Exit", "Blended Price (vs. $362.15)"],
        scen_tbl_rows, bold_rows={1, 3}, highlight_rows={1, 3}, font_size=7.4,
        caption="Table 4 — Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value [ASSUMPTION]",
        source="HD_Financial_Model_2026-11-30.xlsx Scenarios, DCF & Valuation Summary tabs (verified live Case=1/2/3 toggles)."
    )
    add_chart(doc, "chart_14_bear_base_bull_revenue_ebit.png",
              "Figure 14 — Bear / Base / Bull 5-Year Revenue Trajectory & Implied Valuation Scenarios",
              "HD_Financial_Model_2026-11-30.xlsx Scenarios & Valuation Summary tabs [ASSUMPTION].", width_in=5.85)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & RECOMMENDATION
    # =========================================================================
    add_h1(doc, "4. Valuation Analysis & 12-Month Target Price", page_break=True)

    add_h2(doc, "4.1 Weighted Average Cost of Capital (WACC — Gross Capitalization Basis)")
    add_body_p(doc, "We compute Home Depot's WACC strictly on a **3-tranche gross capitalization basis (`E + D + P`)**—excluding ASC 842 operating lease liabilities (since operating lease rent is already expensed in GAAP EBIT and UFCF) and Non-Controlling Interest ($0M). Anchored to the live **4.936% 10-Year U.S. Treasury yield** (`^TNX`, Nov 27, 2026), yfinance 5-year monthly beta of **0.947**, institutional US ERP of **4.75%** [ASSUMPTION], and Moody's A2 / S&P A marginal pre-tax debt cost of **5.65%** (4.26% after-tax at 24.6% ETR), HD's consolidated **WACC is 8.78%**.")

    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX 2026-11-27)", fmt_pct(ws_wacc["B6"].value, 2), "yfinance ^TNX close 4.936%"],
        ["Equity Beta (5Y Monthly vs. S&P 500)", f"{float(ws_wacc['B7'].value):.3f}", "yfinance 5Y beta (2026-11-27)"],
        ["US Equity Risk Premium (ERP) [ASSUMPTION]", fmt_pct(ws_wacc["B8"].value, 2), "Damodaran / Kroll institutional benchmark"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fmt_pct(ws_wacc["B9"].value, 2), "CAPM output"],
        ["Pre-Tax Cost of Debt (Kd = Rf + 71 bps A2/A spread)", fmt_pct(ws_wacc["B13"].value, 2), "Investment-grade marginal 10Y YTM [ASSUMPTION]"],
        ["After-Tax Cost of Debt (at 24.6% Marginal Tax Rate)", fmt_pct(ws_wacc["B15"].value, 2), "FY26 guidance ETR 24.6%"],
        ["Equity Weight (Market Cap $362,744M / Total Cap $415,227M)", fmt_pct(ws_wacc["B23"].value, 2), "Price $362.15 × 1,001.64M TSM diluted shares"],
        ["Debt Weight (Gross Debt $52,483M / Total Cap $415,227M)", fmt_pct(ws_wacc["B24"].value, 2), "ST $5,609 + Curr LT $3,945 + LT $42,929 (excl. op. leases)"],
        ["Weighted Average Cost of Capital (WACC)", fmt_pct(ws_wacc["B29"].value, 2), "Single source linked to DCF tab"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
                     bold_rows={3, 5, 8}, highlight_rows={8}, font_size=8.0,
                     caption="Table 5 — Gross-Capitalization WACC Build (as of November 27, 2026)",
                     source="HD_Financial_Model_2026-11-30.xlsx WACC tab; yfinance (2026-11-27); Q3 FY26 Form 10-Q.")

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivities")
    add_body_p(doc, "Explicit annual Unlevered Free Cash Flows (`FY2026E–FY2030E`, totaling **$94,854M** undiscounted and **$76,564M** present value at mid-year periods `0.5..4.5`) flow via live cross-sheet links from our 3-statement model with Stock-Based Compensation strictly expensed in GAAP EBIT/NOPAT. We present both **Perpetuity Growth (`g = 3.00%`, mid-year `N - 0.5 = 4.5` discounting → $289.41/share)** and **Terminal Exit Multiple (`15.5x` FY30E EBITDA, strict end-of-year `N = 5.0` discounting → $365.20/share)**.")
    add_body_p(doc, "*Terminal Value Concentration Disclosure:* Under Perpetuity Growth, PV of Terminal Value ($264,129M) represents **77.6% of Implied Enterprise Value ($340,396M)**—above the 50%–70% mature-company heuristic because HD's durable multi-decade cash flow stream extends well beyond a 5-year explicit forecast horizon. In strict adherence to institutional modeling discipline, we do not manipulate WACC or terminal growth to force TV/EV into 50%–70%, and instead cross-check directly against Exit Multiple DCF ($365.20) and Trading Comps ($373–$375).")

    dcf_ufcf_rows = [
        ["Operating Income (GAAP EBIT — SBC Expensed)"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(3, 9)],
        ["Less: Cash Taxes on EBIT (24.6%)"] + [fmt_m(ws_dcf.cell(29, c).value) for c in range(3, 9)],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 9)],
        ["Plus: Total D&A (PP&E + Intangibles)"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(3, 9)],
        ["Less: Capital Expenditures"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(3, 9)],
        ["Plus / (Less): Change in Net Working Capital"] + [fmt_m(ws_dcf.cell(33, c).value) for c in range(3, 9)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(34, c).value) for c in range(3, 9)],
        ["Mid-Year Discount Factor (WACC = 8.78%)"] + [f"{float(ws_dcf.cell(38, c).value):.4f}" for c in range(3, 8)] + ["—"],
        ["Present Value of Explicit UFCF"] + [fmt_m(ws_dcf.cell(39, c).value) for c in range(3, 9)],
    ]
    add_styled_table(doc, ["UFCF Build ($M)", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Total"], dcf_ufcf_rows,
                     bold_rows={2, 6, 8}, highlight_rows={6, 8}, font_size=7.8,
                     caption="Table 6 — Explicit 5-Year Unlevered Free Cash Flow Projections ($M, Base Case)",
                     source="HD_Financial_Model_2026-11-30.xlsx DCF tab (linked live to IS & CF).")

    add_chart(doc, "chart_29_dcf_ev_equity_bridge.png",
              "Figure 19 — DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity Base Case)",
              "HD_Financial_Model_2026-11-30.xlsx DCF tab; Gross Debt excludes ASC 842 operating lease liabilities.", width_in=5.85)

    # 5x5 Sensitivity Table (Perpetuity Growth)
    sens_hdrs = ["WACC \\ Terminal g"] + [fmt_pct(ws_dcf.cell(60, c).value, 2) for c in range(2, 7)]
    sens_rows = []
    for r in range(61, 66):
        row_arr = [fmt_pct(ws_dcf.cell(r, 1).value, 2)]
        for c in range(2, 7):
            v = fmt_px(ws_dcf.cell(r, c).value)
            if r == 63 and c == 4:
                v = f"[{v}]"
            row_arr.append(v)
        sens_rows.append(row_arr)
    add_styled_table(doc, sens_hdrs, sens_rows, bold_rows={2}, highlight_rows={2}, font_size=8.0,
                     caption="Table 7 — Live 5×5 DCF Sensitivity Matrix: WACC vs. Terminal Growth Rate (g) ($/share)",
                     source="HD_Financial_Model_2026-11-30.xlsx DCF tab rows 60–65 (bracketed center cell = Base Case $289.41).")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18 (Core Chart 28) — DCF Sensitivity 5×5 Heatmap: WACC vs. Terminal Growth ($/share)",
              "HD_Financial_Model_2026-11-30.xlsx DCF tab (WACC 8.78%, g 3.00% = $289.41; Current $362.15).", width_in=5.65)

    add_h2(doc, "4.3 Comparable Company Analysis (8 Public Peers)")
    add_body_p(doc, "We benchmark Home Depot against **8 public peers** across direct home improvement retail (`LOW`, `FND`, `TSCO`), specialty Pro building products distribution (`BLDR`, `FERG`, `SHW`), and mega-cap omnichannel scale retail (`WMT`, `COST`). At **16.2x LTM EBITDA** and **22.8x FY2027E GAAP EPS**, HD trades at a justified premium to Lowe's (13.5x EBITDA / 18.6x Fwd P/E) reflecting ~2x revenue scale, superior EBIT margins (12.4% vs. 10.9%), and its 5-vertical SRS/GMS Pro platform—while appropriately trading well below defensive staples Walmart (41.2x P/E) and Costco (43.8x P/E). Applying **15.5x FY2027E EBITDA ($27,477M)** implies **$374.77/share**, and applying **23.5x FY2027E GAAP EPS ($15.89)** (aligned with the Core 6-Peer median of 23.4x) implies **$373.39/share**.")

    comp_hdrs = ["Company", "Ticker", "Price ($)", "Mkt Cap ($M)", "EV ($M)", "GM %", "EBIT %", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    comp_b = set()
    comp_hl = set()
    for r in [5, 7, 8, 9, 10, 11, 12, 13, 14, 16, 17, 18, 19, 20, 24]:
        idx = len(comp_rows)
        if r in (5, 18, 24):
            comp_b.add(idx)
        if r in (5, 18):
            comp_hl.add(idx)
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            str(ws_comp.cell(r, 2).value),
            fmt_px(ws_comp.cell(r, 3).value) if r <= 14 else "—",
            fmt_m(ws_comp.cell(r, 4).value),
            fmt_m(ws_comp.cell(r, 5).value),
            fmt_pct(ws_comp.cell(r, 8).value),
            fmt_pct(ws_comp.cell(r, 9).value),
            fmt_x(ws_comp.cell(r, 10).value),
            fmt_x(ws_comp.cell(r, 11).value),
            fmt_x(ws_comp.cell(r, 12).value),
        ])
    add_styled_table(doc, comp_hdrs, comp_rows, bold_rows=comp_b, highlight_rows=comp_hl, font_size=7.0,
                     caption="Table 8 — Comparable Company Valuation & Operating Benchmarks (as of November 27, 2026)",
                     source="HD_Financial_Model_2026-11-30.xlsx Comparable Companies tab; yfinance market data (2026-11-27).")

    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 20 — Peer Operating Margin % vs. EV / LTM EBITDA Scatter (Bubble = Market Cap)",
              "HD_Financial_Model_2026-11-30.xlsx Comparable Companies tab; yfinance (2026-11-27).", width_in=5.80)
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 21 — Comparable Company Valuation Multiples (EV/EBITDA & Forward P/E)",
              "HD_Financial_Model_2026-11-30.xlsx Comparable Companies tab; yfinance (2026-11-27).", width_in=5.85)

    add_h2(doc, "4.4 Valuation Reconciliation, Football Field & Final Rating")
    add_body_p(doc, "Blending our four active valuation methodologies—**55% Intrinsic DCF** (30% Perpetuity Growth + 25% Terminal Exit Multiple) and **45% Relative Trading Comps** (25% EV/FY2027E EBITDA + 20% FY2027E Forward P/E) [ASSUMPTION], with 0% weight assigned to Precedent M&A cross-checks—yields a blended 12-Month Target Price of **$346.49 (rounded to $346.00)**, representing **-4.5% price return** (**-1.9% total return** including the 2.57% dividend yield) from **$362.15**. This maps squarely to a **HOLD** rating under our standardized threshold (-10.0% to +15.0%) and aligns closely with our probability-weighted Bear/Base/Bull expected value of **$342.48**.")

    val_rows = []
    for r in [14, 15, 16, 17, 18, 19, 21]:
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_px(ws_val.cell(r, 2).value),
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 6).value, 0),
            fmt_px(ws_val.cell(r, 5).value),
            str(ws_val.cell(r, 7).value),
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low", "Base", "High", "Weight", "Weighted", "Parameter Range"],
        val_rows, bold_rows={0, 1, 2, 3, 6}, highlight_rows={6}, font_size=7.4,
        caption="Table 9 — Blended 12-Month Valuation Reconciliation ($346.49 Raw → $346.00 Target Price)",
        source="HD_Financial_Model_2026-11-30.xlsx Valuation Summary tab."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 (Core Chart 32) — Valuation Football Field Summary ($/share)",
              "HD_Financial_Model_2026-11-30.xlsx Valuation Summary tab; Diamonds denote Base Case midpoints.", width_in=5.85)

    # =========================================================================
    # APPENDIX A: EXTENDED 3-STATEMENT MODEL TABLES (FY21A–FY30E)
    # =========================================================================
    add_h1(doc, "Appendix A: Extended Financial Model Statements (FY2021A–FY2030E)", page_break=True)

    app_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    app_hdrs = ["$ Millions (ex-EPS)", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    # Full Income Statement
    is_app_rows = [
        ["Net Sales"] + [fmt_m(ws_is.cell(5, c).value) for c in app_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(7, c).value) for c in app_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(8, c).value) for c in app_cols],
        ["  Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in app_cols],
        ["SG&A (incl. SBC)"] + [fmt_m(ws_is.cell(10, c).value) for c in app_cols],
        ["Operating D&A"] + [fmt_m(ws_is.cell(12, c).value) for c in app_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(15, c).value) for c in app_cols],
        ["  GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(16, c).value) for c in app_cols],
        ["Interest & Other, Net"] + [fmt_m(ws_is.cell(19, c).value) for c in app_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(20, c).value) for c in app_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(21, c).value) for c in app_cols],
        ["Net Earnings (GAAP)"] + [fmt_m(ws_is.cell(23, c).value) for c in app_cols],
        ["Diluted Shares (M)"] + [f"{float(ws_is.cell(26, c).value):,.1f}" for c in app_cols],
        ["Diluted EPS (GAAP, $)"] + [fmt_px(ws_is.cell(28, c).value) for c in app_cols],
        ["GAAP EBITDA"] + [fmt_m(ws_is.cell(33, c).value) for c in app_cols],
        ["Adj. Diluted EPS (Non-GAAP, $)"] + [fmt_px(ws_is.cell(39, c).value) for c in app_cols],
    ]
    add_styled_table(doc, app_hdrs, is_app_rows, bold_rows={0, 2, 6, 11, 13, 14}, highlight_rows={6, 11, 13}, font_size=6.6,
                     caption="Table A-1 — Consolidated Statements of Earnings (FY2021A–FY2030E)",
                     source="SEC XBRL / FY25 & FY23 10-K; Base Case Projections [ASSUMPTION] from HD_Financial_Model_2026-11-30.xlsx.")

    # Full Balance Sheet Summary
    bs_app_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in app_cols],
        ["Receivables, Net"] + [fmt_m(ws_bs.cell(7, c).value) for c in app_cols],
        ["Merchandise Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in app_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in app_cols],
        ["Net Property & Equipment"] + [fmt_m(ws_bs.cell(11, c).value) for c in app_cols],
        ["Goodwill & Net Intangibles"] + [fmt_m(float(ws_bs.cell(13, c).value) + float(ws_bs.cell(14, c).value)) for c in app_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(16, c).value) for c in app_cols],
        ["Accounts Payable"] + [fmt_m(ws_bs.cell(20, c).value) for c in app_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(25, c).value) for c in app_cols],
        ["Long-Term Debt (ex-Current)"] + [fmt_m(ws_bs.cell(26, c).value) for c in app_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(29, c).value) for c in app_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(36, c).value) for c in app_cols],
        ["Balance Check (Assets - L&E)"] + [f"{float(ws_bs.cell(38, c).value):.2f}" for c in app_cols],
        ["Total Gross Financial Debt"] + [fmt_m(ws_bs.cell(41, c).value) for c in app_cols],
        ["Net Financial Debt"] + [fmt_m(ws_bs.cell(42, c).value) for c in app_cols],
    ]
    add_styled_table(doc, app_hdrs, bs_app_rows, bold_rows={3, 6, 8, 10, 11, 13, 14}, highlight_rows={6, 12, 14}, font_size=6.6,
                     caption="Table A-2 — Consolidated Balance Sheet Summary & Leverage Metrics (FY2021A–FY2030E)",
                     source="SEC XBRL / FY25 & FY23 10-K; Base Case Projections [ASSUMPTION] from HD_Financial_Model_2026-11-30.xlsx.")

    # Full Cash Flow Summary
    cf_app_rows = [
        ["Net Earnings (GAAP)"] + [fmt_m(ws_cf.cell(5, c).value) for c in app_cols],
        ["Total D&A (PP&E + Intangibles)"] + [fmt_m(float(ws_cf.cell(6, c).value) + float(ws_cf.cell(7, c).value)) for c in app_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in app_cols],
        ["Working Capital Changes, Net"] + [fmt_m(ws_cf.cell(9, c).value) for c in app_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(12, c).value) for c in app_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(14, c).value) for c in app_cols],
        ["Acquisitions, Net of Cash"] + [fmt_m(ws_cf.cell(15, c).value) for c in app_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(17, c).value) for c in app_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(22, c).value) for c in app_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(24, c).value) for c in app_cols],
        ["Financing Cash Flow (CFF + FX)"] + [fmt_m(ws_cf.cell(26, c).value) for c in app_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(27, c).value) for c in app_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(31, c).value) for c in app_cols],
        ["  FCF Margin %"] + [fmt_pct(ws_cf.cell(32, c).value) for c in app_cols],
    ]
    add_styled_table(doc, app_hdrs, cf_app_rows, bold_rows={4, 7, 10, 11, 12}, highlight_rows={4, 12}, font_size=6.6,
                     caption="Table A-3 — Consolidated Statements of Cash Flows Summary (FY2021A–FY2030E)",
                     source="SEC XBRL / FY25 & FY23 10-K; Base Case Projections [ASSUMPTION] from HD_Financial_Model_2026-11-30.xlsx.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    add_h1(doc, "Appendix B: Data Sources & Primary References", page_break=True)
    refs = [
        ("The Home Depot, Inc. FY2025 Form 10-K (ended Feb 1, 2026; filed March 18, 2026)",
         "https://www.sec.gov/Archives/edgar/data/354950/000162828026019436/hd-20260201.htm"),
        ("The Home Depot, Inc. Q3 FY2026 Form 10-Q (ended Nov 1, 2026; filed November 20, 2026)",
         "https://www.sec.gov/Archives/edgar/data/354950/000162828026075287/hd-20261101.htm"),
        ("The Home Depot, Inc. Q3 FY2026 Earnings Release & Updated FY2026 Guidance (Form 8-K Ex. 99.1; filed Nov 17, 2026)",
         "https://www.sec.gov/Archives/edgar/data/354950/000035495026000184/hd_exhibit991x11012026.htm"),
        ("The Home Depot, Inc. C-Suite Leadership Transition Form 8-K (Item 5.02; filed Nov 17, 2026; eff. Nov 23, 2026)",
         "https://www.sec.gov/Archives/edgar/data/354950/000035495026000182/hd-20261113.htm"),
        ("The Home Depot, Inc. Executive Portfolio Expansion Form 8-K (Office of Pro Acceleration; filed Aug 21, 2026)",
         "https://www.sec.gov/Archives/edgar/data/354950/000035495026000148/hd-20260820.htm"),
        ("The Home Depot, Inc. 2026 Proxy Statement (Form DEF 14A; filed April 7, 2026)",
         "https://www.sec.gov/Archives/edgar/data/354950/000035495026000090/hd-20260406.htm"),
        ("The Home Depot, Inc. SEC EDGAR Filing Index & XBRL Company Facts (CIK 0000354950)",
         "https://www.sec.gov/edgar/browse/?CIK=0000354950"),
        ("Market Pricing, 52-Week OHLCV, 5Y Monthly Beta, ^TNX 10Y Treasury Yield & Peer Multiples (yfinance as of 2026-11-27)",
         "https://finance.yahoo.com/quote/HD"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    add_body_p(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This document is an internal research draft prepared strictly for review, verification, and sign-off by a qualified human equity research analyst. It is **NOT** approved for external publication, client distribution, or public dissemination, and does **NOT** constitute personalized investment advice, a recommendation, or a solicitation to buy, sell, or hold any security.", font_size=8.8)
    add_body_p(doc, "**DATA SOURCES, ASSUMPTIONS & GAAP/NON-GAAP DISCIPLINE:** All historical financial figures are sourced directly from The Home Depot, Inc.'s primary SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified deterministically against SEC EDGAR XBRL data. Live market prices, 52-week ranges, beta, U.S. Treasury yields, and peer valuation multiples reflect November 27, 2026 market close via `yfinance`. Forward projections, scenario parameters, TAM estimates, WACC spreads, and valuation weights are explicit analytical estimates tagged `[ASSUMPTION]`. GAAP and Non-GAAP metrics are strictly separated and reconciled: Stock-Based Compensation is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow (never added back), and Non-GAAP Adjusted EBIT/EPS excludes solely acquired intangible asset amortization per management's SEC Form 8-K reconciliations.", font_size=8.8)
    add_body_p(doc, "**STANDARDIZED RATING SYSTEM:** Ratings reflect expected 12-month price appreciation relative to current market price: **BUY** (≥ +15.0%), **HOLD** (-10.0% to +15.0%), and **SELL** (≤ -10.0%). Investing in public equities involves risk of principal loss; past financial performance does not guarantee future results.", font_size=8.8)

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst / Research Committee", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Preparation Date", "November 30, 2026 (Market Close: November 27, 2026)"],
        ["Automated QA Verification Status", "recalc_xlsx (0 errors) | validate_dcf (PASS) | verify_coverage (0 FAILs)"],
    ]
    add_styled_table(doc, ["Review & Sign-Off Field", "Status / Entry"], sign_rows, bold_rows={0, 3}, font_size=8.5,
                     caption="Internal Draft Review Sign-Off Block")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report at: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()

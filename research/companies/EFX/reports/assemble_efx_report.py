#!/usr/bin/env python3
"""
Equifax Inc. (NYSE: EFX) — Institutional Initiating Coverage Report Assembler (Task 5)
Assembles research/companies/EFX/reports/EFX_Initiation_Report_2026-11-30.docx
directly from:
  - EFX_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice recalculated)
  - EFX_Research_Document_2026-11-30.md (parsed cleanly -> zero raw markdown tokens)
  - EFX_Valuation_Analysis_2026-11-30.md & thesis.md
  - 20 institutional 300 DPI PNG charts in research/companies/EFX/reports/charts/
"""

from pathlib import Path
import re
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

MODEL_PATH = Path("research/companies/EFX/models/EFX_Financial_Model_2026-11-30.xlsx")
RESEARCH_MD = Path("research/companies/EFX/reports/EFX_Research_Document_2026-11-30.md")
VAL_MD = Path("research/companies/EFX/reports/EFX_Valuation_Analysis_2026-11-30.md")
THESIS_MD = Path("research/companies/EFX/thesis.md")
CHARTS_DIR = Path("research/companies/EFX/reports/charts")
OUT_DOCX = Path("research/companies/EFX/reports/EFX_Initiation_Report_2026-11-30.docx")

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_STEEL = "2E75B6"
HEX_SUB = "D9E1F2"
HEX_LIGHT = "F2F4F8"
HEX_TOTAL = "BDD7EE"
HEX_AMBER = "C55A11"
HEX_RED_BG = "FCE4D6"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_STEEL = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1B, 0x1B, 0x1B)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0x9C, 0x00, 0x06)
RGB_AMBER = RGBColor(0xB4, 0x53, 0x09)


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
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
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_rich_runs(p, text: str, font_size=9.5, base_color=RGB_DARK, base_bold=False, base_italic=False):
    """Parse inline **bold**, *italic*, and `code` tokens cleanly into Word runs — ZERO raw markdown."""
    # Strip backticks first (keep inner text cleanly)
    cleaned = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(cleaned)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.italic = base_italic
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = p.add_run(part[1:-1])
            r.bold = base_bold
            r.italic = True
        else:
            r = p.add_run(part)
            r.bold = base_bold
            r.italic = base_italic
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_h1(doc, text: str, page_break_before=False):
    if page_break_before:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom navy border on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h2(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.0)
    r.font.bold = True
    r.font.color.rgb = RGB_STEEL
    return p


def add_h3(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK
    return p


def add_body_p(doc, text: str, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text: str, bullet="■ ", space_after=3.0, font_size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, filename: str, caption: str, width_in=6.0):
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        print(f"WARNING: Missing chart {img_path}")
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(caption)
    r.font.name = "Calibri"
    r.font.size = Pt(8.2)
    r.font.italic = True
    r.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.0, right_align_from=1, footnote=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_TOTAL if is_hl else (HEX_LIGHT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_b; r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2); pf.paragraph_format.space_after = Pt(6)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"; rf.font.size = Pt(7.5); rf.font.italic = True; rf.font.color.rgb = RGB_GREY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into sections keyed by '## ' heading text."""
    sections = {}
    curr = "_INTRO"
    sections[curr] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            curr = ln[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(ln)
    return sections


def render_md_lines(doc, lines: list[str], skip_tables=False):
    """Render markdown lines (paragraphs, ### headings, bullets, tables) cleanly into Word — ZERO raw markdown."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("*Source:") or ln.startswith("*DRAFT"):
            if ln.startswith("*Source:") and not skip_tables:
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(5)
                add_rich_runs(p, ln.strip("*"), font_size=7.8, base_color=RGB_GREY, base_italic=True)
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
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            # Parse markdown table cleanly (handle escaped \| inside cells)
            split_row = lambda s: [c.strip().replace("\\|", "|").replace("**", "").replace("`", "") for c in re.split(r"(?<!\\)\|", s.strip("|"))]
            hdrs = split_row(ln)
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                vals = [v.replace("*", "") for v in split_row(lines[i].strip())]
                if len(vals) < len(hdrs):
                    vals += [""] * (len(hdrs) - len(vals))
                elif len(vals) > len(hdrs):
                    vals = vals[:len(hdrs) - 1] + [" | ".join(vals[len(hdrs) - 1:])]
                trows.append(vals)
                i += 1
            if not skip_tables and hdrs and trows:
                hl = [len(trows) - 1] if any(k in trows[-1][0].lower() for k in ("total", "blended", "expected", "consolidated")) else []
                add_styled_table(doc, hdrs, trows, highlight_rows=hl, font_size=7.6)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet_p(doc, txt, bullet="■ ", space_after=2.8, font_size=9.2)
            i += 1
            continue
        add_body_p(doc, ln, space_after=4.2, font_size=9.4)
        i += 1


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v):
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_px(v):
    if v is None:
        return "—"
    return f"${float(v):,.2f}"


def fmt_x(v):
    if v is None:
        return "—"
    return f"{float(v):.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Page Setup: Letter, tight institutional margins (0.6" left/right, 0.55" top/bottom -> 7.3" content width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.60)
        sec.right_margin = Inches(0.60)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  EQUIFAX INC. (NYSE: EFX) — INITIATING COVERAGE  |  November 30, 2026")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = RGB_GREY

        # Running footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf = ftr.add_run("DRAFT — NOT INVESTMENT ADVICE  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Equifax Inc. (NYSE: EFX)")
        rf.font.name = "Calibri"; rf.font.size = Pt(7.5); rf.font.color.rgb = RGB_GREY

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(b_tbl)
    bc = b_tbl.rows[0].cells[0]
    bc.width = Inches(7.3)
    set_cell_bg(bc, HEX_RED_BG)
    set_cell_margins(bc, top=30, bottom=30, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.bold = True; br.font.color.rgb = RGB_RED

    # Navy Masthead Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(m_tbl)
    mc0, mc1 = m_tbl.rows[0].cells
    mc0.width = Inches(4.8); mc1.width = Inches(2.5)
    for c in (mc0, mc1):
        set_cell_bg(c, HEX_NAVY)
        set_cell_margins(c, top=70, bottom=70, left=100, right=100)
    p0 = mc0.paragraphs[0]; p0.paragraph_format.space_after = Pt(1)
    r0a = p0.add_run("INITIATING COVERAGE  |  BUSINESS & INFORMATION SERVICES\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(8.0); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Equifax Inc. (NYSE: EFX)")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(18.0); r0b.font.bold = True; r0b.font.color.rgb = RGB_WHITE

    p1 = mc1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("November 30, 2026\nMarket Close: Nov 27, 2026\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.font.color.rgb = RGB_WHITE

    # Headline Hook
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(5); p_hook.paragraph_format.space_after = Pt(5)
    rhk = p_hook.add_run("Crown-Jewel TWN Data Moat & Cloud CapEx Harvest Tempered by 4.94% Rates and 2027 Mortgage Trough; Initiate at HOLD ($206 PT)")
    rhk.font.name = "Calibri"; rhk.font.size = Pt(11.0); rhk.font.bold = True; rhk.font.color.rgb = RGB_NAVY

    # Two-column Tear Sheet Box: Left = Rating & Snapshot Metrics; Right = Figure 1 Stock Chart
    ts_tbl = doc.add_table(rows=1, cols=2)
    ts_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ts_tbl.autofit = False
    remove_table_borders(ts_tbl)
    lc, rc = ts_tbl.rows[0].cells
    lc.width = Inches(3.05); rc.width = Inches(4.25)
    ts_tbl.columns[0].width = Inches(3.05)
    ts_tbl.columns[1].width = Inches(4.25)
    set_cell_bg(lc, HEX_LIGHT)
    set_cell_margins(lc, top=55, bottom=55, left=70, right=60)
    set_cell_margins(rc, top=20, bottom=20, left=35, right=5)

    # Rating Callout inside Left Cell
    lp = lc.paragraphs[0]; lp.paragraph_format.space_after = Pt(4)
    r_rat = lp.add_run("RATING: HOLD   |   12M PT: $206.00\n")
    r_rat.font.name = "Calibri"; r_rat.font.size = Pt(10.5); r_rat.font.bold = True; r_rat.font.color.rgb = RGB_AMBER
    r_sub = lp.add_run("Current Price: $185.45  |  Implied Return: +11.1%")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(8.5); r_sub.font.bold = True; r_sub.font.color.rgb = RGB_NAVY

    snap_lines = [
        ("52-Week Range:", "$137.01 – $228.67"),
        ("Diluted Shares (TSM):", "117.888M (117.0M Basic)"),
        ("Market Cap (Diluted):", "$21,862.3M ($21.86B)"),
        ("Total Gross Debt / Cash:", "$5,206.7M / $192.9M"),
        ("Net Debt / Total NCI:", "$5,013.8M / $141.3M"),
        ("Enterprise Value (EV):", "$27,017.4M ($27.02B)"),
        ("Dividend / Yield:", "$2.24/sh (1.21% Yield)"),
        ("WACC / Terminal g / Exit:", "9.67% / 2.75% / 13.5x"),
        ("Bear / Base / Bull:", "$138.16 / $205.95 / $271.89"),
        ("LTM EV/GAAP EBITDA:", "13.6x (12.9x Adj. EBITDA)"),
        ("FY26E / FY27E Adj. P/E:", "22.0x / 19.0x"),
    ]
    for k, v in snap_lines:
        sp = lc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(1.5)
        rk = sp.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.font.bold = True; rk.font.color.rgb = RGB_DARK
        rv = sp.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.8); rv.font.color.rgb = RGB_NAVY

    # Right cell: Figure 1 Chart (3.95 in inside 4.25 in cell -> zero clipping)
    rp = rc.paragraphs[0]; rp.alignment = WD_ALIGN_PARAGRAPH.CENTER; rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_vs_sp500.png"), width=Inches(3.95))
    rcap = rc.add_paragraph(); rcap.alignment = WD_ALIGN_PARAGRAPH.CENTER; rcap.paragraph_format.space_after = Pt(0)
    rcr = rcap.add_run("Figure 1: EFX 2-Year Share Price vs. S&P 500 (Yahoo Finance through 2026-11-27)")
    rcr.font.name = "Calibri"; rcr.font.size = Pt(7.2); rcr.font.italic = True; rcr.font.color.rgb = RGB_GREY

    # Tear Sheet Core Bullets (4 crisp quantified bullets)
    p_tb = doc.add_paragraph()
    p_tb.paragraph_format.space_before = Pt(6); p_tb.paragraph_format.space_after = Pt(2)
    rtb = p_tb.add_run("INVESTMENT SUMMARY")
    rtb.font.name = "Calibri"; rtb.font.size = Pt(9.5); rtb.font.bold = True; rtb.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Initiate at HOLD with $206.00 12M Price Target (+11.1% upside):** Equifax combines a premier proprietary data monopoly in Workforce Solutions (42.5% of FY25 revenue, 63.4% of segment operating income, 51.5% Adj. EBITDA margin) with a multi-year cloud CapEx harvest, but elevated 10Y Treasury yields (4.94%, driving a 9.67% WACC) and management's November 17, 2026 caution on 2027 U.S. mortgage volumes cap near-term upside.",
        "**The Work Number (TWN) Still Only 44% Penetrated:** TWN holds 863M total and 170M active pay-period records covering 110M unique SSNs out of 250M U.S. income earners, fueling +13% Q3 2026 Verifier Diversified growth (>20% Talent, ~$800M Government run rate with $550M YTD ACV bookings) largely insulated from mortgage cycles.",
        "**Post-Cloud Harvest & AI Productivity Drive +792 bps EBITDA Margin Expansion:** With North American cloud migration >90% complete, CapEx steps down from 12.2% (FY22A) to 7.9% (FY25A) and 6.2% by FY30E [ASSUMPTION], while the 17% Vitality Index and doubled $150M AI for EFX program lift levered FCF from $1.09B (FY26E) to $2.06B (FY30E).",
        "**VantageScore 4.0 Offensive & Balanced Valuation:** Equifax's $1.00 VantageScore 4.0 mortgage pricing (committed through 2028) counters FICO's 2x royalty hike ($10/score) while preserving tri-merge. Blending Perpetuity DCF ($171.04, 50%), Exit Multiple DCF ($245.46, 25%), and Trading Comps ($236.26, 25%) yields $205.95 ($206 rounded); we await <$175 entry or mortgage-rate relief (<6.0%) to upgrade.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet="■ ", space_after=2.5, font_size=8.3)

    # Compact Financial Summary Table at Bottom of Page 1 (extracted LIVE from Excel!)
    p_fs = doc.add_paragraph()
    p_fs.paragraph_format.space_before = Pt(4); p_fs.paragraph_format.space_after = Pt(2)
    rfs = p_fs.add_run("FINANCIAL SUMMARY TABLE (USD Millions, except per-share data; Base Case [ASSUMPTION] for FY26E–FY30E)")
    rfs.font.name = "Calibri"; rfs.font.size = Pt(8.5); rfs.font.bold = True; rfs.font.color.rgb = RGB_NAVY

    p1_cols = [4, 5, 7, 8, 9, 11]  # FY24A, FY25A, FY26E, FY27E, FY28E, FY30E
    p1_hdrs = ["Metric ($M / $)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2030E"]
    p1_rows = [
        ["Operating Revenue", *[fmt_m(ws_is.cell(6, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth %", *[fmt_pct(ws_is.cell(7, c).value) for c in p1_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is.cell(18, c).value) for c in p1_cols]],
        ["GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(36, c).value) for c in p1_cols]],
        ["Non-GAAP Adjusted EBITDA (Margin %)", *[f"{fmt_m(ws_is.cell(39, c).value)} ({fmt_pct(ws_is.cell(40, c).value)})" for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(ws_is.cell(32, c).value) for c in p1_cols]],
        ["Non-GAAP Adjusted Diluted EPS ($)", *[fmt_px(ws_is.cell(43, c).value) for c in p1_cols]],
        ["Levered Free Cash Flow (Margin %)", *[f"{fmt_m(ws_cf.cell(36, c).value)} ({fmt_pct(ws_cf.cell(37, c).value)})" for c in p1_cols]],
        ["Net Debt / Adj. EBITDA (Standalone)", *[fmt_x(ws_bs.cell(57, c).value) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.20, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85],
        bold_rows=[0, 4, 6, 7],
        highlight_rows=[7],
        font_size=7.4,
        footnote="Source: Equifax FY2025 Form 10-K (2026-02-19), Q3 2026 Form 10-Q (2026-10-20), EFX_Financial_Model_2026-11-30.xlsx. Pending $750M EV Mexico M&A excluded from standalone projections."
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & DEBATE (Start Page 2)
    # =========================================================================
    add_h1(doc, "1. Investment Thesis & Key Debates", page_break_before=True)
    thesis_secs = parse_md_sections(THESIS_MD.read_text(encoding="utf-8"))
    for sec_key in ["Core Investment Thesis", "Key Thesis Pillars", "Disconfirming Evidence & Bear Case Risks", "Key Milestones & Monitoring Checklist"]:
        if sec_key in thesis_secs:
            add_h2(doc, sec_key)
            render_md_lines(doc, thesis_secs[sec_key])

    add_chart(doc, "chart_15_twn_penetration_moat.png",
              "Figure 2: The Work Number (TWN) U.S. Income-Earner Penetration Runway (44% Penetrated) & FICO vs. Equifax VantageScore 4.0 Mortgage Pricing Offensive", width_in=6.0)

    # =========================================================================
    # SECTION 2: COMPANY 101 — OVERVIEW, HISTORY, MANAGEMENT & PRODUCTS (Task 1 Prose)
    # =========================================================================
    res_secs = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    add_h1(doc, "2. Company Overview & Business Model", page_break_before=True)
    render_md_lines(doc, res_secs.get("1. Company Overview", []))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3: Consolidated Operating Revenue by Segment — Stacked Area (FY2022A–FY2030E; Workforce Solutions Grows from 42.5% to 45.7% Mix)", width_in=6.0)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Consolidated Operating Revenue by Geographic Region — Stacked Bar (FY2022A–FY2030E; U.S. Represents ~77% of Total Sales)", width_in=6.0)
    add_chart(doc, "chart_07_segment_profitability_margins.png",
              "Figure 5: Segment GAAP Operating Margin vs. Non-GAAP Adjusted EBITDA Margin (FY2025A & Q3 2026A; EWS Exceeds 51% Margin)", width_in=6.0)

    add_h1(doc, "3. Company History & Strategic Evolution", page_break_before=True)
    render_md_lines(doc, res_secs.get("2. Company History", []))

    add_h1(doc, "4. Management Team & Corporate Governance", page_break_before=True)
    render_md_lines(doc, res_secs.get("3. Management Team & Corporate Governance", []))

    add_h1(doc, "5. Products, Services & Go-to-Market Architecture", page_break_before=True)
    render_md_lines(doc, res_secs.get("4. Products & Services", []))
    add_chart(doc, "chart_05_ews_subsegment_mix.png",
              "Figure 6: Workforce Solutions (EWS) Sub-Segment Revenue Mix — Verification Services vs. Employer Services (FY2022A–FY2030E)", width_in=6.0)
    add_chart(doc, "chart_06_usis_and_intl_subsegments.png",
              "Figure 7: U.S. Information Solutions (USIS) & International Regional Revenue Trajectories (FY2022A–FY2030E)", width_in=6.0)
    add_h2(doc, "Customers & Go-to-Market Channels")
    render_md_lines(doc, res_secs.get("5. Customers & Go-to-Market", []))

    # =========================================================================
    # SECTION 6: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY
    # =========================================================================
    add_h1(doc, "6. Industry Overview, Competitive Landscape & TAM", page_break_before=True)
    add_h2(doc, "Industry Structure, Mortgage Cycle & FHFA / FICO Regime Shift")
    render_md_lines(doc, res_secs.get("6. Industry Overview", []))
    add_h2(doc, "Competitive Landscape & Peer Positioning")
    render_md_lines(doc, res_secs.get("7. Competitive Landscape", []))
    add_chart(doc, "chart_16_peer_ev_ebitda_comparison.png",
              "Figure 8: Credit Bureau & Information Services Relative Valuation — LTM EV / EBITDA Multiples (as of November 27, 2026)", width_in=6.0)
    add_chart(doc, "chart_17_peer_growth_margin_scatter.png",
              "Figure 9: Peer Profitability vs. Valuation Multiple Regression — LTM EBITDA Margin % vs. LTM EV / EBITDA", width_in=6.0)
    add_h2(doc, "Total Addressable Market (TAM) & Secular Growth Runway")
    render_md_lines(doc, res_secs.get("8. Market Opportunity (TAM)", []))

    # =========================================================================
    # SECTION 7: FINANCIAL ANALYSIS & 5-YEAR MODEL PROJECTIONS (FY2022A–FY2030E)
    # =========================================================================
    add_h1(doc, "7. Financial Analysis & 5-Year Projections (FY2022A–FY2030E)", page_break_before=True)
    add_body_p(doc,
        "Our integrated 3-statement model (EFX_Financial_Model_2026-11-30.xlsx) anchors historicals strictly to audited SEC Form 10-K filings (FY2022A–FY2025A) and unaudited Q3 2026 Form 10-Q actuals (LTM Q3 2026), projecting five full fiscal years (FY2026E–FY2030E) under dynamic Bear, Base, and Bull scenarios [ASSUMPTION]. In our Base Case, consolidated revenue compounds at a 7.6% 5-year CAGR from $6,074.5M (FY2025A) to $8,744.9M (FY2030E): FY2026E revenue of $6,664.4M (+9.7% YoY) aligns tightly with management's October 20, 2026 guidance midpoint ($6,661M) as FICO mortgage royalty pass-through boosts USIS Online (+16.2% YoY) alongside resilient EWS Verification Services (+8.1% YoY). FY2027E reflects a conservative mortgage trough (+4.8% consolidated revenue growth) following management's November 17, 2026 commentary on softer 2027 U.S. mortgage volumes, before revenue growth re-accelerates to +7.3%–+8.1% across FY2028E–FY2030E as mortgage originations normalize and TWN diversified markets compound."
    )
    add_body_p(doc,
        "Profitability and cash generation represent the core financial inflection story. As zero-margin FICO royalty inflation laps and Equifax executes its doubled $150M AI for EFX productivity program alongside legacy data-center decommissioning, we project Cost of Services (ex-D&A) improving from 45.1% of revenue (FY2026E) to 40.9% (FY2030E) and SG&A stepping down from 24.0% to 21.3% [ASSUMPTION]. Consequently, GAAP EBITDA margin expands +792 bps from 29.9% (FY2025A) to 37.8% (FY2030E) while Stock-Based Compensation (~1.3%–1.4% of revenue) remains strictly expensed. Simultaneously, declining post-cloud CapEx intensity (12.2% in FY2022A -> 7.9% in FY2025A -> 6.2% in FY2030E [ASSUMPTION]) propels Levered Free Cash Flow from $1,091.9M (FY2026E) to $2,057.4M (FY2030E, 23.5% FCF margin)—funding both steady balance sheet deleveraging (standalone Net Debt/Adj. EBITDA from 2.3x to 0.7x) and $3.8B in cumulative FY26E–FY30E share repurchases."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 10: Consolidated Operating Revenue ($M) & YoY Revenue Growth % (FY2022A–FY2030E; Base Case [ASSUMPTION])", width_in=6.0)
    add_chart(doc, "chart_08_gross_ebit_ebitda_margins.png",
              "Figure 11: Consolidated Profitability Margins — Gross Margin (ex-D&A), Adjusted EBITDA, GAAP EBITDA & GAAP EBIT (FY2022A–FY2030E)", width_in=6.0)
    add_chart(doc, "chart_09_opex_intensity_waterfall.png",
              "Figure 12: Operating Expense Intensity (% of Revenue) — Cost of Services, SG&A, and D&A Leverage (FY2022A–FY2030E)", width_in=6.0)

    # Full Model Tables Extracted Directly from Excel (8 columns: FY23A, FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY28E, FY30E)
    m_cols = [3, 4, 5, 6, 7, 8, 9, 11]
    m_hdrs_is = ["Income Statement ($M / $)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY30E"]
    is_table_rows = [
        ["Workforce Solutions (EWS)", *[fmt_m(ws_rev.cell(10, c).value) for c in m_cols]],
        ["U.S. Information Solutions (USIS)", *[fmt_m(ws_rev.cell(16, c).value) for c in m_cols]],
        ["International", *[fmt_m(ws_rev.cell(22, c).value) for c in m_cols]],
        ["Total Operating Revenue", *[fmt_m(ws_is.cell(6, c).value) for c in m_cols]],
        ["  YoY Revenue Growth %", *[fmt_pct(ws_is.cell(7, c).value) for c in m_cols]],
        ["Cost of Services (ex-D&A)", *[fmt_m(ws_is.cell(8, c).value) for c in m_cols]],
        ["Gross Profit (ex-D&A)", *[fmt_m(ws_is.cell(10, c).value) for c in m_cols]],
        ["  Gross Margin % (ex-D&A)", *[fmt_pct(ws_is.cell(11, c).value) for c in m_cols]],
        ["SG&A Expenses (incl. SBC)", *[fmt_m(ws_is.cell(12, c).value) for c in m_cols]],
        ["Total Depreciation & Amortization", *[fmt_m(ws_is.cell(16, c).value) for c in m_cols]],
        ["Operating Income (GAAP EBIT)", *[fmt_m(ws_is.cell(18, c).value) for c in m_cols]],
        ["  GAAP Operating Margin %", *[fmt_pct(ws_is.cell(19, c).value) for c in m_cols]],
        ["Interest Expense", *[fmt_m(ws_is.cell(20, c).value) for c in m_cols]],
        ["Other Income (Expense), Net", *[fmt_m(ws_is.cell(21, c).value) for c in m_cols]],
        ["Income Before Taxes (EBT)", *[fmt_m(ws_is.cell(22, c).value) for c in m_cols]],
        ["Provision for Income Taxes", *[fmt_m(ws_is.cell(23, c).value) for c in m_cols]],
        ["Net Income Attributable to Equifax", *[fmt_m(ws_is.cell(27, c).value) for c in m_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(ws_is.cell(32, c).value) for c in m_cols]],
        ["Memo: GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(36, c).value) for c in m_cols]],
        ["Memo: Non-GAAP Adjusted EBITDA", *[fmt_m(ws_is.cell(39, c).value) for c in m_cols]],
        ["  Non-GAAP Adj. EBITDA Margin %", *[fmt_pct(ws_is.cell(40, c).value) for c in m_cols]],
        ["Memo: Non-GAAP Adjusted Diluted EPS ($)", *[fmt_px(ws_is.cell(43, c).value) for c in m_cols]],
    ]
    add_h2(doc, "Consolidated Income Statement & Segment Revenue Forecast (FY2023A–FY2030E)")
    add_styled_table(
        doc, m_hdrs_is, is_table_rows,
        col_widths=[2.10] + [0.65]*8,
        bold_rows=[3, 6, 10, 16, 17, 18, 19, 21],
        highlight_rows=[3, 10, 19, 21],
        font_size=7.2,
        footnote="Source: Equifax FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q, EFX_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION])."
    )

    add_chart(doc, "chart_10_gaap_vs_adjusted_eps.png",
              "Figure 13: GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2030E; Acquisition Amortization Tapers Post-FY27E)", width_in=6.0)
    add_chart(doc, "chart_11_cloud_capex_harvest_fcf.png",
              "Figure 14: Post-Cloud Capital Expenditure Harvest (12.2% -> 6.2% of Revenue) & Levered Free Cash Flow Inflection (FY2022A–FY2030E)", width_in=6.0)
    add_chart(doc, "chart_12_fcf_margin_and_conversion.png",
              "Figure 15: Levered Free Cash Flow Margin % & Cash Conversion vs. Adjusted Net Income (FY2022A–FY2030E)", width_in=6.0)

    # Cash Flow Statement Table
    add_h2(doc, "Consolidated Cash Flow Statement & Capital Allocation (FY2023A–FY2030E)")
    cf_hdrs = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY30E"]
    cf_table_rows = [
        ["Consolidated Net Income", *[fmt_m(ws_cf.cell(6, c).value) for c in m_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_cf.cell(7, c).value) for c in m_cols]],
        ["Stock-Based Compensation", *[fmt_m(ws_cf.cell(8, c).value) for c in m_cols]],
        ["Deferred Taxes & Other Non-Cash", *[fmt_m((ws_cf.cell(9, c).value or 0) + (ws_cf.cell(10, c).value or 0)) for c in m_cols]],
        ["Working Capital Changes (-ΔNWC)", *[fmt_m(ws_cf.cell(11, c).value) for c in m_cols]],
        ["Cash from Operations (CFO)", *[fmt_m(ws_cf.cell(12, c).value) for c in m_cols]],
        ["Capital Expenditures", *[fmt_m(ws_cf.cell(16, c).value) for c in m_cols]],
        ["Acquisitions & Divestitures, Net", *[fmt_m(ws_cf.cell(17, c).value) for c in m_cols]],
        ["Cash Used in Investing (CFI)", *[fmt_m(ws_cf.cell(18, c).value) for c in m_cols]],
        ["Net Debt Borrowings / (Repayments)", *[fmt_m((ws_cf.cell(21, c).value or 0) + (ws_cf.cell(22, c).value or 0)) for c in m_cols]],
        ["Share Repurchases (Treasury Stock)", *[fmt_m(ws_cf.cell(23, c).value) for c in m_cols]],
        ["Dividends Paid to Equifax Shareholders", *[fmt_m(ws_cf.cell(24, c).value) for c in m_cols]],
        ["Cash Used in Financing (CFF)", *[fmt_m(ws_cf.cell(27, c).value) for c in m_cols]],
        ["Ending Cash & Cash Equivalents", *[fmt_m(ws_cf.cell(32, c).value) for c in m_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_m(ws_cf.cell(36, c).value) for c in m_cols]],
        ["  FCF Margin % / CapEx % of Rev", *[f"{fmt_pct(ws_cf.cell(37, c).value)} / {fmt_pct(ws_cf.cell(39, c).value)}" for c in m_cols]],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_table_rows,
        col_widths=[2.10] + [0.65]*8,
        bold_rows=[5, 8, 12, 13, 14],
        highlight_rows=[5, 14],
        font_size=7.2,
        footnote="Source: Equifax SEC Filings & EFX_Financial_Model_2026-11-30.xlsx (Cash Tie-Out Check = $0.00 every period)."
    )

    # Balance Sheet Table
    add_h2(doc, "Consolidated Balance Sheet & Leverage Summary (FY2023A–FY2030E)")
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY30E"]
    bs_table_rows = [
        ["Cash & Cash Equivalents", *[fmt_m(ws_bs.cell(6, c).value) for c in m_cols]],
        ["Trade Accounts Receivable, Net", *[fmt_m(ws_bs.cell(7, c).value) for c in m_cols]],
        ["Total Current Assets", *[fmt_m(ws_bs.cell(9, c).value) for c in m_cols]],
        ["Property & Equipment, Net", *[fmt_m(ws_bs.cell(10, c).value) for c in m_cols]],
        ["Goodwill & Indefinite Intangibles", *[fmt_m((ws_bs.cell(11, c).value or 0) + (ws_bs.cell(12, c).value or 0)) for c in m_cols]],
        ["Purchased Intangible Assets, Net", *[fmt_m(ws_bs.cell(13, c).value) for c in m_cols]],
        ["Total Assets", *[fmt_m(ws_bs.cell(16, c).value) for c in m_cols]],
        ["Short-Term Debt & Current Maturities", *[fmt_m(ws_bs.cell(19, c).value) for c in m_cols]],
        ["Total Current Liabilities", *[fmt_m(ws_bs.cell(24, c).value) for c in m_cols]],
        ["Long-Term Debt", *[fmt_m(ws_bs.cell(25, c).value) for c in m_cols]],
        ["Total Liabilities", *[fmt_m(ws_bs.cell(30, c).value) for c in m_cols]],
        ["Redeemable Noncontrolling Interests", *[fmt_m(ws_bs.cell(31, c).value) for c in m_cols]],
        ["Total Shareholders' Equity", *[fmt_m(ws_bs.cell(42, c).value) for c in m_cols]],
        ["Total Gross Debt (ST + LT)", *[fmt_m(ws_bs.cell(53, c).value) for c in m_cols]],
        ["Net Debt (Gross Debt - Cash)", *[fmt_m(ws_bs.cell(55, c).value) for c in m_cols]],
        ["Net Debt / Non-GAAP Adj. EBITDA", *[fmt_x(ws_bs.cell(57, c).value) for c in m_cols]],
        ["Balance Sheet Check (A - L - RNCI - E)", *[fmt_m(ws_bs.cell(44, c).value) for c in m_cols]],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_table_rows,
        col_widths=[2.10] + [0.65]*8,
        bold_rows=[2, 6, 10, 12, 13, 14, 15, 16],
        highlight_rows=[6, 14, 16],
        font_size=7.2,
        footnote="Source: Equifax FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q, EFX_Financial_Model_2026-11-30.xlsx (Balance Check = $0.00 across Bear/Base/Bull)."
    )

    add_chart(doc, "chart_13_deleveraging_and_debt_maturity.png",
              "Figure 16: Standalone Deleveraging Trajectory (FY2022A–FY2030E) & Q3 2026 Principal Debt Maturity Schedule ($5,233M Total Principal)", width_in=6.0)
    add_chart(doc, "chart_14_capital_allocation_returns.png",
              "Figure 17: Capital Return Inflection ($3B Share Repurchase Authorization & Dividend Growth) & Diluted Share Reduction (FY2022A–FY2030E)", width_in=6.0)

    # =========================================================================
    # SECTION 8: VALUATION ANALYSIS & SCENARIO STRESS-TESTING
    # =========================================================================
    add_h1(doc, "8. Valuation Analysis & Scenario Framework", page_break_before=True)
    val_secs = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))
    for k in [
        "1. Executive Valuation Summary & Investment Recommendation",
        "2. Weighted Average Cost of Capital (WACC) Analysis",
        "3. Discounted Cash Flow (DCF) Valuation",
    ]:
        if k in val_secs:
            add_h2(doc, k)
            render_md_lines(doc, val_secs[k])

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18: Live-Formula 5×5 DCF Perpetuity Growth Sensitivity Heatmap — WACC × Terminal Growth Rate (Base Center Cell = $171.04)", width_in=6.0)

    for k in [
        "4. Comparable Company Analysis (Market Close: November 27, 2026)",
        "5. Multi-Methodology Valuation Reconciliation & Scenario Analysis",
    ]:
        if k in val_secs:
            add_h2(doc, k)
            render_md_lines(doc, val_secs[k])

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19: Equifax Inc. (NYSE: EFX) — Multi-Methodology Valuation Football Field (Current $185.45 vs. 12M Target $206.00)", width_in=6.0)
    add_chart(doc, "chart_18_scenario_comparison_bear_base_bull.png",
              "Figure 20: Bear ($138.16) / Base ($205.95) / Bull ($271.89) Scenario Financial Outcomes & Probability-Weighted Expected Value ($205.49)", width_in=6.0)

    if "6. Key Catalysts & Risk-Reward Triggers" in val_secs:
        add_h2(doc, "6. Key Catalysts & Rating Upgrade / Downgrade Triggers")
        render_md_lines(doc, val_secs["6. Key Catalysts & Risk-Reward Triggers"])

    # =========================================================================
    # SECTION 9: COMPREHENSIVE RISK ASSESSMENT
    # =========================================================================
    add_h1(doc, "9. Comprehensive Investment Risk Assessment", page_break_before=True)
    render_md_lines(doc, res_secs.get("9. Risk Assessment", []))

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    add_h1(doc, "Appendix A: Data Sources & References", page_break_before=True)
    render_md_lines(doc, res_secs.get("10. Data Sources & References", []))

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "Appendix B: Disclosures & Important Disclaimers", page_break_before=False)
    disclosures = [
        "**DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY:** This equity research initiation report is an internal draft staged exclusively for human analyst review by [ANALYST NAME — REVIEW REQUIRED]. It has NOT been approved for external publication, client distribution, or institutional dissemination.",
        "**NOT INVESTMENT ADVICE:** Nothing in this report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security, including shares of Equifax Inc. (NYSE: EFX) or any comparable company referenced herein. Investors must conduct independent due diligence and consult qualified financial advisors before making investment decisions.",
        "**GAAP vs. NON-GAAP & STOCK-BASED COMPENSATION DISCLOSURE:** All historical GAAP metrics are sourced strictly from Equifax Inc.'s SEC Form 10-K and Form 10-Q filings. Non-GAAP Adjusted EBITDA and Non-GAAP Adjusted Diluted EPS follow management's Form 8-K reconciliation definitions (excluding acquisition-related intangible amortization and specified one-time legal, restructuring, and integration charges) and are explicitly separated from GAAP figures. Stock-Based Compensation is strictly treated as a real economic operating expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow.",
        "**ASSUMPTIONS & LIMITATIONS:** All forward financial projections (FY2026E–FY2030E), scenario parameters, WACC inputs (ERP), terminal growth rates, exit multiples, and peer valuation bands represent analyst estimates tagged [ASSUMPTION] and are subject to substantial macroeconomic, interest-rate, regulatory (FHFA/CFPB/FCRA), competitive, and execution uncertainty. Pending M&A (Círculo de Crédito, $750M EV expected Q4 2026 close) is excluded from standalone financial statements pending closing.",
        "**CONFLICTS & ANALYST CERTIFICATION PLACEHOLDER:** [ANALYST NAME — REVIEW REQUIRED] has not yet certified or signed off on this draft. Rating definitions strictly follow standardized return thresholds: BUY (>= +15.0% expected 12-month return), HOLD (-10.0% to +15.0%), SELL (<= -10.0%).",
    ]
    for d in disclosures:
        add_bullet_p(doc, d, bullet="■ ", space_after=3.5, font_size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()

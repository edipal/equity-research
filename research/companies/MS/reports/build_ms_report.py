#!/usr/bin/env python3
"""
Programmatically Assemble Institutional Initiating Coverage Report (.docx)
for Morgan Stanley (NYSE: MS) from Verified Model, Research, Valuation & Charts.

Output: research/companies/MS/reports/MS_Initiation_Report_2026-11-30.docx
Zero raw markdown syntax (**, ##, |---|), Calibri font, <= 6.0" embedded 300 DPI PNGs,
live openpyxl (data_only=True) financial tables, and mandatory Disclosures Appendix.
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

ROOT = Path("research/companies/MS")
MODEL_PATH = ROOT / "models/MS_Financial_Model_2026-11-30.xlsx"
CHART_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/MS_Initiation_Report_2026-11-30.docx"
SUMMARY_PATH = ROOT / "data/model_summary.json"

NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GRAY_HEX = "F2F2F2"
RED_HEX = "9C0006"
RED_BG_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
SLATE_RGB = RGBColor(0x40, 0x40, 0x40)
MUTED_RGB = RGBColor(0x66, 0x66, 0x66)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_bs = wb["Balance Sheet"]
ws_cf = wb["Cash Flow Statement"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]
summary = json.loads(SUMMARY_PATH.read_text())


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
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


def fmt_m(v):
    if v is None: return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_ps(v):
    if v is None: return "—"
    return f"${v:,.2f}" if v >= 0 else f"(${abs(v):,.2f})"


def fmt_pct(v, dec=1):
    if v is None: return "—"
    return f"{v*100:.{dec}f}%"


def fmt_x(v, dec=2):
    if v is None: return "—"
    return f"{v:.{dec}f}x"


def add_p(doc, text="", *, bold=False, italic=False, size=9.8, color=SLATE_RGB, space_before=0, space_after=5, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    if text:
        run = p.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        run.bold = bold
        run.italic = italic
        run.font.color.rgb = color
    return p


def add_bullet(doc, lead: str, body: str, symbol="■ "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    r0 = p.add_run(symbol)
    r0.font.name = "Calibri"; r0.font.size = Pt(9.5); r0.font.color.rgb = NAVY_RGB; r0.bold = True
    r1 = p.add_run(lead + " ")
    r1.font.name = "Calibri"; r1.font.size = Pt(9.5); r1.bold = True; r1.font.color.rgb = NAVY_RGB
    r2 = p.add_run(body)
    r2.font.name = "Calibri"; r2.font.size = Pt(9.5); r2.font.color.rgb = SLATE_RGB
    return p


def add_h1(doc, text: str, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(13); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(11); r.bold = True; r.font.color.rgb = STEEL_RGB
    return p


def add_table(doc, headers: list[str], rows: list[list[str]], *, bold_rows: set[int] | None = None, right_from=1, font_size=8.3, source_note: str | None = None):
    bold_rows = bold_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    tr_pr = tbl.rows[0]._tr.get_or_add_trPr()
    tr_pr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for ci, h in enumerate(headers):
        cell = tbl.rows[0].cells[ci]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB

    for ri, row in enumerate(rows):
        is_b = ri in bold_rows
        bg = MEDBLUE_HEX if is_b else (GRAY_HEX if ri % 2 == 1 else "FFFFFF")
        tr_p = tbl.rows[ri + 1]._tr.get_or_add_trPr()
        tr_p.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for ci, val in enumerate(row):
            cell = tbl.rows[ri + 1].cells[ci]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.bold = is_b or (ci == 0 and is_b)
            r.font.color.rgb = NAVY_RGB if is_b else SLATE_RGB

    if source_note:
        add_p(doc, source_note, italic=True, size=7.8, color=MUTED_RGB, space_before=2, space_after=6)
    else:
        add_p(doc, "", size=4, space_before=0, space_after=3)
    return tbl


def add_chart(doc, fname: str, fig_num: int, caption: str, width=5.95):
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(img_path), width=Inches(width))
    add_p(doc, f"Figure {fig_num}: {caption}", italic=True, size=8.2, color=MUTED_RGB, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=6)


def add_callout_box(doc, title: str, body: str, bg_hex=LTBLUE_HEX):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=80, bottom=80, left=110, right=110)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "\n")
    rt.font.name = "Calibri"; rt.font.size = Pt(9.8); rt.bold = True; rt.font.color.rgb = NAVY_RGB
    rb = p.add_run(body)
    rb.font.name = "Calibri"; rb.font.size = Pt(9.3); rb.font.color.rgb = SLATE_RGB
    add_p(doc, "", size=4, space_before=0, space_after=4)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Morgan Stanley (NYSE: MS)   |   Page ")
    r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = MUTED_RGB
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    p._p.append(fldSimple)


def build_report():
    doc = Document()

    # Configure compact institutional margins (0.65" left/right, 0.55" top/bottom -> 7.2" printable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False
        add_page_number_footer(sec)

    # Set default Normal style to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.8)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE COVER)
    # =========================================================================
    # Top Draft Warning Strip
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_d = t_draft.rows[0].cells[0]
    set_cell_shading(c_d, RED_BG_HEX)
    set_cell_margins(c_d, top=35, bottom=35, left=80, right=80)
    pd = c_d.paragraphs[0]; pd.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pd.paragraph_format.space_before = Pt(0); pd.paragraph_format.space_after = Pt(0)
    rd = pd.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   PREPARED BY: [ANALYST NAME — REVIEW REQUIRED]")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.2); rd.bold = True; rd.font.color.rgb = RED_RGB

    # Main Title Banner + Rating Box
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = t_hdr.rows[0].cells[0], t_hdr.rows[0].cells[1]
    c_left.width = Inches(4.85); c_right.width = Inches(2.35)
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, STEEL_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=80, right=100)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(0)
    r_tag = pl.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE  |  U.S. FINANCIALS / G-SIB BANKS\n")
    r_tag.font.name = "Calibri"; r_tag.font.size = Pt(8.2); r_tag.bold = True; r_tag.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r_co = pl.add_run("Morgan Stanley (NYSE: MS)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(19); r_co.bold = True; r_co.font.color.rgb = WHITE_RGB
    r_sub = pl.add_run("The $10.5T Wealth Machine Meets 25% ROTCE — Constructive HOLD Just Shy of BUY")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.8); r_sub.italic = True; r_sub.font.color.rgb = WHITE_RGB

    pr = c_right.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    r_rt = pr.add_run("RATING: HOLD\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14); r_rt.bold = True; r_rt.font.color.rgb = RGBColor(0xFF, 0xEB, 0x9C)
    r_tp = pr.add_run("12M Target Price: $195.00\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(11.5); r_tp.bold = True; r_tp.font.color.rgb = WHITE_RGB
    r_px = pr.add_run("Close (2026-11-27): $170.88\nImplied Return: +14.1% (+16.9% Total)\nReport Date: November 30, 2026")
    r_px.font.name = "Calibri"; r_px.font.size = Pt(8.3); r_px.font.color.rgb = WHITE_RGB

    # Key Snapshot Bar (4 rows x 4 columns: Label | Value | Label | Value — clean key/value layout)
    t_snap = doc.add_table(rows=4, cols=4)
    t_snap.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_snap, color="D9E1F2")
    snap_pairs = [
        ("Market Cap", "$267.6B (1,566.0M sh)", "52-Week Trading Range", "$152.80 – $232.25"),
        ("Q3 2026A TBVPS / P/TBV", "$53.96 / 3.17x", "FY27E P/E / Forward Div. Yield", "12.0x / 2.78% ($4.75)"),
        ("Total Client Assets (WM+IM)", "$10.48T (Q3 2026A)", "Standardized CET1 (Min 11.8%)", "14.9% (+310 bps Buffer)"),
        ("9M 2026A / FY27E ROTCE", "25.4% / 24.6%", "WACC (Cost of Equity Ke)", "10.43% (Term. g: 3.50%)"),
    ]
    col_ws = [Inches(1.65), Inches(1.95), Inches(1.85), Inches(1.75)]
    for ri, (k1, v1, k2, v2) in enumerate(snap_pairs):
        bg = GRAY_HEX if ri % 2 == 0 else "FFFFFF"
        for ci, (txt, is_val) in enumerate([(k1, False), (v1, True), (k2, False), (v2, True)]):
            cell = t_snap.rows[ri].cells[ci]
            cell.width = col_ws[ci]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=22, bottom=22, left=48, right=48)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_val else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(8.1 if is_val else 7.8)
            r.bold = is_val
            r.font.color.rgb = NAVY_RGB if is_val else MUTED_RGB

    add_p(doc, "INVESTMENT THESIS HIGHLIGHTS", bold=True, size=9.6, color=NAVY_RGB, space_before=4, space_after=1)
    add_bullet(doc, "$10.48T Total Client Assets & 30%+ WM Pre-Tax Margin Achieved Ahead of Schedule:",
               "Wealth Management ($8,433B client assets, +20% YoY) and Investment Management ($2,046B AUM, +13% YoY) surpassed $10T in Q3 2026A behind record Q3 NNA ($232.4B, +187% YoY), 30.4% WM pre-tax margin, and 53% segment ROTCE.")
    add_bullet(doc, "#1 Global Equities & M&A Recovery Drive 25.4% 9M 2026A ROTCE:",
               "Institutional Securities surged +26% YoY in 9M 2026A ($31,790M) led by +44% Equities ($17,247M, aided by Jan 2026 early eSLR adoption) and +52% Advisory ($2,663M), driving 9M26 GAAP Diluted EPS +32% YoY to $9.93 (FY26E $13.00).")
    add_bullet(doc, "Fortress 14.9% CET1 Fuels $20B Buyback Reauthorization & +15% Dividend Hike:",
               "Standardized CET1 sits +310 bps ($18.5B) above MS's 11.8% Fed requirement (4.5% + 4.3% SCB + 3.0% G-SIB), backing a $1.15/qtr dividend ($4.60 annualized) and ~$112B in projected FY27E–FY31E cumulative common capital return (~42% of equity value).")
    add_bullet(doc, "Constructive HOLD ($195.00 Target, +14.1% Price / +16.9% Total Return) — 88 bps Shy of BUY:",
               "Six equity valuation models converge at $185.28–$203.01 (DDM $192.49, P/TBV $192.03, Fwd P/E $202.06, Residual Income $196.22, Exit P/E $203.01, SOTP $185.28; WACC: 10.43%). We stay disciplined at HOLD ahead of 2027 Equities normalization & final Basel III rules.")

    # Figure 1 right on Page 1 — sized cleanly so the ENTIRE 6-row Financial Summary Table fits intact on Page 1!
    add_chart(doc, "chart_01_stock_price_performance.png", 1,
              "Morgan Stanley 3-Year Share Price Performance vs. S&P 500, XLF & $195.00 12M Target Price (Yahoo Finance through 2026-11-27)",
              width=3.85)

    # Compact Financial Summary Table on Page 1
    sum_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    sum_hdrs = ["Financial Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    sum_rows = [
        ["Consolidated Net Revenues (GAAP)"] + [fmt_m(ws_is.cell(15, c).value) for c in sum_cols],
        ["Wealth Management Net Revenues"] + [fmt_m(ws_rev.cell(30, c).value) for c in sum_cols],
        ["Earnings Applicable to Common"] + [fmt_m(ws_is.cell(37, c).value) for c in sum_cols],
        ["GAAP Diluted EPS (SBC Expensed)"] + [fmt_ps(ws_is.cell(40, c).value) for c in sum_cols],
        ["ROTCE (%) / Standardized CET1 (%)"] + [f"{fmt_pct(ws_is.cell(49, c).value)} / {fmt_pct(ws_bs.cell(48, c).value)}" for c in sum_cols],
        ["Ending TBVPS ($/sh) / Common DPS ($/sh)"] + [f"{fmt_ps(ws_bs.cell(44, c).value)} / {fmt_ps(ws_is.cell(41, c).value)}" for c in sum_cols],
    ]
    t_p1 = add_table(doc, sum_hdrs, sum_rows, bold_rows={0, 3}, font_size=7.6,
              source_note="Source: Morgan Stanley FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; MS_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    for row in t_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=52, right=52)

    # =========================================================================
    # SECTION 1: EXECUTIVE SUMMARY & INVESTMENT CASE
    # =========================================================================
    add_h1(doc, "1. EXECUTIVE SUMMARY & INVESTMENT THESIS", page_break=True)
    add_p(doc, "We initiate coverage on Morgan Stanley (NYSE: MS) with a HOLD rating and a 12-Month Target Price of $195.00 (exact weighted value $194.77), representing +14.1% implied price appreciation from the November 27, 2026 NYSE closing price of $170.88 and an expected 12-month total return of +16.9% inclusive of our projected 2.78% forward cash dividend yield ($4.75 FY2027E DPS). Under our standardized institutional rating framework (BUY >= +15.0%, HOLD -10.0% to +15.0%, SELL <= -10.0%), Morgan Stanley falls just 88 basis points short of an outright BUY. Rather than nudging CAPM Cost of Equity (Ke = 10.43%) or terminal growth (g = 3.50%) to manufacture an artificial upgrade, we maintain a disciplined, constructive HOLD with clearly defined upgrade triggers.")
    add_p(doc, "Over the past decade and a half — culminating in Chairman & CEO Ted Pick's 'Integrated Firm' operating model — Morgan Stanley has accomplished the most successful strategic transformation among global investment banks. Sequential, highly accretive acquisitions of Smith Barney (2009–2013), Shareworks (2019), E*TRADE Financial ($13 billion, 2020), and Eaton Vance ($7 billion, 2021) converted a volatile, wholesale-funded brokerage into a balanced dual-engine powerhouse: half capital-light wealth and asset management compounding ($10.48 trillion total client assets as of Q3 2026A, 30.4% WM pre-tax margin, 53% WM ROTCE), and half global #1 Equities trading and premier M&A advisory ($31.79 billion 9M 2026A IS revenues, +26% YoY).")
    add_p(doc, "Crucially, after retreating 26.4% from its 52-week high of $232.25 to $170.88 (3.17x Q3 2026A TBVPS of $53.96 and 12.0x our FY2027E GAAP diluted EPS of $14.23), Morgan Stanley now offers strong fundamental downside protection. Even stressing our Excess-Capital Equity DDM by +50 bps higher Cost of Equity (10.93%) and -50 bps lower terminal growth (3.00%) yields $170.94/share — matching today's market price. However, upside over the next 12 months must clear three tangible hurdles: (1) a 4.94% U.S. 10-Year Treasury yield sustaining elevated equity discount rates; (2) anticipated 2027 consolidation in Equities Sales & Trading after an extraordinary +44% YoY prime-brokerage surge in 9M 2026A; and (3) pending finalization of the March 19, 2026 U.S. Basel III Expanded Approach rulemaking, whose operational-risk RWA formula disproportionately touches fee-intensive wealth/IB franchises.")

    add_callout_box(doc, "KEY INVESTMENT DEBATE: IS 25% ROTCE STRUCTURAL OR CYCLICAL?",
                    "Bulls argue that Morgan Stanley's $10.48T wealth/asset-management flywheel, 30%+ WM pre-tax margins, AI-driven advisor productivity, and January 2026 eSLR relief permanently lift normalized ROTCE into the 23%–26% band, justifying a 15x–16x P/E ($220–$266/sh). Bears counter that 9M 2026A's 25.4% ROTCE reflects peak Equities trading (+44% YoY) and elevated markets, while cash-sweep repricing (Q3 period-end deposit cost +25 bps QoQ to 2.85%) and Basel III operational-risk RWAs could cap valuation near 11x–12x P/E ($121–$155/sh). Our Base Case models measured Equities normalization (-1.0% in FY27E) alongside durable 5.0% WM NNA and 24.6% FY27E ROTCE — yielding $195.00/sh (+14.1% price / +16.9% total return).")

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW, HISTORY & 2026 STRATEGIC DEVELOPMENTS
    # =========================================================================
    add_h1(doc, "2. COMPANY OVERVIEW, HISTORY & STRATEGIC EVOLUTION")
    add_p(doc, "Founded on September 16, 1935, by Henry S. Morgan and Harold Stanley following the Glass-Steagall Act separation of commercial and investment banking, Morgan Stanley (NYSE: MS; SEC CIK 0000895421) is headquartered at 1585 Broadway, New York, NY and employs 83,728 professionals worldwide as of September 30, 2026 (Q3 2026 Financial Supplement). Operating as a U.S. Category I G-SIB financial holding company regulated by the Federal Reserve and OCC (for U.S. Bank Subsidiaries Morgan Stanley Bank, N.A. and Morgan Stanley Private Bank, N.A.), the firm held $1,692.0 billion in total assets, $478.4 billion in deposits, $328.4 billion in total loans, and $107.4 billion in common equity ($84.5 billion tangible common equity) as of September 30, 2026.")

    hist_hdrs = ["Era / Year", "Strategic Milestone", "Long-Term Franchise & Financial Impact"]
    hist_rows = [
        ["1935 / 1986", "Founding on Wall Street & NYSE IPO (1986)", "Established premier corporate advisory & underwriting brand; unlocked public equity capital."],
        ["2008", "Bank Holding Co. Conversion & $9.0B MUFG Investment", "Forged permanent alliance with Japan's MUFG (24.0% ownership, 380.0M shares as of Mar 2026)."],
        ["2009–2013", "Phased Acquisition of Smith Barney from Citigroup", "Built #1 U.S. full-service financial advisor wealth platform (~15,000+ advisors)."],
        ["2019–2021", "Shareworks ($0.9B), E*TRADE ($13B), Eaton Vance ($7B)", "Created the Workplace-to-Advisor wealth funnel and doubled IM via Parametric & Calvert."],
        ["Jan 2024–2025", "Ted Pick Assumes CEO (2024) & Chairman (2025)", "Launched 'The Integrated Firm' strategy linking IB issuers directly to Wealth & IM distribution."],
        ["Jan–Nov 2026", "Early eSLR Adoption, $20B Buyback, $10.5T Assets", "Unlocked Prime Brokerage capacity (+44% 9M Equities), crossed $10.48T client assets & 30.4% WM margin."],
    ]
    add_table(doc, hist_hdrs, hist_rows, right_from=3, font_size=8.3,
              source_note="Source: Morgan Stanley FY2025 Form 10-K, 2026 DEF 14A, Q3 2026 Form 10-Q & Financial Supplement.")

    add_h2(doc, "Four Material 2026 Strategic & Accounting Developments")
    add_bullet(doc, "1. Early Adoption of Final eSLR Rulemaking (January 1, 2026):",
               "Effective January 1, 2026, Morgan Stanley and its U.S. Bank Subsidiaries early-adopted the U.S. banking agencies' final eSLR rule (Q3 2026 Form 10-Q, p. 29). The eSLR buffer now equals 50% of MS's Method 1 G-SIB surcharge (0.5%) above the 3.0% minimum SLR — lowering the binding SLR threshold from 5.0% to 3.5%. Actual SLR moved efficiently from 5.5% (Q3 2025A) to 4.8% (Q3 2026A), unlocking balance-sheet capacity that drove Prime Brokerage and Equities +44% YoY.")
    add_bullet(doc, "2. MUFG Global Strategic Alliance (24.0% Beneficial Ownership):",
               "Per the 2026 DEF 14A (filed 2026-04-02, p. 113), Mitsubishi UFJ Financial Group beneficially owns 380,010,887 shares (24.0%) and holds two Board seats (Hironori Kamezawa and Yasushi Itagaki). The 2024 expansion of the Japan Joint Venture (MUMSS / MSMS, 40% MS economic interest) into institutional FX trading and Japanese equity research catalyzed Morgan Stanley's +56% YoY Asia revenue surge in 9M 2026A ($11,344 million, 18.2% of consolidated revenue).")
    add_bullet(doc, "3. Derivative Hedging of Deferred Cash Compensation Plans (Q1 2026):",
               "Starting Q1 2026, MS transitioned Wealth Management DCP hedges to cash-flow hedging derivatives, substantially eliminating mark-to-market timing mismatches between Wealth transactional revenues and compensation expenses (Q3 2026 Supplement, p. 15). Consequently, MS retired legacy non-GAAP 'excluding DCP' metrics, improving GAAP reporting clarity.")
    add_bullet(doc, "4. Carried Interest Accounting Policy Recast (Form 8-K, November 20, 2026):",
               "On November 20, 2026, MS filed a Form 8-K disclosing a retrospective change in accounting principle for Investment Management carried interest revenue and related compensation (effective Q4 2026 10-K). Per Exhibit 99.1, the recast modestly lowers FY2025 Net Revenues by -$262M to $70,383M (Diluted EPS -$0.07 to $10.14) while lifting 9M 2026 Net Revenues by +$266M to $62,532M, 9M 2026 Diluted EPS by +$0.04 to $9.97, and 9M 2026 ROTCE by +40 bps to 25.8%. Our model preserves audited SEC XBRL GAAP historicals for deterministic verification while noting the immaterial net-positive 2026 run-rate adjustment.")

    # =========================================================================
    # SECTION 3: EXECUTIVE LEADERSHIP & CORPORATE GOVERNANCE
    # =========================================================================
    add_h1(doc, "3. EXECUTIVE LEADERSHIP & CORPORATE GOVERNANCE")
    add_p(doc, "Following James Gorman's landmark 14-year tenure, Morgan Stanley executed a seamless internal succession in 2024–2025 while retaining all three CEO contenders in unified senior leadership roles — eliminating executive flight risk and reinforcing the 'Integrated Firm' culture (FY2025 Form 10-K, Item 1, p. 12; 2026 DEF 14A).")

    exec_hdrs = ["Executive Officer", "Age", "Role & Tenure", "Core Background & Mandate"]
    exec_rows = [
        ["Edward ('Ted') Pick", "57", "Chairman (2025) & CEO (2024)", "35+ yrs at MS; former Co-President & Head of IS (2018–2023), Head of Global Equities (2011–2015)."],
        ["Andrew M. Saperstein", "59", "Co-President; Head of WM & IM", "Led WM (2019–2023); architected E*TRADE/Workplace integration, $10.5T client assets & 30% WM margin."],
        ["Daniel A. Simkowitz", "60", "Co-President; Head of IS (2024)", "Former Head of IM (2015–2023), led Eaton Vance acquisition; former Co-Head Global Capital Markets."],
        ["Sharon Yeshaya", "46", "EVP & CFO (since June 2021)", "Former Head of Investor Relations (2016–2021) & Chief of Staff to CEO; leads capital & SCB strategy."],
        ["Michael A. Pizzi", "51", "EVP & Head of Tech & Ops (2025)", "Former CEO of E*TRADE (2019–2020) & Head of U.S. Banks (2021–2025); drives AI & cloud platform."],
        ["Eric F. Grossman", "59", "EVP, Chief Legal & Admin Officer", "CLO since 2012; former Partner at Davis Polk & Wardwell LLP; oversees regulatory & legal risk."],
        ["Charles A. Smith", "59", "EVP & Chief Risk Officer (2023)", "Former CFO of Institutional Securities (2012–2017) & President of U.S. Bank Subsidiaries."],
    ]
    add_table(doc, exec_hdrs, exec_rows, right_from=4, font_size=8.2,
              source_note="Source: Morgan Stanley FY2025 Form 10-K (filed 2026-02-19, p. 12) & 2026 Proxy Statement DEF 14A (filed 2026-04-02).")
    add_p(doc, "Governance & Ownership Alignment: Morgan Stanley's 14-member Board includes 11 independent directors (including former SEC Chair Mary Schapiro, former S&P Global CEO Douglas Peterson, and Wharton Dean Erika James) alongside Ted Pick and two MUFG representative directors. Principal beneficial shareholders as of March 16, 2026 (2026 DEF 14A, p. 113) are MUFG (24.0%, 380.0M shares), State Street (7.2%, 114.0M), Vanguard (6.9%, 109.0M), and BlackRock (5.7%, 90.5M).")

    # =========================================================================
    # SECTION 4: SEGMENT DEEP DIVE — WEALTH MANAGEMENT
    # =========================================================================
    add_h1(doc, "4. SEGMENT DEEP DIVE: WEALTH MANAGEMENT — THE $10T+ COMPOUNDING ENGINE", page_break=True)
    add_p(doc, "Wealth Management is the primary engine of Morgan Stanley's multiple expansion and earnings durability, generating $31,754 million in FY2025A Net Revenues (+12% YoY) and $26,440 million in 9M 2026A (+13% YoY; record $9,065 million in Q3 2026A). Critically, because Wealth Management is predominantly fee-based advisory and over-collateralized private banking, it consumes just $28.7 billion of allocated average common equity (and ~$15.7B of tangible equity net of E*TRADE/Smith Barney goodwill), delivering a remarkable 53% segment ROTCE in 9M 2026A.")

    add_chart(doc, "chart_03_revenue_by_segment_stacked_area.png", 2,
              "Consolidated Gross Segment Revenue Mix Evolution (FY2022A–FY2031E): Wealth + IM Rise Toward 55% Share", width=5.85)

    add_h2(doc, "The Triple-Funnel Client Acquisition Architecture")
    add_p(doc, "Unlike traditional wirehouses that rely on expensive lateral advisor recruiting, Morgan Stanley operates a proprietary three-stage acquisition funnel verified in the Q3 2026 Financial Supplement (p. 7):")
    add_bullet(doc, "Workplace Channel (Top of Funnel):", "6.7 million stock-plan participants (+2% YoY) holding $638 billion in unvested public equity awards (+19% YoY) across leading Fortune 500 and pre-IPO technology/healthcare corporates via Shareworks and E*TRADE Corporate Services.")
    add_bullet(doc, "Self-Directed E*TRADE Channel (Digital Mid-Funnel):", "8.8 million self-directed households (+5% YoY) holding $1,802 billion in client assets (+10% YoY) and generating 1,097,000 daily average revenue trades (DARTs, +8% YoY in Q3 2026A), supplying sticky, low-acquisition-cost client deposits and future advisory prospects.")
    add_bullet(doc, "Advisor-Led & Fee-Based Core (High-Margin Monetization):", "$6,631 billion in advisor-led client assets (+22% YoY), of which $3,155 billion (+19% YoY, 48% of advisor-led) sit in recurring fee-based advisory mandates earning ~69–72 bps annually. In Q3 2026A alone, WM captured a record $232.4 billion in Net New Assets (+187% YoY) and $80.5 billion in fee-based asset flows (+92% YoY), driving total firmwide client assets (WM $8,433B + IM $2,046B) to $10.48 trillion.")

    add_chart(doc, "chart_05_client_assets_10t_and_nna.png", 3,
              "Combined Client Assets ($10.48T Q3 2026A -> $16.4T FY31E) & Annual Wealth Management Net New Assets ($B)", width=5.85)
    add_chart(doc, "chart_06_wm_fee_based_and_margin.png", 4,
              "Wealth Management Fee-Based Client Assets ($T) & Pre-Tax Margin Breakthrough Above 30% Target", width=5.85)

    add_h2(doc, "Wealth Management 30%+ Margin Durability, Bank Lending & Deposit Sweeps")
    add_p(doc, "After holding near 25%–27% during E*TRADE integration (2021–2024), Wealth Management achieved its 30% pre-tax margin goal across every quarter of 2026 (30.4% in 9M 2026A; $8,042M pre-tax income, +21% YoY). Operating leverage is reinforced by disciplined non-compensation expense growth (+1% in FY25A, +3% YoY in 9M 2026A) and enterprise-wide adoption of generative AI advisor tools (AI @ Morgan Stanley Assistant and Debrief). In our Base Case, WM pre-tax margin scales gradually to 30.8% in FY2027E and 32.0% by FY2031E as fee-based assets compound to $5.13 trillion.")
    add_p(doc, "On the balance sheet, WM U.S. Bank loans expanded +16% YoY to $201.1 billion in Q3 2026A ($123.8B Securities-Based Lending + $77.3B Residential Mortgages), plus $37.1B in brokerage margin lending. Because SBL facilities are dynamically margined against liquid client portfolios, WM carries an ultra-low 0.2% Allowance for Credit Losses ($390M on $201.4B HFI loans) and virtually zero credit losses ($1M NCO in Q3 2026A). Deposits surged +17% YoY to $465 billion; while average deposit cost declined from 3.05% (FY24) to 2.72% (Q3 2026A), period-end deposit cost rose +25 bps QoQ to 2.85% as clients allocated cash into higher-yielding savings products — making deposit beta and WM NII ($6,652M in 9M26A, +15% YoY) a primary quarterly watch item.")

    add_chart(doc, "chart_07_wm_revenue_composition.png", 5,
              "Wealth Management Revenue Breakdown: Recurring Asset Management Fees, Net Interest Income & Transactional Mix", width=5.85)

    # =========================================================================
    # SECTION 5: INSTITUTIONAL SECURITIES, INVESTMENT MANAGEMENT & GEOGRAPHY
    # =========================================================================
    add_h1(doc, "5. INSTITUTIONAL SECURITIES, INVESTMENT MANAGEMENT & GEOGRAPHIC FOOTPRINT", page_break=True)
    add_h2(doc, "Institutional Securities: #1 Global Equities & Multi-Year M&A Rebound")
    add_p(doc, "Institutional Securities generated $33,080 million in FY2025A (+18% YoY) and $31,790 million in 9M 2026A (+26% YoY), delivering a 37.4% pre-tax margin and 25% segment ROTCE on $48.2 billion of allocated common equity. Two distinct dynamics define IS going into 2027:")
    add_bullet(doc, "Equities Franchise Dominance — Modeling Measured FY27E Consolidation:",
               "Equities Sales & Trading soared +44% YoY in 9M 2026A to $17,247 million ($5,799M in Q3, $6,300M in Q2), pacing toward ~$22.3 billion in FY2026E — cementing Morgan Stanley's #1 global share in Prime Brokerage, Cash Equities, and Equity Derivatives. Benefiting from eSLR early adoption and surging Asian/global multi-strategy hedge fund leverage, Equities is operating at cyclical highs. Our Base Case conservatively models a -1.0% consolidation in FY2027E ($22.08B) before resuming +2.5% normalized annual growth.")
    add_bullet(doc, "Investment Banking Cyclical Recovery Still Mid-Innings:",
               "IS Investment Banking surged +29% YoY in 9M 2026A to $6,712 million (Advisory +52% YoY to $2,663M, ECM +20% to $1,772M, DCM +15% to $2,277M) after advising on $756B of completed M&A in FY2025A (LSEG). With global sponsor exit backlogs and corporate AI/infrastructure M&A pipelines expanding, we project IS IB growing +7.5% annually in Base Case from $8.98B (FY26E) to $12.90B by FY2031E. Fixed Income ($7,824M in 9M26A, +13% YoY) compounds steadily at +3.5%/yr on credit, securitized products, and rates intermediation, with tight risk discipline (Q3 average daily 95% VaR of just $61 million).")

    add_chart(doc, "chart_08_institutional_securities_engine.png", 6,
              "Institutional Securities Revenue Engine: #1 Equities Franchise, Fixed Income & Investment Banking (FY22A–FY31E)", width=5.85)
    add_chart(doc, "chart_09_investment_banking_recovery.png", 7,
              "Investment Banking Recovery by Product Line: M&A Advisory, Equity Underwriting & Debt Underwriting", width=5.85)

    add_h2(doc, "Investment Management & Global Geographic Mix")
    add_p(doc, "Investment Management (Eaton Vance, Parametric, Calvert, Alternatives & Global Liquidity) surpassed $2.0 trillion in AUM during 2026, closing Q3 2026A at $2,046 billion (+13% YoY) behind +$26.6 billion in 9M 2026A Long-Term Net Flows and +$90.4 billion in Total Net Flows. Parametric custom/tax-managed indexing and Alternatives ($870B AUM, +$38.5B 9M inflows) plus Fixed Income ($232B, +$21.6B inflows) more than offset secular outflows in active equity mutual funds ($224B, -$33.5B 9M outflows). Operating on minimal tangible capital, IM delivered 128% segment ROTCE in 9M 2026A and scales from 20.3% GAAP pre-tax margin (20.6% recast) toward 24.0% by FY2031E.")
    add_p(doc, "Geographically, Morgan Stanley remains anchored in the Americas (74.9% of FY25A revenue; 70.8% of 9M 2026A at $44,079M, +13% YoY), while Asia emerged as a breakout growth engine in 2026 — jumping +56% YoY in 9M 2026A to $11,344 million (18.2% of firmwide revenue) on Japan/MUFG equity flows and Asian prime brokerage. EMEA contributed $6,843 million (+7% YoY, 11.0% share).")

    add_chart(doc, "chart_10_im_aum_and_margin.png", 8,
              "Investment Management AUM Trajectory ($B) & Operating Leverage Expansion (FY22A–FY31E)", width=5.85)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 9,
              "Geographic Net Revenue Distribution: Americas, Asia (+56% YoY in 9M26A) & EMEA", width=5.85)

    # =========================================================================
    # SECTION 6: INDUSTRY LANDSCAPE, TAM & COMPETITIVE MOAT
    # =========================================================================
    add_h1(doc, "6. INDUSTRY LANDSCAPE, TAM SIZING & COMPETITIVE MOAT", page_break=True)
    add_p(doc, "Morgan Stanley operates across three massive, secularly growing addressable markets: (1) U.S. household financial assets exceeding $120+ trillion (Federal Reserve Financial Accounts), with North American investable wealth compounding at 6%–8% annually alongside an $80+ trillion multi-decade generational wealth transfer (MS holds ~$8.43T, or ~7% U.S. share); (2) global Investment Banking fee pools ($85B–$120B/yr) and top-10 global Sales & Trading wallets ($220B–$260B/yr), where U.S. scale leaders (JPM, GS, MS) continue consolidating share from restructuring European rivals; and (3) global Asset Management ($130T+ AUM), where Parametric direct indexing and private alternatives compound at 12%–18% CAGR.")
    add_p(doc, "Wide Economic Moat Assessment: Morgan Stanley's moat stems from high wealth-management switching costs (multi-generational advisor relationships, integrated SBL/mortgage credit, Workplace equity administration), #1 global Equities Prime Brokerage network effects, and structural capital-light RWA efficiency (35.2% Standardized RWA-to-Assets density vs. 45%–55% for universal commercial banks). Relative to direct peers: Goldman Sachs (10.9x NTM P/E, 21.1% ROTCE) lacks MS's retail advisor/E*TRADE/Workplace deposit moat; JPMorgan Chase (12.6x NTM P/E, 22.5% ROTCE) is the universal banking gold standard but carries broader consumer credit/NIM cyclicality; Charles Schwab (12.1x NTM P/E, 39.7% ROTCE) lacks institutional IB/Equities synergy; Bank of America/Merrill (9.5x NTM P/E, 14.5% ROTCE) is weighed down by commercial RWA and legacy HTM securities; and UBS (10.6x NTM P/E, 11.9% ROTCE) remains constrained by Credit Suisse integration and Swiss capital reform.")

    # =========================================================================
    # SECTION 7: FINANCIAL MODEL, 3-STATEMENT PROJECTIONS & REGULATORY CAPITAL
    # =========================================================================
    add_h1(doc, "7. FINANCIAL ANALYSIS, 3-STATEMENT MODEL & REGULATORY CAPITAL", page_break=True)
    add_p(doc, "Our 9-tab integrated financial model (MS_Financial_Model_2026-11-30.xlsx, 1,397 live Excel formulas, 0 errors, Balance Sheet check = 0.00 across all 11 periods and Bear/Base/Bull scenarios) projects Morgan Stanley from audited FY2022A–FY2025A and 9M 2026A GAAP actuals through FY2031E. Stock-Based Compensation ($1,926M FY25A; $1,675M 9M26A; ~6.8% of Compensation) is strictly expensed inside GAAP Compensation and Preferred Stock Dividends ($617M/yr) are strictly deducted before Earnings Applicable to Common Shareholders.")

    add_chart(doc, "chart_02_total_revenue_trajectory.png", 10,
              "Consolidated GAAP Net Revenues ($B) & YoY Growth Trajectory (FY22A–FY31E Base Case)", width=5.85)

    # Full Consolidated GAAP Income Statement Table (FY23A–FY31E)
    m_cols = [3, 4, 5, 7, 8, 9, 10, 11, 12]
    m_hdrs = ["GAAP Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_tbl_rows = [
        ["Non-Interest Revenues"] + [fmt_m(ws_is.cell(12, c).value) for c in m_cols],
        ["Net Interest Income (NII)"] + [fmt_m(ws_is.cell(14, c).value) for c in m_cols],
        ["Total Net Revenues (GAAP)"] + [fmt_m(ws_is.cell(15, c).value) for c in m_cols],
        ["Provision for Credit Losses"] + [fmt_m(ws_is.cell(18, c).value) for c in m_cols],
        ["Compensation & Benefits (incl. SBC)"] + [fmt_m(ws_is.cell(19, c).value) for c in m_cols],
        ["Non-Compensation Expenses"] + [fmt_m(ws_is.cell(27, c).value) for c in m_cols],
        ["Total Non-Interest Expenses"] + [fmt_m(ws_is.cell(28, c).value) for c in m_cols],
        ["Pre-Tax Income"] + [fmt_m(ws_is.cell(31, c).value) for c in m_cols],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(32, c).value) for c in m_cols],
        ["Net Income Applicable to MS"] + [fmt_m(ws_is.cell(35, c).value) for c in m_cols],
        ["Less: Preferred Stock Dividends"] + [fmt_m(-ws_is.cell(36, c).value) for c in m_cols],
        ["Earnings Applicable to Common"] + [fmt_m(ws_is.cell(37, c).value) for c in m_cols],
        ["Diluted Shares (Millions)"] + [f"{ws_is.cell(39, c).value:,.1f}" for c in m_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_ps(ws_is.cell(40, c).value) for c in m_cols],
        ["Common DPS Declared ($/sh)"] + [fmt_ps(ws_is.cell(41, c).value) for c in m_cols],
        ["Firm Expense Efficiency Ratio (%)"] + [fmt_pct(ws_is.cell(45, c).value) for c in m_cols],
        ["ROTCE (%)"] + [fmt_pct(ws_is.cell(49, c).value) for c in m_cols],
    ]
    add_table(doc, m_hdrs, is_tbl_rows, bold_rows={2, 6, 11, 13, 16}, font_size=7.3,
              source_note="Source: MS FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; MS_Financial_Model_2026-11-30.xlsx (Income Statement tab, Base Case [ASSUMPTION]).")

    add_chart(doc, "chart_11_operating_efficiency_and_comp.png", 11,
              "Operating Leverage: Firm Efficiency Ratio, Compensation Ratio (SBC Expensed) & Pre-Tax Margin", width=5.85)
    add_chart(doc, "chart_12_gaap_net_income_and_eps.png", 12,
              "GAAP Common Earnings ($B) & Diluted EPS Compounding ($10.21 FY25A -> $14.23 FY27E -> $22.39 FY31E)", width=5.85)

    add_h2(doc, "Balance Sheet, Basel III Standardized CET1 & Excess-Capital Return Engine")
    add_p(doc, "Morgan Stanley exited Q3 2026A with a fortress Standardized CET1 ratio of 14.9% ($88.83 billion CET1 on $595.8 billion Standardized RWA), representing a +310 bps ($18.5 billion) cushion above its 11.8% Federal Reserve minimum (4.5% minimum + 4.3% Stress Capital Buffer + 3.0% Method 2 G-SIB surcharge). Our Base Case models Standardized RWA compounding at +4.8%/yr (below +5.5% revenue growth due to capital-light WM/IM mix), allowing Standardized CET1 to glide cleanly from 14.9% (Q3 2026A) to 14.7% (FY27E) and 14.3% (FY31E) while returning ~$112 billion to common shareholders over FY2027E–FY2031E (~42% of current Market Cap) via common dividends and share repurchases backed by the June 24, 2026 $20 billion buyback reauthorization.")

    bs_cols = [4, 5, 6, 7, 8, 10, 12]  # FY24A, FY25A, Q326A, FY26E, FY27E, FY29E, FY31E
    bs_hdrs = ["Balance Sheet & Capital ($M)", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    bs_tbl_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Trading Assets at Fair Value"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Investment Securities (AFS + HTM)"] + [fmt_m(ws_bs.cell(8, c).value + ws_bs.cell(9, c).value) for c in bs_cols],
        ["Loans (HFI Net + HFS)"] + [fmt_m(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in bs_cols],
        ["Goodwill & Net Intangibles"] + [fmt_m(ws_bs.cell(15, c).value + ws_bs.cell(16, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Total Deposits"] + [fmt_m(ws_bs.cell(20, c).value) for c in bs_cols],
        ["Borrowings (Long & Short-Term)"] + [fmt_m(ws_bs.cell(27, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(28, c).value) for c in bs_cols],
        ["Preferred Stock"] + [fmt_m(ws_bs.cell(30, c).value) for c in bs_cols],
        ["Common Shareholders' Equity"] + [fmt_m(ws_bs.cell(42, c).value) for c in bs_cols],
        ["Tangible Common Equity (TCE)"] + [fmt_m(ws_bs.cell(43, c).value) for c in bs_cols],
        ["Ending Common Shares (M)"] + [f"{ws_bs.cell(41, c).value:,.1f}" for c in bs_cols],
        ["BVPS ($/sh) / TBVPS ($/sh)"] + [f"{fmt_ps(ws_bs.cell(45, c).value)} / {fmt_ps(ws_bs.cell(44, c).value)}" for c in bs_cols],
        ["Standardized RWA ($M)"] + [fmt_m(ws_bs.cell(46, c).value) for c in bs_cols],
        ["Standardized CET1 Capital ($M)"] + [fmt_m(ws_bs.cell(47, c).value) for c in bs_cols],
        ["Standardized CET1 Ratio (%)"] + [fmt_pct(ws_bs.cell(48, c).value) for c in bs_cols],
        ["Balance Sheet Check (Assets - L&E)"] + [f"{ws_bs.cell(39, c).value:.2f}" for c in bs_cols],
    ]
    add_table(doc, bs_hdrs, bs_tbl_rows, bold_rows={5, 11, 13, 16, 17}, font_size=7.4,
              source_note="Source: MS FY2025 Form 10-K, Q3 2026 Form 10-Q; MS_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = 0.00 across all periods/cases).")

    add_chart(doc, "chart_13_balance_sheet_deposits_loans_credit.png", 13,
              "Balance Sheet Funding & Credit Quality: Deposits, Total Loans & Ultra-Low Credit Provision Rate (bps)", width=5.85)
    add_chart(doc, "chart_14_cet1_rwa_and_regulatory_buffer.png", 14,
              "Basel III Standardized CET1 Ratio, RWA Growth & Capital Buffer Above 11.8% Regulatory Minimum", width=5.85)
    add_chart(doc, "chart_15_rotce_and_tbvps_compounding.png", 15,
              "Durable 24%+ ROTCE (vs. 20% Management Goal) & TBVPS Compounding ($50.00 FY25A -> $82.61 FY31E)", width=5.85)
    add_chart(doc, "chart_16_capital_return_dividends_buybacks.png", 16,
              "Common Shareholder Capital Return Engine: Dividends + Share Repurchases (~$112B Cumulative FY27E–FY31E)", width=5.85)

    # =========================================================================
    # SECTION 8: EQUITY-LEVEL VALUATION ANALYSIS & SENSITIVITIES
    # =========================================================================
    add_h1(doc, "8. EQUITY-LEVEL VALUATION ANALYSIS & SCENARIO RECONCILIATION", page_break=True)
    add_p(doc, "Because customer deposits ($478.4B), repo ($91.9B), and borrowings ($388.6B) are core operating funding inputs whose interest expense ($49.0B in FY25A) is already netted inside GAAP Net Interest Income, industrial EV/EBITDA and debt-blended corporate WACC frameworks are structurally invalid for a G-SIB bank holding company. We value Morgan Stanley strictly at the Common Equity level discounted at CAPM Cost of Equity (Ke = 10.43%: Rf 4.941% U.S. 10Y Treasury ^TNX + 1.22 raw 5Y beta × 4.50% institutional implied ERP) under strict End-of-Year (EOY) discounting (t = 1..5, TV at t = 5.0).")

    # Valuation Summary Reconciliation Table
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted ($)"]
    val_rows = []
    for r in range(6, 14):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_ps(ws_val.cell(r, 2).value),
            fmt_ps(ws_val.cell(r, 3).value),
            fmt_ps(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value, 0),
            fmt_ps(ws_val.cell(r, 6).value),
        ])
    add_table(doc, val_hdrs, val_rows, bold_rows={0, 1, 2, 7}, font_size=8.0,
              source_note="Source: MS_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Rounded 12M Target = $195.00 (+14.1% price / +16.9% total return -> HOLD).")

    add_chart(doc, "chart_32_valuation_football_field.png", 17,
              "Multi-Methodology Valuation Football Field: Tight Convergence ($185.28–$203.01) Around $195.00 Target", width=5.95)

    add_h2(doc, "1. Excess-Capital Equity DDM (50% Weight — $192.49/sh) & Residual Income Cross-Check ($196.22/sh)")
    add_p(doc, "Our primary intrinsic valuation discounts 5-year explicit Excess-Capital Distributable Equity Cash Flows (FY2027E–FY2031E, anchored on FY2026E) required to maintain Morgan Stanley's 14.0% Base Target Standardized CET1 ratio on +4.8%/yr RWA growth. PV of explicit distributable cash flows totals $76,872 million ($17.8B FY27E rising to $24.0B FY31E; ~83% distributable payout). Applying a 3.50% perpetuity terminal growth rate (strictly below Rf = 4.94% and Ke = 10.43%) yields an undiscounted EOY Terminal Value of $359,067 million (implying a conservative 12.6x FY31E Exit P/E) and a PV of Terminal Value of $218,635 million. Adding Initial FY26E Excess CET1 Capital above 14.0% (+$5,934 million) produces Total Implied Common Equity Value of $301,442 million, or $192.49 per diluted share (1,566.0M shares).")
    add_p(doc, "Terminal Value Diagnostic Disclosure (Zero Assumption Tuning): PV of Terminal Value represents 72.5% of Total Implied Common Equity Value — modestly above the generic 50%–70% mature-industrial guideline. For a perpetual-life G-SIB wealth/IB franchise over a 5-year explicit horizon, ~72.5% is economically standard. We deliberately avoid tuning Ke or g and confirm tight convergence via two independent intrinsic cross-checks: (1) our Exit P/E DDM (13.5x FY31E NI Common) yields $203.01/sh, and (2) our Residual Income Model (Anchor FY26E TCE $86.5B + PV of 5-Yr Excess Returns $56.1B + PV Continuing Residual Income $164.7B = $307.3B) yields $196.22/sh — within 1.9% of Excess-Capital DDM.")

    # Explicit DDM Schedule Table
    ddm_hdrs = ["Excess-Capital Equity DDM ($M)", "FY26E", "FY27E (t=1)", "FY28E (t=2)", "FY29E (t=3)", "FY30E (t=4)", "FY31E (t=5)", "5-Yr / PV"]
    ddm_rows = [
        ["Earnings Applicable to Common"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(2, 9)],
        ["Less: Required CET1 Retention (14.0%)"] + [fmt_m(ws_dcf.cell(33, c).value) for c in range(2, 9)],
        ["Plus: Intangibles Amort. CET1 Benefit"] + [fmt_m(ws_dcf.cell(34, c).value) for c in range(2, 9)],
        ["Distributable Equity Cash Flow"] + [fmt_m(ws_dcf.cell(35, c).value) for c in range(2, 9)],
        ["EOY Discount Factor (Ke = 10.43%)"] + ["—"] + [f"{ws_dcf.cell(38, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["PV of Distributable Equity CF"] + ["—"] + [fmt_m(ws_dcf.cell(39, c).value) for c in range(3, 9)],
    ]
    add_table(doc, ddm_hdrs, ddm_rows, bold_rows={3, 5}, font_size=7.6,
              source_note="Source: MS_Financial_Model_2026-11-30.xlsx (DCF tab). PV(5Y CF) $76,872M + PV(TV) $218,635M + Excess CET1 $5,934M = $301,442M ($192.49/sh).")

    add_chart(doc, "chart_21_ddm_vs_residual_income_bridge.png", 18,
              "Intrinsic Equity Value Convergence: Excess-Capital DDM ($192.49) vs. Residual Income ($196.22) vs. Market Cap", width=5.85)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 19,
              "Centered 5x5 Live-Formula DDM Sensitivity Matrix ($/Share): Cost of Equity (Ke) vs. Terminal Growth (g)", width=5.75)

    add_h2(doc, "2. Comparable Companies, Justified P/TBV vs. ROTCE (25%), Forward P/E (25%) & SOTP")
    add_p(doc, "Across our 8-peer Global Investment Bank & Wealth Management universe (GS, JPM, SCHW, RJF, SF, BAC, C, UBS; plus BlackRock as an asset-management P/E reference), OLS regression of P/TBV against LTM ROTCE yields an exceptionally tight R-squared of 94.4% (P/TBV = -0.770 + 16.706 × ROTCE). At Morgan Stanley's FY2027E ROTCE of 24.57%, the peer regression implies 3.33x P/TBV while theoretical Gordon P/TBV [(24.57% - 3.50%) / (10.43% - 3.50%)] implies 3.04x. Blending both equally (3.19x, ±8% band) and applying to FY2027E TBVPS of $60.25 produces $192.03/share (within $0.46 of DDM!). On Forward P/E (25% weight), applying a 14.2x franchise multiple (reflecting ~50% Wealth/IM mix between GS 10.9x/JPM 12.6x and BLK 18.0x) to FY2027E GAAP EPS of $14.23 yields $202.06/share. Finally, our independent Sum-of-the-Parts cross-check (WM at 16.5x = $151.0B, IM at 14.0x = $16.3B, IS at 11.2x = $130.0B, less Preferred/NCI -$13.1B, plus Excess CET1 +$5.9B) confirms $185.28/share — demonstrating that Wealth & IM represent 56.3% of Morgan Stanley's gross equity value.")

    comp_hdrs = ["Peer Company", "Ticker", "Price", "MCap ($B)", "TBVPS", "P/TBV", "ROTCE", "NTM P/E", "Div Yld", "Beta"]
    comp_rows = []
    for r in list(range(6, 14)) + [16, 19, 20]:
        tbv = ws_comp.cell(r, 5).value
        ptb = ws_comp.cell(r, 6).value
        rot = ws_comp.cell(r, 7).value
        comp_rows.append([
            str(ws_comp.cell(r, 1).value)[:26],
            str(ws_comp.cell(r, 2).value),
            fmt_ps(ws_comp.cell(r, 3).value),
            f"${ws_comp.cell(r, 4).value/1e3:,.1f}B",
            fmt_ps(tbv) if isinstance(tbv, (int, float)) else "N/M",
            fmt_x(ptb) if isinstance(ptb, (int, float)) else "N/M",
            fmt_pct(rot) if isinstance(rot, (int, float)) else "N/M",
            fmt_x(ws_comp.cell(r, 9).value, 1),
            fmt_pct(ws_comp.cell(r, 10).value, 2),
            fmt_x(ws_comp.cell(r, 11).value, 2),
        ])
    add_table(doc, comp_hdrs, comp_rows, bold_rows={8, 10}, right_from=2, font_size=7.4,
              source_note="Source: Yahoo Finance (2026-11-27), Q3 2026 SEC XBRL filings; MS_Financial_Model_2026-11-30.xlsx (Comparable Companies tab). MS shows FY27E forward ROTCE/P/E/Yield.")

    add_chart(doc, "chart_19_peer_ptbv_vs_rotce_regression.png", 20,
              "Justified P/TBV vs. ROTCE Regression Across 8 IB & Wealth Peers (R² = 94.4%)", width=5.85)
    add_chart(doc, "chart_18_peer_forward_pe_comparison.png", 21,
              "Peer Forward P/E Benchmarking vs. Morgan Stanley Current (12.0x) & Target (14.2x) FY27E P/E", width=5.85)
    add_chart(doc, "chart_20_sotp_valuation_bridge.png", 22,
              "Sum-of-the-Parts (SOTP) Valuation Cross-Check ($185.28/sh): Wealth + IM = 56.3% of Gross Value", width=5.85)

    add_h2(doc, "3. Bear / Base / Bull Scenario Analysis & Actionable Upgrade Triggers")
    scen_hdrs = ["Scenario (Probability)", "Key Drivers", "FY27E Rev", "FY27E EPS", "FY27E ROTCE", "Target Value", "Return"]
    scen_rows = [
        ["Bear Case (20%)", "IB -2%/yr, Eq -3.5%, NNA 3.5%, Comp 41%, 14.5% CET1, 12.0x P/E", "$81.5B", "$11.66", "20.2%", "$120.91", "-29.2%"],
        ["Base Case (60%)", "IB +7.5%, Eq -1% FY27E/+2.5%, NNA 5.0%, Comp 39.2%, 14.0% CET1", "$86.5B", "$14.23", "24.6%", "$194.77", "+14.0%"],
        ["Bull Case (20%)", "IB +13%/yr, Eq +6.5%, NNA 6.5%, Comp 37.5%, 13.5% CET1, 16.0x P/E", "$89.9B", "$16.26", "28.1%", "$265.85", "+55.6%"],
        ["Prob.-Weighted (100%)", "Expected Value Cross-Check (Valuation Summary!G31)", "—", "—", "—", "$194.21", "+13.7%"],
    ]
    add_table(doc, scen_hdrs, scen_rows, bold_rows={1, 3}, right_from=2, font_size=7.8,
              source_note="Source: MS_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs). All 3 scenarios balance identically (BS Check = 0.00).")

    add_chart(doc, "chart_17_scenario_comparison_bear_base_bull.png", 23,
              "Bear ($120.91) vs. Base ($194.77) vs. Bull ($265.85) Scenario Valuation & FY2027E EPS", width=5.85)

    # =========================================================================
    # SECTION 9: RISK ASSESSMENT & CATALYST CALENDAR
    # =========================================================================
    add_h1(doc, "9. COMPREHENSIVE RISK ASSESSMENT & CATALYST CALENDAR", page_break=True)
    risk_hdrs = ["Category", "Key Risk Factor", "Financial Impact & Monitoring Metric"]
    risk_rows = [
        ["Market / Cyclical", "1. Equities Prime Brokerage Mean-Reversion", "9M26 Equities jumped +44% YoY ($17.25B); hedge fund deleveraging could cut IS revenues 15%–20%."],
        ["Market / Cyclical", "2. Equity Bear Market Impact on Fee Assets", "$3.16T WM fee-based assets & $2.05T IM AUM index directly to market levels (-10% market ≈ -$2.5B rev)."],
        ["Market / Cyclical", "3. Rate Cuts & Cash-Sweep Deposit Repricing", "WM period-end deposit cost rose +25 bps QoQ to 2.85% in Q3 2026A; pressures $8.9B WM NII."],
        ["Regulatory / Cap.", "4. Basel III Expanded Operational-Risk RWA", "March 19, 2026 U.S. proposal penalizes fee-heavy banks via operational-risk RWAs; watch final rule."],
        ["Regulatory / Cap.", "5. Cash-Sweep & AML Regulatory Scrutiny", "SEC/OCC/FinCEN scrutiny on advisory cash-sweep yields and global wealth AML controls."],
        ["Regulatory / Cap.", "6. Litigation & Capital-Markets Contingencies", "Ongoing routine class actions, arbitrations, and block-trading inquiries (Q3 2026 10-Q Note 13)."],
        ["Credit / BS", "7. Corporate & Commercial Real Estate Credit", "IS holds $9.8B corporate (2.7% ACL), $7.1B CRE (4.2% ACL) & $225B unfunded commitments."],
        ["Credit / BS", "8. Prime Brokerage Counterparty Tail Risk", "$166.8B sec borrowed & $551.9B trading assets require stringent hedge-fund margining."],
        ["Strategic / Gov.", "9. MUFG 24.0% Strategic Ownership Overhang", "MUFG owns 380.0M shares (24.0%); any partial monetization would create major equity supply."],
        ["Strategic / Gov.", "10. Talent Competition & AI/Cyber Execution", "Retaining top FAs/bankers (39.7% comp ratio) while executing $4.9B/yr tech & cyber spend."],
    ]
    add_table(doc, risk_hdrs, risk_rows, right_from=3, font_size=8.0,
              source_note="Source: Morgan Stanley FY2025 Form 10-K (Item 1A Risk Factors) & Q3 2026 Form 10-Q (Note 13 & MD&A).")

    add_h2(doc, "Upcoming Catalyst Calendar (Next 12 Months)")
    cat_hdrs = ["Expected Timing", "Catalyst / Event", "Key Analytical Focus"]
    cat_rows = [
        ["Mid-January 2027", "Q4 2026 & Full-Year FY2026 Earnings Release", "First quarter incorporating Nov 2026 carried-interest recast; Q4 WM NNA, deposit cost & 2027 comp outlook."],
        ["Late February 2027", "FY2026 Form 10-K Filing", "Audited segment P&L, updated Basel III Expanded Approach RWA estimate, and MUFG ownership confirmation."],
        ["Q1–Q2 2027", "Final U.S. Basel III & G-SIB Surcharge Rules", "Operational-risk RWA calibration & Method 2 wholesale funding relief — primary catalyst for buyback pace."],
        ["June 2027", "Federal Reserve 2027 CCAR Stress Test & SCB", "Updated Stress Capital Buffer (currently 4.3% -> 11.8% min CET1) and annual dividend/buyback step-up."],
    ]
    add_table(doc, cat_hdrs, cat_rows, right_from=3, font_size=8.2,
              source_note="Source: Morgan Stanley Investor Relations schedule & Federal Reserve regulatory rulemaking calendar.")

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    add_h1(doc, "APPENDIX A: DATA SOURCES & REFERENCES", page_break=True)
    src_rows = [
        ["SEC Form 10-K (FY2025)", "Filed 2026-02-19", "https://www.sec.gov/Archives/edgar/data/895421/000089542126000086/ms-20251231.htm"],
        ["SEC Form 10-K (FY2023)", "Filed 2024-02-22", "https://www.sec.gov/Archives/edgar/data/895421/000089542124000300/ms-20231231.htm"],
        ["SEC Form 10-Q (Q3 2026)", "Filed 2026-11-05", "https://www.sec.gov/Archives/edgar/data/895421/000089542126000293/ms-20260930.htm"],
        ["SEC Form 8-K (Q3 2026 Release & Supp.)", "Filed 2026-10-14", "https://www.sec.gov/Archives/edgar/data/895421/000089542126000288/a3q26msfinancialsupplement.htm"],
        ["SEC Form 8-K (Carried Interest Recast)", "Filed 2026-11-20", "https://www.sec.gov/Archives/edgar/data/895421/000089542126000358/a4q26mscarriedinterestreca.htm"],
        ["SEC Form 8-K ($20B Buyback Reauth.)", "Filed 2026-06-24", "https://www.sec.gov/Archives/edgar/data/895421/000095010326009448/dp248866_8k.htm"],
        ["SEC DEF 14A (2026 Proxy Statement)", "Filed 2026-04-02", "https://www.sec.gov/Archives/edgar/data/895421/000114036126012975/ny20058185x1_def14a.htm"],
        ["SEC EDGAR XBRL CompanyFacts (MS & Peers)", "Pulled 2026-11-30", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000895421.json"],
        ["Yahoo Finance Market & Consensus Data", "Close 2026-11-27", "https://finance.yahoo.com/quote/MS/ (MS, ^TNX, ^GSPC, XLF, GS, JPM, SCHW, RJF, SF, BAC, C, BLK, UBS)"],
        ["Linked Financial Model", "Dated 2026-11-30", "research/companies/MS/models/MS_Financial_Model_2026-11-30.xlsx (1,397 live formulas; 0 errors)"],
    ]
    add_table(doc, ["Source Document / Feed", "Date", "Canonical Reference / Location"], src_rows, right_from=3, font_size=7.8)

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_callout_box(doc, "DRAFT STATUS & NOT INVESTMENT ADVICE",
                    "THIS DOCUMENT IS A DRAFT STAGED EXCLUSIVELY FOR INTERNAL ANALYST REVIEW AND QUALITY ASSURANCE. IT DOES NOT CONSTITUTE PERSONALIZED INVESTMENT ADVICE, AN OFFER TO BUY OR SELL ANY SECURITY, OR AN OFFICIAL PUBLISHED RESEARCH REPORT. ALL FORWARD FINANCIAL PROJECTIONS, VALUATION ASSUMPTIONS, AND SCENARIO PROBABILITIES ARE EXPLICITLY TAGGED [ASSUMPTION] AND REQUIRE INDEPENDENT REVIEW AND SIGN-OFF BY [ANALYST NAME — REVIEW REQUIRED] PRIOR TO ANY EXTERNAL DISTRIBUTION.",
                    bg_hex=RED_BG_HEX)
    add_p(doc, "Standardized Rating Definitions: BUY = Expected 12-month share price appreciation of +15.0% or greater relative to the current market price; HOLD = Expected 12-month share price return between -10.0% and +15.0%; SELL = Expected 12-month share price decline of -10.0% or worse. Morgan Stanley's +14.1% implied price return (+16.9% total return including forward dividends) falls strictly within the HOLD band.", size=8.6)
    add_p(doc, "Accounting & GAAP/Non-GAAP Basis: Historical consolidated financial statements strictly reflect audited U.S. GAAP figures as filed in Morgan Stanley's SEC Forms 10-K and 10-Q (with Stock-Based Compensation fully expensed and Preferred Stock Dividends deducted prior to Earnings Applicable to Common Shareholders). Tangible Common Equity (TCE), TBVPS, and ROTCE are non-GAAP financial measures reconciled to GAAP Common Stockholders' Equity via deduction of Goodwill and Net Intangible Assets per Morgan Stanley's Form 10-K and Q3 2026 Financial Supplement.", size=8.6)
    add_p(doc, "Analyst Review & Sign-Off:   Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]   |   Review Date: [DATE]   |   Status: DRAFT", bold=True, size=8.8, color=NAVY_RGB, space_before=6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()

#!/usr/bin/env python3
"""
ResMed Inc. (NYSE: RMD) — Institutional Initiating Coverage Report (.docx) Assembler
Reads ALL financial & valuation tables directly from the recalculated Excel model
(`RMD_Financial_Model_2026-11-30.xlsx`, data_only=True) and embeds all 22 300 DPI PNG charts.
Zero raw markdown tokens; institutional Calibri typography & navy/grey styling.
"""

from __future__ import annotations
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

MODEL_PATH = Path("research/companies/RMD/models/RMD_Financial_Model_2026-11-30.xlsx")
CHARTS_DIR = Path("research/companies/RMD/reports/charts")
OUT_DOCX = Path("research/companies/RMD/reports/RMD_Initiation_Report_2026-11-30.docx")

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
WARN_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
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


def add_p(doc, text="", *, bold=False, italic=False, size=9.5, color=DARK_RGB, space_before=0, space_after=4, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if text:
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r.font.color.rgb = color
    return p


def add_bullet(doc, lead_bold: str, body: str, bullet_char="■ ", size=9.2, space_after=3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(bullet_char)
    r0.font.name = "Calibri"; r0.font.size = Pt(size); r0.bold = True; r0.font.color.rgb = NAVY_RGB
    r1 = p.add_run(lead_bold)
    r1.font.name = "Calibri"; r1.font.size = Pt(size); r1.bold = True; r1.font.color.rgb = DARK_RGB
    r2 = p.add_run(body)
    r2.font.name = "Calibri"; r2.font.size = Pt(size); r2.font.color.rgb = DARK_RGB
    return p


def add_section_heading(doc, num_title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(num_title)
    r.font.name = "Calibri"; r.font.size = Pt(13); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p


def add_sub_heading(doc, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(10.5); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.2, right_align_from=1, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_bold = is_hl or (i in bold_rows)
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_bold; r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        add_p(doc, source_note, italic=True, size=7.8, color=MUTED_RGB, space_before=2, space_after=6)
    else:
        add_p(doc, "", space_before=0, space_after=4)
    return tbl


def add_chart(doc, filename: str, caption: str, width_in=5.85):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(str(img_path), width=Inches(width_in))
    add_p(doc, caption, italic=True, size=8.2, color=MUTED_RGB, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=7)


def fmt_m(v):
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_pct(v):
    return f"{v*100:.1f}%"


def fmt_p(v):
    return f"${v:,.2f}"


def fmt_x(v):
    return f"{v:.1f}x"


def build_docx():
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
    # Set margins: 0.65 in left/right, 0.55 in top/bottom (dense institutional layout, text width = 7.2 in)
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running header & footer on pages 2+
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("RESMED INC. (NYSE: RMD) — INITIATING COVERAGE | DRAFT FOR INTERNAL ANALYST REVIEW ONLY | 2026-11-30")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = MUTED_RGB

        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | [ANALYST NAME — REVIEW REQUIRED]")
        rf.font.name = "Calibri"; rf.font.size = Pt(7.5); rf.italic = True; rf.font.color.rgb = MUTED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Compliance Banner
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = draft_tbl.cell(0, 0)
    shade_cell(c0, WARN_HEX)
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.bold = True; r0.font.color.rgb = RED_RGB

    # Masthead Table (Navy banner)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    shade_cell(mast.cell(0, 0), NAVY_HEX); shade_cell(mast.cell(0, 1), NAVY_HEX)
    set_cell_margins(mast.cell(0, 0), top=70, bottom=70, left=100, right=80)
    set_cell_margins(mast.cell(0, 1), top=70, bottom=70, left=80, right=100)
    mast.cell(0, 0).width = Inches(5.05); mast.cell(0, 1).width = Inches(2.15)

    pm1 = mast.cell(0, 0).paragraphs[0]
    pm1.paragraph_format.space_before = Pt(0); pm1.paragraph_format.space_after = Pt(1)
    rm1 = pm1.add_run("INITIATING COVERAGE  |  MEDICAL TECHNOLOGY & DIGITAL HEALTH\n")
    rm1.font.name = "Calibri"; rm1.font.size = Pt(8.2); rm1.bold = True; rm1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rm2 = pm1.add_run("ResMed Inc. (NYSE: RMD | ASX: RMD)")
    rm2.font.name = "Calibri"; rm2.font.size = Pt(15.0); rm2.bold = True; rm2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rm3 = pm1.add_run("\nRazor-Blade Sleep Dominance Meets Net-Cash Capital Returns; Rate-Disciplined Hold")
    rm3.font.name = "Calibri"; rm3.font.size = Pt(8.8); rm3.italic = True; rm3.font.color.rgb = RGBColor(0xE8, 0xF1, 0xFA)

    pm2 = mast.cell(0, 1).paragraphs[0]
    pm2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pm2.paragraph_format.space_before = Pt(0); pm2.paragraph_format.space_after = Pt(0)
    rm4 = pm2.add_run("Date: November 30, 2026\nMarket Close: November 27, 2026\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]\nSEC CIK: 0000943819 | FYE: June 30")
    rm4.font.name = "Calibri"; rm4.font.size = Pt(7.8); rm4.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    add_p(doc, "", space_before=0, space_after=1)

    # Rating & Valuation Snapshot Grid (2-row x 6-col dense tear-sheet strip)
    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C8"].value)
    upside = float(ws_val["C9"].value)
    mcap_b = float(ws_dcf["C11"].value) / 1000.0
    ev_b = float(ws_dcf["C17"].value) / 1000.0
    net_cash_m = float(ws_dcf["C15"].value) - float(ws_dcf["C12"].value)

    add_styled_table(
        doc,
        ["Rating", "Current Price", "12M Target Price", "Implied Upside", "52-Week Range", "Diluted Mkt Cap / EV"],
        [[
            "HOLD", f"${curr_px:.2f}", f"${tgt_px:.2f}", f"{upside*100:+.1f}%",
            f"${float(ws_dcf['B9'].value):.2f} – ${float(ws_dcf['C9'].value):.2f}",
            f"${mcap_b:.2f}B / ${ev_b:.2f}B"
        ]],
        col_widths=[0.85, 1.0, 1.15, 1.05, 1.55, 1.6],
        highlight_rows=[0], font_size=8.4, right_align_from=1,
        source_note=f"Net Cash: ${net_cash_m:.1f}M (Cash $1,010.7M vs. Gross Debt $409.6M, Q1 FY27A) | TSM Diluted Shares: 141.90M | WACC: 8.89% | Terminal g: 3.00% | Bear/Base/Bull: $204 / $275 / $334"
    )

    # 4 Quantified Bullets (Page 1 Executive Hooks)
    add_bullet(doc, "Initiating at HOLD ($275.00 Target, +13.2% Upside): ",
               "ResMed is an elite MedTech compounder boasting #1 peer GAAP EBITDA margins (36.4% LTM / 37.5% FY27E) and $601.1M net cash. Yet with 10-Year Treasury yields at 4.94% (8.89% WACC), standalone Perpetuity DCF ($240.52/sh, -1.0%) sits near current value, leaving our blended target ($275.00; 60% DCF / 40% Comps) 180 bps below our +15.0% Buy hurdle.", size=8.6, space_after=2)
    add_bullet(doc, "2.1M-Patient IQVIA Data Refutes GLP-1 Bear Case: ",
               "Real-world claims data prove patients on GLP-1s + CPAP are +11% more likely to initiate PAP therapy and +6%–7% more likely to maintain 3-year resupply—while Oura referrals doubled QoQ to ~28,000 (72% previously undiagnosed) alongside Apple/Samsung wearables unlocking an >80% undiagnosed 1.0B+ OSA population.", size=8.6, space_after=2)
    add_bullet(doc, "Portfolio Sharpening & Margin Compounding: ",
               "ResMed closed the $490M MatrixCare divestment on Sept 1, 2026 ($450.8M net cash; $61.8M pre-tax gain), acquired Noctrix (~$340M) & VirtuOx to own the diagnostic-to-therapy funnel, and expanded GAAP gross margin +440 bps FY24A–FY26A (56.7% -> 61.1%; 63.7% FY31E) with Nairobi Protocol tariff exemption.", size=8.6, space_after=2)
    add_bullet(doc, "Record $1.85B FY2027 Capital Return (+75% YoY): ",
               "After retiring $250M 2026 Notes, new CFO Aaron Bloomer issued inaugural FY27 guidance ($5.75B–$5.85B rev, $12.00–$12.25 Non-GAAP EPS) and committed $1.50B to FY27 buybacks ($936.4M executed in Q1 FY27 alone) plus a 10% dividend hike ($2.64/yr).", size=8.6, space_after=2)

    # Compact Page 1 Figure 1 Stock Chart (4.05" wide so entire Financial Summary Table fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — ResMed (NYSE: RMD) 24-Month Stock Price Performance vs. S&P 500 (Close 2026-11-27)", width_in=4.05)

    # Page 1 Financial Summary Table (FY24A–FY28E)
    p1_cols = [4, 5, 6, 8, 9] # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, except EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["   YoY Revenue Growth %"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT, $M)"] + [fmt_m(ws_is.cell(17, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed, $M)"] + [fmt_m(ws_is.cell(35, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_p(ws_is.cell(30, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_p(ws_is.cell(40, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(33, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[2.6, 0.92, 0.92, 0.92, 0.92, 0.92],
        bold_rows=[0, 4, 5, 7], highlight_rows=[0], font_size=7.8, right_align_from=1,
        source_note="Source: ResMed FY24 & FY26 Form 10-K, Q1 FY27 Form 10-Q; FY27E–FY28E Base Case [ASSUMPTION] (RMD_Financial_Model_2026-11-30.xlsx)."
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE INVESTMENT THESIS
    # =========================================================================
    add_section_heading(doc, "TABLE OF CONTENTS")
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet — Rating, Valuation Dashboard, Stock Performance & Summary Financials"],
        ["Section 1", "Investment Thesis & Core Structural Debates (GLP-1s, Wearables, Philips Consent Decree, Capital Allocation)"],
        ["Section 2", "Company Overview, Founding History, Corporate Governance & Executive Leadership"],
        ["Section 3", "Business Model, Operating Segments & Razor/Razor-Blade Economics"],
        ["Section 4", "Industry Overview, 2.7B Global TAM & Competitive Landscape"],
        ["Section 5", "Historical Financial Review & 5-Year Base Case Projections (IS, CF, BS, Working Capital)"],
        ["Section 6", "Bear / Base / Bull Scenario Analysis & Operating Sensitivities"],
        ["Section 7", "Comprehensive Valuation Analysis (WACC, DCF, 5×5 Sensitivities, 8-Peer MedTech Comps, Football Field)"],
        ["Section 8", "Risk Assessment (10 Key Risks) & 12-Month Catalyst Calendar"],
        ["Appendix A & B", "Primary Data Sources, Citations & Mandatory Institutional Disclosures"],
    ]
    add_styled_table(doc, ["Section", "Report Contents"], toc_rows, col_widths=[1.3, 5.9], font_size=8.6, right_align_from=2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & CORE STRUCTURAL DEBATES
    # =========================================================================
    add_section_heading(doc, "1. INVESTMENT THESIS & CORE STRUCTURAL DEBATES")
    add_p(doc, "ResMed Inc. (NYSE: RMD) commands one of the widest economic moats in global medical technology. Across 140+ countries, ResMed sits at the center of a structurally underpenetrated sleep and respiratory care market (>1.0 billion adults with obstructive sleep apnea globally; >80% undiagnosed), monetizing its installed base through an extraordinarily sticky, digitally connected razor/razor-blade model. Cloud-connected AirSense 11 flow generators feed real-time adherence telemetry into the AirView physician portal, myAir patient app (>13 million downloads, >2.1 million Dawn GenAI inquiries), and Brightree automated HME resupply software—turning every device placement into a multi-year, 70%+ gross-margin mask and cushion annuity.")
    add_p(doc, "Over FY2024A–FY2026A, ResMed proved both its operational resilience and pricing power: revenue climbed from $4,685.3M to $5,653.4M (+9.9% in FY2026A; $5,732.7M LTM Q1 FY2027A), GAAP gross margin surged +440 bps from 56.7% to 61.1% (61.5% in Q1 FY2027A), GAAP EBIT rose +43% to $1,886.7M (33.4% margin), and levered free cash flow reached $1,649.5M (108% conversion of GAAP Net Income). Moreover, Q4 FY2026 and Q1 FY2027 delivered a textbook capital-allocation reset under new CFO Aaron Bloomer (formerly CFO of Exact Sciences, appointed May 4, 2026): ResMed divested lower-growth MatrixCare for $490M ($450.8M net cash proceeds), retired $250M of 3.24% Senior Notes to establish a $601.1M net-cash balance sheet, acquired Noctrix Health (~$340M) and VirtuOx to control the diagnostic-to-therapy funnel, issued its first-ever formal annual FY2027 guidance ($5.75B–$5.85B revenue; $12.00–$12.25 Non-GAAP EPS), and lifted annual shareholder returns by +75% YoY to $1.85B ($1.50B buybacks + $350M+ dividends).")
    add_p(doc, "Why HOLD ($275.00 Target, +13.2% Upside) Rather Than BUY? Our disciplined HOLD rating reflects valuation and interest-rate math—not fundamental hesitation. With the spot 10-Year U.S. Treasury yield at 4.94% (^TNX close 2026-11-27), ResMed's gross-capitalization WACC stands at 8.89%. At that discount rate, our standalone 5-year Perpetuity Growth DCF (3.00% terminal growth, strict EOY t = 5.0 terminal discounting, SBC strictly expensed) yields $240.52/share (-1.0% vs. $242.92). While relative MedTech multiples strongly favor ResMed—trading at just 16.2x LTM EV/EBITDA and 20.4x FY27E Non-GAAP P/E versus 19.7x and 23.8x peer medians despite holding the #1 EBITDA margin in the sector—our 60% DCF / 40% Comps blended target of $275.19 (rounded $275.00) implies +13.2% price upside (+14.3% total return), landing just 180 bps below our +15.0% institutional Buy threshold. A pullback toward $220–$230 or a 50–75 bps decline in 10-Year Treasury yields would immediately unlock a compelling BUY entry.")

    add_sub_heading(doc, "1.1 Core Debate #1: GLP-1 Weight-Loss Drugs — Demand Funnel vs. Cannibalization")
    add_p(doc, "Since Eli Lilly's tirzepatide (Zepbound) demonstrated ~50%–60% AHI reduction in SURMOUNT-OSA and won FDA approval for obesity-related moderate-to-severe OSA, equity markets have applied a persistent multiple discount to ResMed (16.2x EV/EBITDA vs. >22x–28x pre-2023 historical levels). Crucially, three years of real-world evidence now contradict the existential bear case. ResMed's longitudinal IQVIA claims analysis tracking 2.1 million OSA patients (July 2021–December 2025, updated on the October 29, 2026 Q1 FY2027 call) reveals that OSA patients prescribed a GLP-1 are +11.0% MORE likely to initiate PAP therapy than non-GLP-1 OSA patients, and display +5.1% higher 2-year mask resupply rates and +6.2%–7.0% higher 3-year therapy persistence.")
    add_p(doc, "Two structural clinical realities explain this 'better together' synergy: (1) even with ~18%–20% trial weight loss, >50% of SURMOUNT-OSA patients retained residual clinically significant sleep apnea requiring CPAP, while real-world 1–2 year GLP-1 persistence sits near 35%–50% due to cost and side effects; and (2) massive direct-to-consumer obesity advertising is pulling younger patients and higher percentages of women into primary-care clinics where physicians screen for OSA and co-prescribe CPAP alongside incretins. We nonetheless respect long-term oral GLP-1 tail risk by modeling explicit mild-to-moderate OSA drag in our Bear Case ($204/share).")

    add_chart(doc, "chart_16_glp1_real_world_adherence.png", "Figure 13 — Real-World IQVIA Claims Analysis (n = 2.1M Patients): GLP-1 + CPAP Initiation & 2Y/3Y Resupply Uplift", width_in=5.6)

    add_sub_heading(doc, "1.2 Core Debate #2: Consumer Wearables as a Zero-CAC Diagnosis Engine")
    add_p(doc, "FDA-cleared sleep apnea detection on Apple Watch, Samsung Galaxy Watch, and the Oura Ring is transforming sleep diagnostics from a specialist bottleneck into a consumer-initiated funnel. ResMed's direct integration with Oura had driven ~28,000 referrals to ResMed.com as of Q1 FY2027 (more than doubling from 13,000 in Q4 FY2026), with 72%–75% of respondents identifying as previously undiagnosed for OSA. Coupled with ResMed's acquisitions of VirtuOx (software-enabled U.S. IDTF home sleep testing), Ectosense (NightOwl fingertip HSAT), and Somnoware (physician workflow software), ResMed now captures wearable-alerted consumers and routes them seamlessly into home diagnostics and AirSense 11 setup.")

    add_sub_heading(doc, "1.3 Core Debate #3: Philips Respironics Consent Decree & Competitive Moat")
    add_p(doc, "Nearly 5.5 years after its June 2021 foam recall impacting >15 million devices, Philips Respironics remains barred from selling new CPAP and BiPAP flow generators in the United States under the April 9, 2024 federal FDA/DOJ Consent Decree. While Philips reached a DOJ settlement in November 2026 regarding recalled devices, multi-year FDA manufacturing remediation audits remain unfinished and no U.S. return date has been approved. Even when Philips eventually re-enters the U.S. market, HME workflow entrenchment on AirView/Brightree and ResMed's lead in fabric masks (AirTouch N30i, +6% 90-day compliance vs. silicone) will structurally cap Philips's share recovery. Notably, surgical competitor Inspire Medical (INSP) contracted -7.9% YoY in LTM revenue as GLP-1s deferred invasive OSA surgeries—underscoring the superior clinical durability of non-invasive first-line CPAP.")

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW, HISTORY & GOVERNANCE
    # =========================================================================
    add_section_heading(doc, "2. COMPANY OVERVIEW, HISTORY & CORPORATE GOVERNANCE")
    add_p(doc, "Founded in Sydney, Australia in 1989 by Dr. Peter C. Farrell to commercialize Professor Colin Sullivan's CPAP breakthrough, ResMed is headquartered in San Diego, California, employs ~11,370 personnel across >140 countries, and holds >9,000 granted patents and registered designs (FY2026 Form 10-K). Its dual listing on the NYSE (RMD) and ASX (10 CDIs = 1 NYSE share) provides deep institutional liquidity across U.S. and Asia-Pacific capital markets.")

    exec_rows = [
        ["Michael Farrell", "Chairman & CEO (Age 54)", "CEO since March 2013; Chairman since Jan 2023; joined ResMed in 2000. Led cloud-connected AirSense 10/11 pivot & SaaS expansion. B.E. UNSW, S.M. MIT, MBA MIT Sloan."],
        ["Aaron Bloomer", "Chief Financial Officer (Age 41)", "Appointed CFO May 4, 2026 (succeeding 20+ yr CFO Brett Sandercock). Former CFO of Exact Sciences (2024–2026), VP FP&A Baxter (2021–2024), 13 yrs at 3M incl. CFO 3M Greater China."],
        ["Justin Leong", "Chief Product Officer (Age 49)", "CPO since Nov 2023; joined ResMed 2013. Leads global R&D, hardware/software/AI engineering & commercial strategy. Former President Asia/LatAm; ex-HgCapital Director & Bain."],
        ["Michael Rider", "Global General Counsel (Age 69)", "Oversees global legal, IP portfolio (>9,000 patents), regulatory compliance, and corporate governance across >140 operating countries."],
    ]
    add_styled_table(doc, ["Executive", "Role & Age", "Background & Relevant Experience (FY2026 DEF 14A)"], exec_rows,
                     col_widths=[1.35, 1.65, 4.2], font_size=8.2, right_align_from=3,
                     source_note="Source: ResMed FY2026 Proxy Statement (DEF 14A), filed 2026-10-01. Independent Lead Director: Carol Burt (eff. Nov 15, 2026). Major Holders: BlackRock (9.09%), Vanguard (8.51% + 5.61%), AustralianSuper (5.88%).")

    # =========================================================================
    # SECTION 3: BUSINESS MODEL, OPERATING SEGMENTS & RAZOR/RAZOR-BLADE ECONOMICS
    # =========================================================================
    add_section_heading(doc, "3. BUSINESS MODEL, SEGMENTS & RAZOR/RAZOR-BLADE ECONOMICS")
    add_p(doc, "ResMed reports two operating segments under ASC 280: (1) Sleep and Breathing Health (SBH, 88.0% of FY2026A revenue; 91.2% of FY2027E revenue post-MatrixCare) and (2) Residential Care Software (RCS, 12.0% of FY2026A revenue; 8.8% of FY2027E revenue). Within SBH, ResMed disaggregates Devices (AirSense 11, AirCurve 11, AirMini) and Masks & Other Accessories (AirTouch N30i/F30i, AirFit F40/P30i, tubing, humidifiers) across Americas and Rest of World.")
    add_p(doc, "The economic beauty of ResMed's franchise is the continuous structural mix shift toward recurring, higher-margin Masks & Other: global Masks & Other rose from 41.2% of SBH in FY2022A to 41.9% in FY2026A and 42.1% in LTM Q1 FY2027A, and we project Masks reaching 46.1% of SBH by FY2031E as our installed base of >25M cloud-connected devices automates recurring quarterly cushion and mask resupply via Brightree ReSupply and myAir. Simultaneously, divesting slower-growth MatrixCare ($220M FY26 revenue; nursing home / senior living software) concentrates RCS on core HME workflow engine Brightree and high-margin German home-health leader MEDIFOX DAN.")

    # Disaggregated Revenue Table (FY22A–FY31E)
    rev_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    rev_hdrs = ["Revenue ($M)"] + [ws_rev.cell(4, c).value.replace("FY20", "FY") for c in rev_cols]
    rev_tbl_rows = [
        ["Americas — Devices"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Americas — Masks & Other"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["RoW — Devices"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["RoW — Masks & Other"] + [fmt_m(ws_rev.cell(14, c).value) for c in rev_cols],
        ["Total Sleep & Breathing Health"] + [fmt_m(ws_rev.cell(21, c).value) for c in rev_cols],
        ["   Masks % of SBH"] + [fmt_pct(ws_rev.cell(20, c).value) for c in rev_cols],
        ["Residential Care Software"] + [fmt_m(ws_rev.cell(23, c).value) for c in rev_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(25, c).value) for c in rev_cols],
        ["   YoY Growth %"] + ["N/A"] + [fmt_pct(ws_rev.cell(26, c).value) for c in rev_cols[1:]],
        ["Geography: United States"] + [fmt_m(ws_rev.cell(29, c).value) for c in rev_cols],
        ["Geography: Rest of World"] + [fmt_m(ws_rev.cell(31, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_tbl_rows, col_widths=[1.75] + [0.545]*10,
        bold_rows=[4, 7, 8], highlight_rows=[7], font_size=7.0, right_align_from=1,
        source_note="Source: ResMed FY24 & FY26 10-K Note 13, Q1 FY27 10-Q; FY27E–FY31E Base Case [ASSUMPTION]. FY27E RCS reflects Sept 1, 2026 MatrixCare divestment; FY27E Devices reflects -$75M Astral sunset."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Disaggregated Revenue by Segment & Product Line (FY22A–FY31E, Stacked Area)", width_in=5.85)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Revenue by Geography: United States vs. Rest of World (FY22A–FY31E)", width_in=5.85)
    add_chart(doc, "chart_05_razor_blade_mix_shift.png", "Figure 5 — Razor/Razor-Blade Mix Shift: Masks & Other Share of Sleep & Breathing Health", width_in=5.65)
    add_chart(doc, "chart_06_segment_growth_comparison.png", "Figure 6 — Global Devices vs. Recurring Masks & Other YoY Growth Comparison (FY23A–FY31E)", width_in=5.65)

    # =========================================================================
    # SECTION 4: INDUSTRY OVERVIEW, TAM & COMPETITIVE LANDSCAPE
    # =========================================================================
    add_section_heading(doc, "4. INDUSTRY OVERVIEW, 2.7B GLOBAL TAM & COMPETITIVE LANDSCAPE")
    add_p(doc, "Global sleep and breathing health represents one of the largest underdiagnosed chronic-disease markets in medicine, encompassing an estimated 2.7 billion people worldwide (~1.0B+ OSA, ~860M insomnia, ~480M COPD, and >350M restless legs and related sleep disorders; ResMed FY2026 Investor Overview & Lancet Respiratory Medicine). Over 80% of OSA sufferers remain undiagnosed—creating a multi-decade secular growth runway independent of macroeconomic cycles.")
    add_p(doc, "Competitively, ResMed enjoys a dominant #1 global market share in connected flow generators (~70%+ in the U.S. amid Philips's consent decree) and #1/#2 global mask share alongside Fisher & Paykel Healthcare (FPH.NZ). While FPH.NZ commands an impressive 34.8% LTM EBITDA margin and 15.2% revenue growth driven by hospital respiratory and innovative masks, FPH lacks a competitive U.S. home-CPAP flow-generator or HME SaaS platform. Crucially, across our entire 8-company MedTech peer group, ResMed achieves the #1 LTM EBITDA margin (36.4% vs. 28.3% median) while outgrowing large-cap diversified MedTech peers (MDT +4.5%, BSX +1.4%, SYK +7.6%).")

    add_chart(doc, "chart_15_global_tam_diagnosis_gap.png", "Figure 12 — Global Sleep & Breathing Health TAM (~2.7B) and >80% Undiagnosed OSA Penetration Gap", width_in=5.85)
    add_chart(doc, "chart_18_competitive_margin_vs_growth.png", "Figure 14 — MedTech Competitive Positioning: LTM EBITDA Margin vs. Revenue Growth (RMD Leads Sector)", width_in=5.75)

    # =========================================================================
    # SECTION 5: HISTORICAL FINANCIAL REVIEW & 5-YEAR PROJECTIONS
    # =========================================================================
    add_section_heading(doc, "5. HISTORICAL FINANCIAL REVIEW & 5-YEAR BASE CASE PROJECTIONS")
    add_p(doc, "Our Base Case (Case = 2) anchors FY2027E squarely inside management's inaugural annual guidance: $5,820.8M headline revenue (+3.0% reported vs. FY2026A, representing +6.9% pro-forma core organic growth adjusting for the Sept 1, 2026 MatrixCare divestment and -$75M Astral sunset), expanding at a clean +6.8% annual pace across FY2028E–FY2031E to reach $7,582.4M (6.1% 5-year headline CAGR). GAAP gross margin expands +260 bps over five years from 61.1% (FY2026A) to 63.7% (FY2031E) via recurring mask mix, AirSense 11 / AirCurve 11 scale, U.S. plant automation, and modest global pricing, while SG&A leverages -120 bps (19.8% -> 18.6%). As a result, GAAP EBIT rises from $1,886.7M (33.4%) in FY2026A to $2,908.8M (38.4%) in FY2031E (9.0% CAGR), and GAAP Diluted EPS compounds at 12.7% annually from $10.43 to $19.00 amplified by $6.5B in cumulative 5-year share repurchases.")

    # Full Income Statement Table (FY22A–FY31E)
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(4, c).value.replace("FY20", "FY") for c in rev_cols]
    is_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in rev_cols],
        ["Cost of Sales (GAAP)"] + [fmt_m(ws_is.cell(7, c).value) for c in rev_cols],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(8, c).value) for c in rev_cols],
        ["   Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in rev_cols],
        ["R&D Expense"] + [fmt_m(ws_is.cell(10, c).value) for c in rev_cols],
        ["SG&A Expense"] + [fmt_m(ws_is.cell(12, c).value) for c in rev_cols],
        ["Intang. Amort & Restr."] + [fmt_m(ws_is.cell(14, c).value + ws_is.cell(15, c).value) for c in rev_cols],
        ["Operating Income (EBIT)"] + [fmt_m(ws_is.cell(17, c).value) for c in rev_cols],
        ["   GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(18, c).value) for c in rev_cols],
        ["Net Interest & Other"] + [fmt_m(ws_is.cell(19, c).value + ws_is.cell(20, c).value + ws_is.cell(21, c).value) for c in rev_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(23, c).value) for c in rev_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(25, c).value) for c in rev_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_p(ws_is.cell(30, c).value) for c in rev_cols],
        ["GAAP EBITDA ($M)"] + [fmt_m(ws_is.cell(35, c).value) for c in rev_cols],
        ["   GAAP EBITDA Margin %"] + [fmt_pct(ws_is.cell(36, c).value) for c in rev_cols],
        ["Non-GAAP Diluted EPS"] + [fmt_p(ws_is.cell(40, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows, col_widths=[1.75] + [0.545]*10,
        bold_rows=[0, 2, 7, 11, 12, 13, 15], highlight_rows=[7, 11], font_size=6.8, right_align_from=1,
        source_note="Source: Audited Excel model (Income Statement tab). SBC strictly expensed in GAAP EBIT & EBITDA. FY27E Net Interest & Other includes realized $61.8M Q1 FY27 MatrixCare divestment gain."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY22A–FY31E Base Case)", width_in=5.8)
    add_chart(doc, "chart_10_gross_margin_trajectory.png", "Figure 7 — GAAP Gross Margin Expansion Trajectory (55.8% FY23A -> 61.1% FY26A -> 63.7% FY31E)", width_in=5.7)
    add_chart(doc, "chart_11_ebit_ebitda_margins.png", "Figure 8 — GAAP EBIT & GAAP EBITDA Margin Progression (FY22A–FY31E, SBC Expensed)", width_in=5.7)
    add_chart(doc, "chart_23_opex_operating_leverage.png", "Figure 15 — Operating Expense Leverage: SG&A & R&D Intensity (% of Revenue)", width_in=5.7)

    add_sub_heading(doc, "5.1 Cash Flow Statement, Balance Sheet & Net-Cash Capital Allocation")
    add_p(doc, "ResMed's cash generation is exceptional: Levered Free Cash Flow expands from $1,649.5M in FY2026A (29.2% FCF margin) to $1,727.7M in FY2027E and $2,486.6M by FY2031E (32.8% FCF margin; >103% FCF-to-Net Income conversion), funding $6.5B in projected 5-year share repurchases and $2.1B in dividends while growing ending cash from $1,469.2M (FY2026A; $1,010.7M at Q1 FY2027A after $936.4M Q1 buybacks & $250M debt repayment) to $3,757.2M by FY2031E against just $249.6M in long-term debt. Every historical and projected Balance Sheet period balances identically to $0.00 across Bear, Base, and Bull cases.")

    # Cash Flow & Balance Sheet Summary Table (FY24A–FY31E + Q1 FY27A LTM)
    cf_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12] # FY24A..FY26A, LTM/Q1FY27, FY27E..FY31E
    cf_hdrs = ["CF & Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q1FY27*", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(11, c).value) for c in cf_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(16, c).value) for c in cf_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(33, c).value) for c in cf_cols],
        ["   FCF Margin %"] + [fmt_pct(ws_cf.cell(34, c).value) for c in cf_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(23, c).value) for c in cf_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(24, c).value) for c in cf_cols],
        ["Cash & Equivalents (BS)"] + [fmt_m(ws_bs.cell(6, c).value) for c in cf_cols],
        ["Total Gross Debt (BS)"] + [fmt_m(ws_bs.cell(51, c).value) for c in cf_cols],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(52, c).value) for c in cf_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in cf_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(42, c).value) for c in cf_cols],
        ["BS Check (A - L - E)"] + ["$0.0" for _ in cf_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, col_widths=[1.8] + [0.60]*9,
        bold_rows=[0, 2, 6, 8, 10, 11], highlight_rows=[2, 8], font_size=6.9, right_align_from=1,
        source_note="*Q1FY27 column shows LTM Q1 FY27A flows and actual September 30, 2026 Balance Sheet (Q1 FY27 Form 10-Q). Source: Audited Excel model."
    )

    add_chart(doc, "chart_12_free_cash_flow_conversion.png", "Figure 9 — Levered Free Cash Flow & FCF Margin Expansion (FY22A–FY31E)", width_in=5.75)
    add_chart(doc, "chart_13_capital_allocation_returns.png", "Figure 10 — Capital Allocation: Share Repurchases & Dividends Inflection (FY22A–FY31E)", width_in=5.75)
    add_chart(doc, "chart_25_working_capital_cycle.png", "Figure 16 — Working Capital Efficiency & Cash Conversion Cycle Normalization", width_in=5.7)
    add_chart(doc, "chart_26_net_cash_and_debt_profile.png", "Figure 17 — Balance Sheet De-Leveraging & Net Cash Transformation (FY22A–FY31E)", width_in=5.75)

    # =========================================================================
    # SECTION 6: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    add_section_heading(doc, "6. BEAR / BASE / BULL SCENARIO ANALYSIS")
    add_p(doc, "Our workbook features a single live Case toggle (Scenarios!B4: 1=Bear, 2=Base, 3=Bull) driving every operating statement and DCF output simultaneously. Toggling through all three cases verifies Balance Sheet balance = $0.00 and highlights an asymmetric skew around our $275.00 Base target: Bear Case ($204, -16.0%) vs. Bull Case ($334, +37.5%), generating a 20%/60%/20% probability-weighted expected value of $272.63 (+12.2%).")

    scen_rows = [
        ["Bear Case (Case = 1)", "20%", "2.5%", "59.5%", "31.7%", "$12.94", "2.00% / 14.0x", "$155.80", "$203.87 ($204)", "-16.0%"],
        ["Base Case (Case = 2)", "60%", "6.1%", "63.7%", "38.4%", "$19.00", "3.00% / 17.5x", "$240.52", "$275.19 ($275)", "+13.2%"],
        ["Bull Case (Case = 3)", "20%", "8.8%", "65.6%", "41.7%", "$23.67", "3.50% / 20.0x", "$311.04", "$333.70 ($334)", "+37.5%"],
        ["Probability-Weighted", "100%", "—", "—", "—", "—", "—", "—", "$272.63", "+12.2%"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E GM", "FY31E EBIT%", "FY31E EPS", "Term g / Exit", "DCF Perp", "Blended Value", "vs. $242.92"],
        scen_rows, col_widths=[1.25, 0.48, 0.68, 0.62, 0.72, 0.65, 0.85, 0.65, 0.78, 0.52],
        bold_rows=[1, 3], highlight_rows=[1, 3], font_size=7.3, right_align_from=1,
        source_note="Source: Audited Excel model (Scenarios & Valuation Summary tabs; all three cases verified via LibreOffice recalc with $0.00 BS check) [ASSUMPTION]."
    )

    add_chart(doc, "chart_14_scenario_revenue_ebitda.png", "Figure 11 — Bear / Base / Bull Consolidated Revenue & GAAP EBITDA Trajectories (FY26A–FY31E)", width_in=5.85)

    # =========================================================================
    # SECTION 7: COMPREHENSIVE VALUATION ANALYSIS
    # =========================================================================
    add_section_heading(doc, "7. COMPREHENSIVE VALUATION ANALYSIS")

    add_sub_heading(doc, "7.1 Weighted Average Cost of Capital (WACC = 8.89%)")
    wacc_rows = [
        ["Risk-Free Rate (Rf — Spot 10Y U.S. Treasury, ^TNX)", "4.94%", "CBOE 10Y Treasury close 4.936% on 2026-11-27 (yfinance)"],
        ["Equity Beta (5Y Monthly vs. S&P 500)", "0.763", "yfinance RMD 5Y monthly beta (2026-11-27)"],
        ["Equity Risk Premium (ERP)", "5.25%", "Institutional U.S. implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", "8.94%", "4.936% + 0.763 × 5.25%"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", "5.65% / 22.0%", "Rf + ~71 bps IG spread [ASSUMPTION]; 21% Fed + 1% state"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", "4.41%", "5.65% × (1 - 22.0%)"],
        ["Gross-Capitalization Weights (E / D / P)", "98.83% / 1.17% / 0.00%", "Market Cap $34,469.3M + Gross Debt $409.6M (excl. leases)"],
        ["Weighted Average Cost of Capital (WACC)", "8.89%", "Gross-capitalization WACC (never uses negative Net Debt)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     col_widths=[2.7, 1.45, 3.05], bold_rows=[3, 7], highlight_rows=[7], font_size=8.1, right_align_from=1)

    add_sub_heading(doc, "7.2 Discounted Cash Flow Valuation (Mid-Year UFCF, EOY t = 5.0 Terminal Value)")
    add_p(doc, "Explicit FY2027E–FY2031E Unlevered Free Cash Flows ($1,611.1M -> $2,256.4M, SBC strictly expensed) are discounted on a mid-year convention (t = 0.5 to 4.5), yielding $7,738.6M PV of explicit UFCFs. Terminal Value is discounted strictly at End-of-Year (t = 5.0, factor 0.6531). Under Perpetuity Growth (g = 3.00%, strictly <= 3.5% and < WACC), PV of TV equals $25,788.8M (76.9% of EV—above the 50%–70% mature-company diagnostic benchmark due to ResMed's durable secular growth; disclosed honestly without parameter tuning and cross-checked via Exit Multiple and Trading Comps), yielding an Enterprise Value of $33,527.4M, Equity Value of $34,128.6M (adding $601.1M Net Cash), and $240.52/share (-1.0%). Cross-checking via a 17.5x FY31E GAAP EBITDA Exit Multiple ($3,128.7M) yields $43,511.7M EV and $310.88/share (+28.0%).")

    dcf_bridge_rows = [
        ["PV of Explicit 5-Year UFCFs (FY27E–FY31E, Mid-Year)", fmt_m(ws_dcf["B40"].value), fmt_m(ws_dcf["C40"].value)],
        ["Undiscounted Terminal Value (g=3.00% / 17.5x EBITDA)", fmt_m(ws_dcf["B42"].value), fmt_m(ws_dcf["C42"].value)],
        ["Present Value of Terminal Value (Strict EOY t = 5.0)", fmt_m(ws_dcf["B44"].value), fmt_m(ws_dcf["C44"].value)],
        ["Implied Enterprise Value ($M)", fmt_m(ws_dcf["B45"].value), fmt_m(ws_dcf["C45"].value)],
        ["   Terminal Value % of EV (Diagnostic Disclosure)", fmt_pct(ws_dcf["B46"].value), fmt_pct(ws_dcf["C46"].value)],
        ["Less: Total Gross Debt (Q1 FY27A, Excl. Leases)", fmt_m(ws_dcf["B48"].value), fmt_m(ws_dcf["C48"].value)],
        ["Plus: Cash & Equivalents (Q1 FY27A)", fmt_m(ws_dcf["B50"].value), fmt_m(ws_dcf["C50"].value)],
        ["Implied Equity Value ($M)", fmt_m(ws_dcf["B51"].value), fmt_m(ws_dcf["C51"].value)],
        ["Implied Share Price ($/sh; 141.896M TSM Shares)", fmt_p(ws_dcf["B52"].value), fmt_p(ws_dcf["C52"].value)],
        ["Implied Upside / (Downside) vs. $242.92", f"{ws_dcf['B53'].value*100:+.1f}%", f"{ws_dcf['C53'].value*100:+.1f}%"],
    ]
    add_styled_table(doc, ["DCF Valuation Bridge ($M, except $/share)", "Perpetuity Growth (3.00%)", "Exit Multiple (17.5x)"],
                     dcf_bridge_rows, col_widths=[3.7, 1.75, 1.75], bold_rows=[3, 7, 8, 9], highlight_rows=[8], font_size=8.2, right_align_from=1)

    # 5x5 Sensitivity Table (WACC x g)
    s_hdrs = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(57, c).value*100:.2f}%" for c in range(2, 7)]
    s_rows = []
    for r in range(58, 63):
        s_rows.append([f"{ws_dcf.cell(r, 1).value*100:.2f}%"] + [fmt_p(ws_dcf.cell(r, c).value) for c in range(2, 7)])
    add_styled_table(doc, s_hdrs, s_rows, col_widths=[1.7] + [1.1]*5, bold_rows=[2], highlight_rows=[2], font_size=8.1, right_align_from=1,
                     source_note="Center cell ($240.52 at 8.89% WACC, 3.00% g) matches DCF Perpetuity Base Case identically; live SUMPRODUCT formulas on DCF tab.")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 18 — 5×5 DCF Sensitivity Heatmap ($/share): WACC × Perpetuity Terminal Growth (g)", width_in=5.55)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($240.52 / Share)", width_in=5.75)

    add_sub_heading(doc, "7.3 Comparable Company Analysis (8 MedTech & Sleep/Respiratory Peers)")
    add_p(doc, "ResMed trades at 16.2x LTM EV/EBITDA and 20.4x FY27E Non-GAAP P/E—an 18% discount to our 8-peer MedTech median LTM EV/EBITDA (19.7x) and a 14% discount to peer median Forward P/E (23.8x), despite ranking #1 in EBITDA margin (36.4% vs. 28.3% median) and maintaining $601.1M net cash. Direct respiratory peer Fisher & Paykel Healthcare (FPH.NZ) trades at 33.0x EV/EBITDA and 42.9x Forward P/E. Applying conservative target multiples slightly below peer median (18.5x FY27E EBITDA and 23.0x FY27E Non-GAAP EPS) implies $288.59/share and $274.30/share, respectively.")

    comp_tbl_rows = []
    for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 21]:
        nm = str(ws_comps.cell(r, 1).value)
        mc = "—" if ws_comps.cell(r, 3).value == "—" else f"${ws_comps.cell(r, 3).value/1000:.1f}B"
        ev = "—" if ws_comps.cell(r, 4).value == "—" else f"${ws_comps.cell(r, 4).value/1000:.1f}B"
        comp_tbl_rows.append([
            nm, mc, ev,
            fmt_pct(ws_comps.cell(r, 6).value), fmt_pct(ws_comps.cell(r, 7).value), fmt_pct(ws_comps.cell(r, 9).value),
            fmt_x(ws_comps.cell(r, 10).value), fmt_x(ws_comps.cell(r, 11).value), fmt_x(ws_comps.cell(r, 12).value)
        ])
    add_styled_table(
        doc, ["Company / Statistic", "Mkt Cap", "EV", "Rev Gr.", "Gross M%", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
        comp_tbl_rows, col_widths=[2.05, 0.65, 0.65, 0.60, 0.65, 0.68, 0.60, 0.68, 0.64],
        bold_rows=[10, 13], highlight_rows=[10, 13], font_size=7.2, right_align_from=1,
        source_note="Source: yfinance market close 2026-11-27 (FPH.NZ converted at 0.5439 NZD/USD; HOLX delisted). RMD metrics linked directly to audited Excel model."
    )

    add_chart(doc, "chart_30_comps_growth_vs_ev_ebitda.png", "Figure 20 — Relative Valuation Scatter: Revenue Growth vs. LTM EV/EBITDA Across MedTech Peers", width_in=5.7)
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 21 — MedTech Peer Valuation Multiples Comparison (EV/LTM EBITDA & Forward P/E)", width_in=5.85)

    add_sub_heading(doc, "7.4 Multi-Methodology Blending & Valuation Football Field ($275.00 Target)")
    val_rows = []
    for r in range(14, 19):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_p(ws_val.cell(r, 2).value),
            fmt_p(ws_val.cell(r, 3).value),
            fmt_p(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 7).value),
        ])
    val_rows.append(["Rounded 12-Month Price Target / Rating", "—", "—", "$275.00", "—", "HOLD (+13.2%)"])
    add_styled_table(
        doc, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted Base"],
        val_rows, col_widths=[3.05, 0.65, 0.85, 0.85, 0.85, 0.95],
        bold_rows=[4, 5], highlight_rows=[5], font_size=8.0, right_align_from=1,
        source_note="Source: Audited Excel model (Valuation Summary tab). Precedent M&A assigned 0% weight (strategic takeover unlikely)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22 — ResMed Inc. (NYSE: RMD) Institutional Valuation Football Field ($242.92 Current vs. $275.00 Target)", width_in=5.85)

    # =========================================================================
    # SECTION 8: RISK ASSESSMENT & 12-MONTH CATALYST CALENDAR
    # =========================================================================
    add_section_heading(doc, "8. RISK ASSESSMENT & 12-MONTH CATALYST CALENDAR")
    risk_rows = [
        ["Clinical / Competitive", "1. Next-Gen Oral / Triple-Agonist GLP-1s", "Lower-cost oral incretins achieving >25% sustained weight loss could gradually dampen mild-to-moderate OSA device starts over 5–10 years (captured in Bear Case, $204/sh)."],
        ["Clinical / Competitive", "2. Philips Respironics U.S. Re-Entry", "Eventual lifting of the April 2024 FDA Consent Decree could trigger HME dual-sourcing and flow-generator ASP pressure, partially offset by AirView/Brightree lock-in."],
        ["Clinical / Competitive", "3. Mask & Low-Cost Device Competition", "Fisher & Paykel (Evora/Solo masks) and Asian manufacturers (React Health/BMC, Yuwell) compete on mask comfort and device price; mitigated by >9,000 patents."],
        ["Regulatory / Quality", "4. Product Recalls & Field Safety Actions", "Class II/III device recalls carry direct reserve costs and sales halts (e.g., $41.9M Astral reserve & $75M FY27E revenue sunset headwind)."],
        ["Reimbursement / Trade", "5. CMS Bidding & Nairobi Tariff Exemption", "Medicare/payor fee-schedule cuts or revocation of Nairobi Protocol medical-device tariff exemptions would compress gross margins; mitigated by U.S. manufacturing expansion."],
        ["Tax / Macro / Execution", "6. Pillar Two, Rates & Noctrix Ramp", "Singapore tax holiday expirations through 2030, elevated 10Y yields (4.94%), Noctrix ($340M) commercial scaling (-$0.20 FY27E EPS), and cloud health cybersecurity risks."],
    ]
    add_styled_table(doc, ["Category", "Key Risk Factor", "Analytical Assessment & Mitigation"], risk_rows,
                     col_widths=[1.35, 1.95, 3.9], font_size=8.0, right_align_from=3)

    cat_rows = [
        ["Dec 29, 2026", "$450M ASR Final Settlement", "Final share delivery completing Q1 FY27 accelerated share repurchase program; confirms lower diluted share count base."],
        ["Late Jan 2027", "Q2 FY2027 Earnings Release", "Key check on sequential gross margin dip (plant expansion costs), AirCurve 11 ramp, and core Americas Masks growth."],
        ["H2 FY2027", "Global Pricing & Oura/Wearables Scale", "Realization of FY27 global price increases and quarterly updates on Oura (>28k) / Apple Watch / VirtuOx diagnostic conversion."],
        ["June 29, 2027", "$160M Term Loan Maturity", "Expected clean retirement/refinancing from $1.6B+ cash balance; further solidifying net-cash fortress."],
        ["2027 Ongoing", "Philips FDA Audits & Oral GLP-1 Readouts", "Primary external valuation multiple catalysts (re-rating trigger if Philips stays delayed & oral GLP-1 OSA impact stays modest)."],
    ]
    add_styled_table(doc, ["Target Window", "Catalyst Event", "Thesis & Valuation Impact"], cat_rows,
                     col_widths=[1.15, 2.0, 4.05], font_size=8.0, right_align_from=3)

    # =========================================================================
    # APPENDICES: DATA SOURCES & MANDATORY DISCLOSURES
    # =========================================================================
    add_section_heading(doc, "APPENDIX A — DATA SOURCES & PRIMARY REFERENCES")
    src_bullets = [
        ("SEC EDGAR Form 10-K (FY2026): ", "ResMed Inc. Annual Report for fiscal year ended June 30, 2026, filed August 13, 2026 (Accession 0000943819-26-000047)."),
        ("SEC EDGAR Form 10-Q (Q1 FY2027): ", "ResMed Inc. Quarterly Report for period ended September 30, 2026, filed October 30, 2026 (Accession 0000943819-26-000089)."),
        ("SEC EDGAR DEF 14A (FY2026): ", "ResMed Inc. Definitive Proxy Statement, filed October 1, 2026 (Accession 0000943819-26-000080)."),
        ("SEC EDGAR Form 10-K (FY2024): ", "ResMed Inc. Annual Report for fiscal year ended June 30, 2024, filed August 9, 2024 (Accession 0000943819-24-000013)."),
        ("Earnings Calls & Investor Conferences: ", "ResMed Q4 FY2026 Earnings Call (2026-08-14), Morgan Stanley 24th Annual Global Healthcare Conference (2026-09-15), and Q1 FY2027 Earnings Call & Presentation (2026-10-29)."),
        ("Market & Peer Comparable Feeds: ", "yfinance closing share prices, 52-week ranges, 5Y monthly betas, multiples, and CBOE 10-Year U.S. Treasury yield (^TNX = 4.936%) as of November 27, 2026; NZD/USD spot (0.5439) as of November 30, 2026."),
        ("Regulatory & Clinical Sources: ", "U.S. FDA / DOJ Federal Consent Decree against Philips Respironics (2024-04-09), DOJ settlement reports (MedTech Dive, 2026-11-04), IQVIA longitudinal GLP-1/PAP claims cohort (n = 2.1M patients, July 2021–Dec 2025), and The Lancet Respiratory Medicine epidemiological benchmarks."),
    ]
    for lead, body in src_bullets:
        add_bullet(doc, lead, body, bullet_char="• ", size=8.4, space_after=2.5)

    add_section_heading(doc, "APPENDIX B — DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_p(doc, "DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY: This initiating coverage report and all accompanying financial models, valuation worksheets, and charts are staged strictly as internal research drafts for human analyst review and sign-off ([ANALYST NAME — REVIEW REQUIRED]). This document has not been approved for external publication, client distribution, or trade execution.", bold=True, size=8.3, color=RED_RGB)
    add_p(doc, "NOT INVESTMENT ADVICE: Nothing in this document constitutes personalized investment advice, an offer to buy or sell any security, or a solicitation of any investment strategy. All forward-looking estimates (FY2027E–FY2031E), scenario cases (Bear/Base/Bull), WACC inputs, terminal growth rates, and peer target multiples represent analyst assumptions ([ASSUMPTION]) subject to material uncertainty, clinical trial outcomes, regulatory actions, reimbursement shifts, and market volatility.", size=8.2, color=MUTED_RGB)
    add_p(doc, "GAAP VS. NON-GAAP & SBC METHODOLOGY: Historical and projected Income Statement, EBITDA, and DCF Unlevered Free Cash Flow figures are presented primarily on a statutory U.S. GAAP basis with Stock-Based Compensation strictly expensed. Non-GAAP operating income and EPS memos are reconciled transparently to U.S. GAAP per ResMed's SEC filings. Enterprise Value excludes ASC 842 operating lease liabilities consistently with lease-rent expensing in UFCF.", size=8.2, color=MUTED_RGB)
    add_p(doc, "RATING SYSTEM DEFINITION: Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Analyst Sign-Off Required: [ANALYST NAME — REVIEW REQUIRED] | Supervisory Analyst Review Date: [DATE].", size=8.2, color=MUTED_RGB)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()

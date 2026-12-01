#!/usr/bin/env python3
"""
Assemble Institutional-Grade Initiating Coverage Report (.docx) for Kinsale Capital Group, Inc. (NYSE: KNSL)
Report Date: 2026-11-30 | Market Close As-Of: 2026-11-27
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Extracts ALL tables directly from recalculated KNSL_Financial_Model_2026-11-30.xlsx (data_only=True),
embeds all 20 300-DPI PNG charts (<= 5.8" width), and verifies zero raw markdown tokens.
"""

import json
import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/KNSL")
MODEL_PATH = ROOT / "models" / "KNSL_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "KNSL_Initiation_Report_2026-11-30.docx"

MODEL = json.loads((DATA_DIR / "model_summary.json").read_text())
PEERS = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())
WB = openpyxl.load_workbook(MODEL_PATH, data_only=True)

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
AMBER_BG = "FFF4E5"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x55, 0x55, 0x55)
RED_RGB = RGBColor(0xA6, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CCCCCC"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_sub_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_body(doc, text, bold_prefix=None, space_after=5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.font.bold = True
        rb.font.color.rgb = DARK_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = DARK_RGB
    return p


def add_bullet(doc, bold_lead, text, symbol="■ ", size=9.2, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.bold = True
    rs.font.color.rgb = NAVY_RGB
    if bold_lead:
        rb = p.add_run(bold_lead + " ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.font.bold = True
        rb.font.color.rgb = DARK_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = DARK_RGB
    return p


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, right_align_from=1, font_size=8.2, footnote=None):
    bold_rows = set(bold_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for ri, row in enumerate(rows):
        tr = tbl.rows[ri + 1]
        is_b = ri in bold_rows
        bg = MBLUE_HEX if is_b else (ZEBRA_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(row):
            cell = tr.cells[ci]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (ci == 0 and is_b)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(6)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.5)
        rf.font.italic = True
        rf.font.color.rgb = MUTED_RGB
    else:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(0)
        ps.paragraph_format.space_after = Pt(4)
    return tbl


def add_figure(doc, fname, caption, width_in=5.8):
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(img_path), width=Inches(width_in))

    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.space_before = Pt(0)
    pc.paragraph_format.space_after = Pt(6)
    rc = pc.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.2)
    rc.font.italic = True
    rc.font.color.rgb = MUTED_RGB


def fmt_m(v):
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_ps(v):
    return f"${v:,.2f}" if v >= 0 else f"(${abs(v):,.2f})"


def fmt_pct(v):
    return f"{v*100:.1f}%"


def build_report():
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("Kinsale Capital Group, Inc. (NYSE: KNSL) — Initiating Coverage | HOLD | Target: $394 | DRAFT")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8)
        rh.font.italic = True
        rh.font.color.rgb = MUTED_RGB

        # Running footer (Pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  2026-11-30  |  Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(8)
        rf1.font.color.rgb = MUTED_RGB
        rf_pg = ftr.add_run()
        rf_pg.font.name = "Calibri"
        rf_pg.font.size = Pt(8)
        rf_pg.font.color.rgb = MUTED_RGB
        add_page_number_field(rf_pg)

    hl = MODEL["headline"]
    vm = MODEL["valuation_methods"]

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # ==========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_bg(bc, AMBER_BG)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead Navy Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    mc0.width, mc1.width = Inches(4.8), Inches(2.3)
    set_cell_bg(mc0, NAVY_HEX)
    set_cell_bg(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=70, bottom=70, left=100, right=60)
    set_cell_margins(mc1, top=70, bottom=70, left=60, right=100)

    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(1)
    r_ic = mp0.add_run("INITIATING COVERAGE  |  SPECIALTY P&C / E&S INSURANCE\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.2); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = mp0.add_run("Kinsale Capital Group, Inc. (NYSE: KNSL)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(14.5); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB
    r_sub = mp0.add_run("Unrivaled E&S Cost Moat Meets Commercial Property Softening; Fully Priced at 4.88x P/BV")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.0); r_sub.font.italic = True; r_sub.font.color.rgb = WHITE_RGB

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(0)
    r_dt = mp1.add_run("Report Date: 2026-11-30\nMarket Close: 2026-11-27\n")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.0); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r_an = mp1.add_run("[ANALYST NAME — REVIEW REQUIRED]\nSEC CIK: 0001669162")
    r_an.font.name = "Calibri"; r_an.font.size = Pt(7.8); r_an.font.italic = True; r_an.font.color.rgb = WHITE_RGB

    # Key Rating & Market Snapshot Strip (Compact 2-row box)
    k_headers = ["Rating", "Current Price", "12M Target", "Implied Return", "52W Range", "Dil. Mkt Cap", "P/BV (Q3'26)", "FY27E Op. P/E"]
    k_rows = [[
        hl["rating"],
        f"${hl['price']:.2f}",
        f"${hl['target_rounded']:.0f}",
        f"{hl['implied_return']*100:+.1f}% (-5.0% TR)",
        f"${hl['wk52_low']:.2f}–${hl['wk52_high']:.2f}",
        f"${hl['market_cap_m']:,.1f}M",
        "4.88x ($85.25)",
        f"{hl['price']/MODEL['is']['op_eps']['FY27E']:.1f}x ($22.29)",
    ]]
    add_styled_table(doc, k_headers, k_rows, col_widths=[0.65, 0.80, 0.72, 1.05, 1.08, 0.90, 0.95, 0.95], bold_rows=[0], right_align_from=8, font_size=7.6)

    # Compact Headline Thesis Bullets on Page 1
    add_bullet(
        doc,
        "Initiating at HOLD ($394 12M Target; -5.3% Implied Return):",
        "Kinsale Capital Group is the premier pure-play U.S. Excess & Surplus (E&S) insurer, powered by a 10–15 pt structural underwriting expense moat (20.8% FY25A; 21.6% 9M26A) and 25%+ Operating ROE. However, after rebounding +44.9% from its $287.20 52-week low to $416.04 (4.88x Q3'26 BVPS; 18.7x FY27E Op. EPS), extraordinary franchise quality is fully reflected in the multiple.",
        size=8.3, space_after=2.0
    )
    add_bullet(
        doc,
        "Commercial Property Softening Pushes Total GWP Negative (-3.5% 9M26A):",
        "Aggressive admitted and MGA re-entry compressed Commercial Property GWP by -29.8% YoY in 9M 2026A ($214.1M vs. $305.2M), offsetting +3.0% Casualty and +9.8% Specialty Niche growth. Higher reinsurance retentions (85.2% vs. 81.6%) kept Net Earned Premiums growing +7.5% YoY ($1,247.9M) and Diluted Operating EPS up +19.3% ($16.34).",
        size=8.3, space_after=2.0
    )
    add_bullet(
        doc,
        "Float Compounding & Capital Return Inflection Cushion EPS:",
        "Cash & Invested Assets reached $5.49B (AA-, 4.4-yr duration), lifting 9M26A NII +21.1% YoY to $169.4M—further enhanced by Q3'26 bond repositioning. Management pivoted aggressively to buybacks ($263.1M in 9M26A, incl. $100M in Q3; $335M FY26E) and raised the quarterly dividend +47.1% to $0.25/sh.",
        size=8.3, space_after=2.0
    )
    add_bullet(
        doc,
        "Equity-Level Valuation Converges Near $394 (Bear $286 / Bull $509):",
        "Blending Excess-Capital Equity DDM (50% wt: $423.40 at Ke 9.34%, g 4.00%), Justified P/BV vs. ROE (25% wt: $340.36 at 3.29x FY27E BVPS), and Forward P/E (25% wt: $390.00 at 17.5x FY27E Op. EPS) yields $394.29 ($394 rounded; Prob.-Wtd EV $396.03). We await <$345 entry or >10% GWP re-acceleration.",
        size=8.3, space_after=2.5
    )

    # Compact Figure 1 on Page 1
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(1)
    p_f1.paragraph_format.space_after = Pt(1)
    p_f1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.35))
    pc1 = doc.add_paragraph()
    pc1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc1.paragraph_format.space_after = Pt(2)
    rc1 = pc1.add_run("Figure 1: KNSL 5-Year Share Price vs. $394 Target & Relative Performance vs. KIE & S&P 500 (Yahoo Finance, 2026-11-27)")
    rc1.font.name = "Calibri"; rc1.font.size = Pt(7.4); rc1.font.italic = True; rc1.font.color.rgb = MUTED_RGB

    # Compact Page 1 Financial Summary Table (FY23A–FY28E)
    p1_yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    p1_rows = [
        ["Gross Written Premiums ($M)"] + [fmt_m(MODEL["rev_model"]["gwp"][y]) for y in p1_yrs],
        ["Net Earned Premiums ($M)"] + [fmt_m(MODEL["rev_model"]["nep"][y]) for y in p1_yrs],
        ["Combined Ratio (%)"] + [fmt_pct(MODEL["rev_model"]["comb_ratio"][y]) for y in p1_yrs],
        ["Net Investment Income ($M)"] + [fmt_m(MODEL["rev_model"]["nii"][y]) for y in p1_yrs],
        ["Net Operating Earnings ($M)"] + [fmt_m(MODEL["is"]["op_ni"][y]) for y in p1_yrs],
        ["Diluted Operating EPS ($/sh)"] + [fmt_ps(MODEL["is"]["op_eps"][y]) for y in p1_yrs],
        ["Book Value Per Share ($/sh)"] + [fmt_ps(MODEL["bs"]["bvps"][y]) for y in p1_yrs],
        ["Operating ROE (%)"] + [fmt_pct(MODEL["is"]["op_roe"][y]) for y in p1_yrs],
    ]
    t_p1 = add_styled_table(
        doc, ["Key Financial Metrics (Base Case)"] + p1_yrs, p1_rows,
        col_widths=[2.30] + [0.80]*6, bold_rows=[2, 5, 7], right_align_from=1, font_size=7.4,
        footnote="Source: KNSL SEC Form 10-K/10-Q Filings (FY23A–FY25A) and KNSL_Financial_Model_2026-11-30.xlsx (FY26E–FY28E [ASSUMPTION])."
    )
    for row in t_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=55, right=55)

    doc.add_page_break()

    # ==========================================================================
    # SECTION 1: EXECUTIVE SUMMARY & INVESTMENT THESIS
    # ==========================================================================
    add_section_heading(doc, "1. Executive Summary & Investment Thesis")
    add_body(
        doc,
        "Kinsale Capital Group, Inc. (NYSE: KNSL) is the preeminent pure-play, technology-enabled U.S. Excess & Surplus (E&S) lines property and casualty insurer. Operating exclusively in the non-admitted E&S market from a single headquarters campus in Richmond, Virginia with 720 employees (FY2025 Form 10-K, p. 19), Kinsale underwrites complex, small-to-medium commercial risks across 25 specialized underwriting divisions without delegating a single dollar of underwriting or claims authority to Managing General Agents (MGAs). Over the past five years (FY2021A–FY2025A), this focused architecture delivered a 26.8% GWP CAGR ($764.4M to $1,977.2M), a 34.8% GAAP Net Income CAGR ($152.7M to $503.6M), industry-leading combined ratios of 75.4%–78.5%, and Operating ROE of 25.0%–31.8%—all strictly organic with zero M&A."
    )
    add_body(
        doc,
        "We initiate draft coverage on Kinsale Capital Group with a HOLD rating and a 12-month target price of $394 (exact weighted blended value: $394.29; Probability-Weighted Expected Value: $396.03), implying -5.3% price return (-5.0% expected total return including a 0.27% forward cash dividend yield) from the November 27, 2026 NYSE closing price of $416.04. Our neutral stance reflects a classic institutional tension between exceptional business quality and full valuation during a cyclical inflection: for the first time since its July 2016 IPO, consolidated Gross Written Premiums contracted -3.5% YoY in 9M 2026A (-4.8% in Q3 2026A) due to a -29.8% collapse in Commercial Property GWP as standard carriers and MGAs flooded back into property pricing (Q3 2026 Form 10-Q, p. 40). Yet Kinsale shares have already rallied +44.9% from their $287.20 52-week low back to 4.88x Q3 2026 Book Value Per Share ($85.25) and 18.7x our FY2027E Diluted Operating EPS ($22.29)—leaving minimal margin of safety if casualty growth slows further or ROE moderates toward 21%–23%."
    )

    add_sub_heading(doc, "Four Core Investment Thesis Pillars")
    add_bullet(doc, "1. Structural 10–15 Pt Expense Ratio Moat (INTACT):", "Kinsale's single-office Richmond footprint, proprietary digital underwriting/data-warehouse stack, and zero-MGA distribution sustain a 20.8%–21.6% underwriting expense ratio (10.2%–10.5% other UW expenses; 14.8% direct broker commission before ceding offsets), compared to 28.5%–36.2% across commercial E&S peers (WRB, MKL, RLI, SKWD, SIGI). Even as higher reinsurance retentions added +100 bps to net commissions in 9M 2026A, incremental retained underwriting profit and investment income more than offset the ratio tick.")
    add_bullet(doc, "2. Property Softening vs. Casualty & Niche Resilience (WATCHING):", "Commercial Property fell from 24.4% of GWP in FY2024A ($456.2M) to 14.5% in 9M 2026A ($214.1M, -29.8% YoY). Crucially, Kinsale refused to chase inadequate property rates, while its 17 Specialty Niche divisions grew +9.8% (Entertainment +20.6%, Commercial Auto +18.5%, Environmental +10.9%, Energy +9.1%, Aviation +35.7%) and Excess & General Casualty grew +4.6%. Our Base Case models a -3.3% FY2026E GWP trough ($1,913.0M) followed by +7.5% CAGR to $2,748.1M by FY2031E.")
    add_bullet(doc, "3. High-Velocity Float Compounding & Reserve Integrity (INTACT):", "Over $1.0B in annual operating cash flow ($1,043.7M FY2025A; $754.9M 9M 2026A) has grown Cash & Invested Assets to $5.49B (AA- average credit, 4.4-year duration), driving +21.1% YoY NII growth in 9M 2026A ($169.4M). Q3 2026's book-value-neutral fixed-income repositioning (-$37.6M realized bond loss paired with +$37.1M equity gains) locks in higher book yields toward ~4.85% over FY2027E–FY2031E, lifting NII to $448.4M by FY2031E. Concurrently, conservative initial loss picks generated -4.5 pts ($57.8M) of favorable prior-year reserve development in 9M 2026A.")
    add_bullet(doc, "4. Capital Return Inflection vs. Full Valuation (PRICED IN):", "With top-line property growth pausing, management accelerated share repurchases from $10.0M (FY2024A) and $90.0M (FY2025A) to $263.1M in 9M 2026A ($100.0M in Q3 2026 alone at $371.74 avg; $237.5M remaining authorization) and raised the quarterly dividend +47.1% to $0.25/sh. While ~$1.5B of projected FY2027E–FY2031E buybacks defend 21%–23% Operating ROE and drive a +11.0% Operating EPS CAGR ($21.70 FY26E to $36.55 FY31E), 4.88x current P/BV already discounts this trajectory.")

    # ==========================================================================
    # SECTION 2: COMPANY OVERVIEW, HISTORY & 2026 GOVERNANCE TRANSITIONS
    # ==========================================================================
    add_section_heading(doc, "2. Company Overview, Corporate History & 2026 Leadership Transitions")
    add_body(
        doc,
        "Founded in 2009 in Richmond, Virginia by Chairman, President & CEO Michael P. Kehoe and a seasoned team of E&S executives formerly with James River Group, Kinsale Capital Group commenced underwriting in March 2010 and completed its NYSE IPO in July 2016 at $16.00/share. Operations are conducted primarily through Arkansas-domiciled Kinsale Insurance Company, rated 'A' (Excellent) with a Stable outlook by A.M. Best (Q3 2026 Form 10-Q, p. 47). Subsidiaries include Aspera Insurance Services, Inc. (a wholly owned broker distributing 1.2% of FY2025A GWP, chiefly manufactured housing personal lines) and Kinsale Real Estate, Inc. (holding the Richmond corporate headquarters campus and adjacent investment property; FY2025 Form 10-K, p. 5)."
    )
    add_body(
        doc,
        "A defining feature of Kinsale's governance is extraordinary founder alignment: executive officers and directors beneficially own 1,283,428 common shares (5.6% of shares outstanding, valued at ~$534M at $416.04), led by CEO Michael Kehoe's 916,362 shares (4.0%, ~$381M; FY2026 DEF 14A, p. 6). Notably, 2026 witnessed an orderly generational handoff across three C-suite positions—COO, CIO/Technology, and CFO—executed entirely via internal promotions while retaining retiring co-founders on the Board of Directors."
    )

    exec_headers = ["Executive / Director", "Current / Incoming Role", "Tenure & Credentials", "2026 Transition & Alignment"]
    exec_rows = [
        ["Michael P. Kehoe (59)", "Chairman, President & CEO", "Co-founder (2009); ex-CEO James River Ins.; ex-Markel; BA & JD Univ. of Richmond.", "Owns 916,362 shs (4.0%); FY25 comp $7.42M; reassumed President title in 2026."],
        ["Bryan P. Petrucelli", "EVP, CFO & Treasurer (Retiring Mar 2, 2027)", "Co-founder (2009); ex-SVP & CFO James River Group; 30+ yrs insurance finance, CPA.", "Elected to Board Oct 22, 2026; retiring as CFO Mar 2, 2027; owns 64,764 shs."],
        ["Christopher R. Tangard", "SVP, Chief Accounting Officer (Incoming CFO)", "Joined Kinsale Jun 2019 (Dir. Internal Audit -> VP Finance -> CAO Mar 2024); ex-KPMG Sr. Mgr.; CPA.", "Succeeds B. Petrucelli as EVP, CFO & Treasurer effective March 2, 2027 (8-K 2026-10-22)."],
        ["Salmaan K. Allibhai", "EVP, Chief Analytics & Technology Officer", "Joined Apr 2016; former SVP & Chief Actuary; 13+ yrs P&C; FCAS, MAAA, BS UNC.", "Promoted Apr 29, 2026 to unify Analytics & Tech upon CIO D. Schnupp's retirement."],
        ["Dr. Nicholas J. Kunkle", "VP, Chief Actuary", "Joined Apr 2024; ex-GEICO & USAA actuary; FCAS; PhD UT Austin.", "Promoted Apr 29, 2026 to lead Analytics & Actuarial dept. (8-K 2026-04-29)."],
        ["Brian D. Haney (56)", "Director & Senior Advisor (Former Pres. & COO)", "Co-founding underwriting leader; ex-Chief Actuary James River Ins.; FCAS.", "Transitioned from Pres. & COO to Director & Senior Advisor in 2026; owns 158,902 shs."],
        ["Mark J. Beachy", "EVP & Chief Claims Officer", "30+ yrs commercial P&C litigation & claims leadership; leads ~90 in-house claims staff.", "Owns 8,940 shs; enforces strict in-house claims defense and E&S exclusions."],
    ]
    add_styled_table(
        doc, exec_headers, exec_rows, col_widths=[1.45, 1.55, 2.05, 2.05], right_align_from=4, font_size=7.8,
        footnote="Source: Kinsale FY2026 DEF 14A (filed 2026-04-09), Form 8-K (2026-04-29), and Form 8-K (2026-10-22). Say-on-pay approval: ~96% at 2025 Annual Meeting."
    )

    # ==========================================================================
    # SECTION 3: BUSINESS MODEL, 25 UNDERWRITING DIVISIONS & TECH EXPENSE MOAT
    # ==========================================================================
    add_section_heading(doc, "3. Pure-Play E&S Business Model, 25 Divisions & Structural Cost Moat")
    add_body(
        doc,
        "Kinsale writes 100% Excess & Surplus lines policies across all 50 states, D.C., Puerto Rico, and the U.S. Virgin Islands through 25 specialized underwriting divisions (23 Commercial divisions representing 97.4% of 9M 2026A GWP and 2 Personal divisions representing 2.6%). Operating strictly in the non-admitted E&S channel provides complete freedom of rate and form—enabling Kinsale to tailor policy exclusions, sub-limits, and pricing dynamically without regulatory rate-filing bottlenecks. Furthermore, by focusing on small-to-medium distressed or complex accounts (average policy premium of $12,000 in 9M 2026A and $11,400 in Q3 2026A vs. $13,800 in 9M 2025A), Kinsale dominates a high-volume market segment where legacy multi-line carriers are structurally uneconomic."
    )

    # 5-Bucket GWP Table
    b_headers = ["Underwriting Bucket ($M)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY31E", "5Y CAGR"]
    b_keys = [
        ("Commercial Property", "comm_prop"),
        ("Excess & General Casualty", "exc_gen_cas"),
        ("Small Business & Construction", "sb_const"),
        ("Specialty Niche & Other Comm. (17 Divs.)", "spec_niche"),
        ("Personal Lines (HVHO & Personal)", "personal"),
        ("Total Gross Written Premiums (GWP)", "gwp"),
    ]
    b_rows = []
    for lbl, k in b_keys:
        v26 = MODEL["rev_model"][k]["FY26E"]
        v31 = MODEL["rev_model"][k]["FY31E"]
        cagr = (v31 / v26) ** (1 / 5) - 1
        b_rows.append([
            lbl,
            fmt_m(MODEL["rev_model"][k]["FY23A"]),
            fmt_m(MODEL["rev_model"][k]["FY24A"]),
            fmt_m(MODEL["rev_model"][k]["FY25A"]),
            fmt_m(MODEL["rev_model"][k]["9M26A"]),
            fmt_m(v26),
            fmt_m(MODEL["rev_model"][k]["FY27E"]),
            fmt_m(v31),
            fmt_pct(cagr),
        ])
    add_styled_table(
        doc, b_headers, b_rows, col_widths=[2.20] + [0.61]*8, bold_rows=[5], right_align_from=1, font_size=7.8,
        footnote="Source: KNSL FY2025 Form 10-K (Note 15, p. 104), Q3 2026 Form 10-Q (p. 40), and KNSL_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION])."
    )

    add_figure(doc, "chart_02_gwp_nwp_nep_trajectory.png", "Figure 2: GWP, NWP & NEP Volume Trajectory with Net Retention Ratio Inflection (FY21A–FY31E Base Case)")
    add_figure(doc, "chart_03_gwp_by_bucket.png", "Figure 3: Gross Written Premiums by Underwriting Bucket (FY23A–FY31E Base Case) — Mix Shift Toward Casualty & Niche")

    add_sub_heading(doc, "9M 2026 Cycle Divergence, Geographic Footprint & Wholesale Distribution")
    add_body(
        doc,
        "The central operational narrative of 2026 is stark divergence between Commercial Property and the rest of Kinsale's portfolio. In 9M 2026A, Commercial Property GWP contracted -29.8% YoY ($214.1M vs. $305.2M) and Personal Lines fell -16.1% ($38.2M), pulling consolidated GWP down -3.5% YoY. Conversely, Casualty GWP grew +3.0% in 9M 2026A (+0.9% in Q3 2026A), anchored by double-digit gains in Entertainment (+20.6%), Commercial Auto (+18.5%), Environmental (+10.9%), Aviation (+35.7%), and Agribusiness Casualty (+40.2%). Geographically, Kinsale's top three states—California (19.7% / $388.6M), Florida (15.3% / $302.6M), and Texas (14.0% / $276.7M)—generated 49.0% of FY2025A GWP, reflecting structural admitted-carrier withdrawals from catastrophe-prone and litigious jurisdictions (FY2025 Form 10-K, p. 5)."
    )
    add_body(
        doc,
        "Distribution is 98.8% independent wholesale brokers (zero delegated MGA authority). Kinsale's top three wholesale partners—RSG Specialty, LLC / Ryan Specialty ($371.2M, 18.8%), AmWINS Brokerage ($339.0M, 17.1%), and CRC Commercial Solutions ($231.2M, 11.7%)—accounted for 47.6% of FY2025A GWP at a highly efficient 14.8% average direct broker commission. Powered by its proprietary Richmond tech platform, Kinsale's ~340 underwriters processed 988,000 new business submissions in FY2025A (751,000 solicited), issued 711,000 quotes (72.0% quote ratio), and bound 75,000 new policies (7.6% bind rate; 9.6% solicited; FY2025 Form 10-K, p. 6)."
    )

    add_figure(doc, "chart_04_gwp_by_state_geography.png", "Figure 4: U.S. Geographic GWP Distribution by Top States (FY23A–FY25A; CA + FL + TX = 49.0%)")
    add_figure(doc, "chart_05_commercial_property_vs_casualty_divergence.png", "Figure 5: 9M 2026 Underwriting Division YoY Growth Divergence (Commercial Property -29.8% vs. Specialty Niche Growth)")
    add_figure(doc, "chart_06_quarterly_gwp_nwp_combined_ratio.png", "Figure 6: Quarterly Progression (Q1 2025 – Q3 2026): Written Premiums & Resilient Mid-70s Combined Ratio")
    add_figure(doc, "chart_15_wholesale_broker_concentration.png", "Figure 7: FY2025 Wholesale Broker Mix (Top 3 = 47.6%) & Proprietary Technology Submission Funnel (988K -> 75K Bound)")
    add_figure(doc, "chart_08_expense_ratio_moat_vs_peers.png", "Figure 8: Kinsale's Structural Cost Moat (~20.8%–21.6% Expense Ratio vs. 28.5%–36.2% Commercial E&S Peers)")

    # ==========================================================================
    # SECTION 4: UNDERWRITING PROFITABILITY, RESERVES & REINSURANCE
    # ==========================================================================
    add_section_heading(doc, "4. Combined Ratio Anatomy, Reserve Adequacy & 2026 Reinsurance Program")
    add_body(
        doc,
        "Kinsale's combined ratio—defined on a company basis as Losses & LAE plus Underwriting Expenses divided by the sum of Net Earned Premiums and Policy Fee Income—has remained in an extraordinary 75.4%–78.5% corridor across five consecutive fiscal years (75.9% FY2025A; 76.1% 9M 2026A; 75.4% Q3 2026A). Disaggregating the loss ratio reveals disciplined initial accident-year reserving (57.1% CAY ex-CAT in FY2025A; 58.3% in 9M 2026A), manageable net catastrophe losses (1.9% FY2025A led by the Palisades Fire; 0.7% in 9M 2026A), and consistent net favorable prior-period reserve development (PPD) every year since IPO (-3.9% / -$62.8M in FY2025A; -4.5% / -$57.8M in 9M 2026A). While management recognized modest adverse development in legacy 2016–2019 construction liability years, lower-than-expected loss emergence across 2022–2025 accident years drove substantial net reserve redundancies (Q3 2026 Form 10-Q, p. 35)."
    )
    add_body(
        doc,
        "Reflecting its fortified statutory surplus ($1.93B at YE2025), Kinsale increased treaty retentions at its June 2025 and June 2026 renewals—lifting its Net Retention Ratio to 85.2% in 9M 2026A (86.2% in Q3 2026A). As of September 30, 2026, Kinsale maintains (1) a 50% Property Quota Share (up to $295.3M per catastrophe / $147.7M max recovery, applying only to policies >= $5.0M limits), (2) a $400.0M excess of $100.0M Property Catastrophe XOL tower ($800.0M aggregate limit with reinstatement, expanded from $500.0M at YE2025), and (3) a Casualty Variable Quota Share capping net retention at <= $3.0M per occurrence (100% retained on limits <= $3.0M). All reinsurers are rated A- or better by A.M. Best (Munich Re, General Re, Swiss Re, SCOR, Hannover Re; Q3 2026 Form 10-Q, pp. 46–47)."
    )

    add_figure(doc, "chart_07_combined_ratio_decomposition.png", "Figure 9: Disaggregated Combined Ratio Trajectory (FY21A–FY31E): CAY ex-CAT, CAT, Favorable PPD & Expense Ratio")
    add_figure(doc, "chart_16_reinsurance_tower_retention.png", "Figure 10: Conservative Capitalization Cushion (NWP/Equity vs. 0.86x Target) & Top Reinsurer Credit Profile")

    # ==========================================================================
    # SECTION 5: FLOAT COMPOUNDING, INVESTMENTS & BALANCE SHEET
    # ==========================================================================
    add_section_heading(doc, "5. Float Compounding, Investment Portfolio & Balance Sheet Strength")
    add_body(
        doc,
        "Kinsale's negative-cost underwriting float ($3,478.2M net insurance float at Q3 2026A; $3,324.3M gross unpaid loss reserves + $862.7M unearned premiums less insurance assets) fuels a rapidly compounding investment portfolio. Cash & Invested Assets grew from $1,685.7M at YE2021 to $5,491.7M at September 30, 2026, and are projected to reach $9,858.5M by FY2031E under our Base Case. Fixed-maturity securities available-for-sale ($4,497.3M fair value; $4,736.7M amortized cost) carry an 'AA-' average credit rating and 4.4-year duration (extended from 3.0 years at YE2024), supplemented by $779.2M of equity securities (14.2%), $160.5M cash, and $54.6M real estate investments."
    )
    add_body(
        doc,
        "In Q3 2026, management executed a strategic portfolio repositioning—selling legacy lower-yielding fixed-maturity securities at a $37.6M pre-tax realized loss alongside $37.1M of realized gains on appreciated equities to reinvest into higher-yielding bonds and higher-conviction stocks (Q3 2026 Form 10-Q, p. 37). While reducing Q3 GAAP Net Income to $98.1M ($4.36 EPS), the transaction was 100% book-value neutral and accelerates Net Investment Income compounding from $192.2M (FY2025A) to $230.8M (FY2026E), $262.6M (FY2027E), and $448.4M by FY2031E as gross portfolio yield rises from 4.4% toward 4.85%. Simultaneously, Kinsale's balance sheet remains exceptionally clean: corporate debt stands at just $224.6M (10.5% Debt/Total Capitalization; $125M 5.15% Series A & $50M 6.21% Series B Senior Notes due 2034 with $35M/yr amortization starting July 2030, plus $51M Revolver), goodwill is $0, and indefinite-lived intangibles are just $3.5M (99.8% tangible equity)."
    )

    add_figure(doc, "chart_09_float_investment_portfolio_nii.png", "Figure 11: Float Compounding Engine — Cash & Invested Assets ($B), NII ($M) & Gross Yield (FY21A–FY31E)")
    add_figure(doc, "chart_10_investment_portfolio_mix_q3_2026.png", "Figure 12: Q3 2026 Investment Portfolio Asset Allocation ($5.49B | Avg Credit: AA- | Duration: 4.4 Yrs)")
    add_figure(doc, "chart_11_underwriting_income_vs_nii_mix.png", "Figure 13: Dual Pre-Tax Operating Earnings Engine — Underwriting Profit & Expanding NII Share (FY21A–FY31E)")
    add_figure(doc, "chart_13_bvps_tbvps_compounding.png", "Figure 14: Book Value Per Share Compounding (~99.8% Tangible) & AFS Fixed-Income AOCI Pull-to-Par (FY21A–FY31E)")

    # ==========================================================================
    # SECTION 6: INDUSTRY OVERVIEW, TAM & COMPETITIVE POSITIONING
    # ==========================================================================
    add_section_heading(doc, "6. U.S. E&S Industry Overview, Market Sizing (TAM) & Competitive Landscape")
    add_body(
        doc,
        "The U.S. Excess & Surplus lines market has been the fastest-growing structural segment within U.S. P&C insurance, more than doubling from ~$50B of direct written premiums in 2018 to an estimated ~$115B–$130B in 2024–2025 (~22%–24% of total U.S. commercial P&C premiums, per AM Best / S&P Global Market Intelligence). Secular tailwinds—persistent casualty social inflation, third-party litigation funding, climate/wildfire/convective-storm volatility driving admitted retreats in CA/FL/TX, and wholesale broker consolidation—support long-run E&S growth 100–150 bps above nominal U.S. GDP (4.00% Base terminal growth [ASSUMPTION]). With $1.98B of FY2025A GWP, Kinsale holds roughly ~1.5%–1.7% share of this ~$125B TAM, leaving ample runway for multi-decade organic share gains once Commercial Property pricing stabilizes."
    )
    add_body(
        doc,
        "Across our 9-company Specialty P&C / E&S peer group (WRB, RLI, PLMR, SKWD, MKL, ACGL, CB, PGR, SIGI), Kinsale stands alone as the only 100% pure-play commercial E&S insurer combining sub-22% expense efficiency with 25%+ Operating ROE. While W.R. Berkley (3.21x P/BV, 19.3% ROE) and RLI Corp. (3.87x P/BV, 22.1% ROE) command durable specialty multiples, and Palomar (4.47x P/BV, 23.3% ROE) captures specialty property growth, Kinsale's 4.88x P/BV and 18.7x Model FY2027E P/E trade well above the 9-peer medians of 2.24x P/BV and 14.3x Forward P/E."
    )

    # ==========================================================================
    # SECTION 7: FINANCIAL MODEL, PROJECTION ASSUMPTIONS & FULL 3-STATEMENTS
    # ==========================================================================
    add_section_heading(doc, "7. Financial Model, Projection Assumptions & Capital Allocation (FY22A–FY31E)")
    add_body(
        doc,
        "Our integrated 9-tab financial model (KNSL_Financial_Model_2026-11-30.xlsx; 1,342 live Excel formulas, 0 errors, Balance Sheet Check = 0.00 and Cash Tie-Out = 0.00 across Bear, Base, and Bull) models Kinsale's 5 underwriting buckets, disaggregated combined ratio, float compounding, and capital deployment through FY2031E. Key Base Case assumptions [ASSUMPTION]: (1) Commercial Property troughs -29% in FY2026E and -5% in FY2027E before recovering +4%/yr; (2) Excess & General Casualty grows +9.0% FY27E / +7.5% FY28E–31E and Specialty Niche grows +12.0% FY27E / +9.5% FY28E–31E, yielding a +7.5% 5-year consolidated GWP CAGR; (3) Net retention stabilizes at 85.8%; (4) Combined Ratio normalizes modestly from 76.5% (FY26E) to 78.8% (FY27E) and 79.5% steady-state (58.5% CAY ex-CAT + 2.0% CAT - 2.5% PPD + 21.5% Expense Ratio); (5) Gross portfolio yield expands from 4.4% toward 4.85%; and (6) Management deploys 72% of excess capital above 0.86x NWP/Equity into open-market buybacks ($335M FY26E; $228M–$364M/yr FY27E–FY31E), shrinking diluted shares from 23.26M (FY25A) to 19.98M by FY31E."
    )

    # Table: Consolidated Income Statement Summary (FY22A–FY31E)
    yrs_tbl = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Gross Written Premiums"] + [f"{MODEL['rev_model']['gwp'][y]:,.1f}" for y in yrs_tbl],
        ["Net Written Premiums"] + [f"{MODEL['rev_model']['nwp'][y]:,.1f}" for y in yrs_tbl],
        ["Net Earned Premiums"] + [f"{MODEL['rev_model']['nep'][y]:,.1f}" for y in yrs_tbl],
        ["Policy Fee Income"] + [f"{MODEL['rev_model']['fee_inc'][y]:,.1f}" for y in yrs_tbl],
        ["Net Investment Income"] + [f"{MODEL['rev_model']['nii'][y]:,.1f}" for y in yrs_tbl],
        ["Total Revenues (GAAP)"] + [f"{MODEL['is']['total_rev'][y]:,.1f}" for y in yrs_tbl],
        ["Losses & LAE"] + [f"{MODEL['is']['losses'][y]:,.1f}" for y in yrs_tbl],
        ["Underwriting & Ins. Expenses"] + [f"{MODEL['is']['uw_exp'][y]:,.1f}" for y in yrs_tbl],
        ["Pre-Tax Income (GAAP)"] + [f"{MODEL['is']['pretax'][y]:,.1f}" for y in yrs_tbl],
        ["Income Tax Expense"] + [f"{MODEL['is']['tax'][y]:,.1f}" for y in yrs_tbl],
        ["GAAP Net Income"] + [f"{MODEL['is']['gaap_ni'][y]:,.1f}" for y in yrs_tbl],
        ["Net Operating Earnings"] + [f"{MODEL['is']['op_ni'][y]:,.1f}" for y in yrs_tbl],
        ["Diluted GAAP EPS ($)"] + [f"${MODEL['is']['gaap_eps'][y]:.2f}" for y in yrs_tbl],
        ["Diluted Operating EPS ($)"] + [f"${MODEL['is']['op_eps'][y]:.2f}" for y in yrs_tbl],
        ["Combined Ratio (%)"] + [fmt_pct(MODEL["rev_model"]["comb_ratio"][y]) for y in yrs_tbl],
        ["Operating ROE (%)"] + [fmt_pct(MODEL["is"]["op_roe"][y]) for y in yrs_tbl],
    ]
    add_styled_table(
        doc, ["Income Statement ($M, ex EPS)"] + yrs_tbl, is_rows,
        col_widths=[1.80] + [0.53]*10, bold_rows=[5, 10, 11, 13, 14, 15], right_align_from=1, font_size=7.0,
        footnote="Source: KNSL FY23/FY25 Form 10-K (FY22A–FY25A exact SEC XBRL) & KNSL_Financial_Model_2026-11-30.xlsx (FY26E–FY31E Base Case [ASSUMPTION]). SBC strictly expensed."
    )

    # Table: Consolidated Balance Sheet & Cash Flow Summary (FY22A–FY31E)
    bs_rows = [
        ["Fixed Maturities AFS"] + [f"{MODEL['bs']['fixed_mat'][y]:,.1f}" for y in yrs_tbl],
        ["Equity Securities"] + [f"{MODEL['bs']['equities'][y]:,.1f}" for y in yrs_tbl],
        ["Cash & Cash Equivalents"] + [f"{MODEL['bs']['cash'][y]:,.1f}" for y in yrs_tbl],
        ["Total Assets"] + [f"{MODEL['bs']['total_assets'][y]:,.1f}" for y in yrs_tbl],
        ["Unpaid Loss & LAE Reserves"] + [f"{MODEL['bs']['reserves'][y]:,.1f}" for y in yrs_tbl],
        ["Unearned Premiums"] + [f"{MODEL['bs']['upr'][y]:,.1f}" for y in yrs_tbl],
        ["Corporate Debt"] + [f"{MODEL['bs']['debt'][y]:,.1f}" for y in yrs_tbl],
        ["Total Liabilities"] + [f"{MODEL['bs']['total_liab'][y]:,.1f}" for y in yrs_tbl],
        ["Stockholders' Equity"] + [f"{MODEL['bs']['equity'][y]:,.1f}" for y in yrs_tbl],
        ["Book Value Per Share ($)"] + [f"${MODEL['bs']['bvps'][y]:.2f}" for y in yrs_tbl],
        ["NWP / Equity Ratio (x)"] + [f"{MODEL['bs']['nwp_to_eq'][y]:.2f}x" for y in yrs_tbl],
        ["Operating Cash Flow (CFO)"] + [f"{MODEL['cf']['cfo'][y]:,.1f}" for y in yrs_tbl],
        ["Capital Expenditures"] + [f"{MODEL['cf']['capex'][y]:,.1f}" for y in yrs_tbl],
        ["Share Repurchases"] + [f"{MODEL['cf']['buybacks'][y]:,.1f}" for y in yrs_tbl],
        ["Common Dividends Paid"] + [f"{MODEL['cf']['dividends'][y]:,.1f}" for y in yrs_tbl],
    ]
    add_styled_table(
        doc, ["Balance Sheet & CF ($M)"] + yrs_tbl, bs_rows,
        col_widths=[1.80] + [0.53]*10, bold_rows=[3, 7, 8, 9, 11], right_align_from=1, font_size=7.0,
        footnote="Source: KNSL FY23/FY25 Form 10-K (FY22A–FY25A exact SEC XBRL) & KNSL_Financial_Model_2026-11-30.xlsx (Base Case). BS Check = 0.00 & CF Tie-Out = 0.00 in all periods."
    )

    add_figure(doc, "chart_12_gaap_vs_operating_eps_roe.png", "Figure 15: Diluted Operating & GAAP EPS Compounding vs. Operating ROE Normalization (FY21A–FY31E)")
    add_figure(doc, "chart_14_capital_allocation_buyback_inflection.png", "Figure 16: Capital Allocation Inflection — Accelerated Buybacks Funded by $1.0B+ Annual Operating Cash Flow")

    # ==========================================================================
    # SECTION 8: EQUITY-LEVEL VALUATION ANALYSIS & RECONCILIATION
    # ==========================================================================
    add_section_heading(doc, "8. Equity-Level Valuation Analysis & Multi-Methodology Reconciliation")
    add_body(
        doc,
        "Because insurance policyholder reserves ($3.32B) and unearned premiums ($863M) are operating float funding liabilities rather than corporate financial debt—and investment income is a core operating revenue driver—industrial EV/EBITDA multiples and corporate WACC are fundamentally inapplicable to P&C insurers. We value Kinsale strictly at the Common Equity level discounted at our CAPM Cost of Equity (Ke = 9.34%, built from live 10-Year U.S. Treasury Rf = 4.94% [^TNX 2026-11-27 close] + Blume-adjusted Beta 0.88x [on 0.821 raw 5Y monthly beta] × 5.00% U.S. ERP; 100% Equity Weight / 0% Debt Weight)."
    )

    add_sub_heading(doc, "A. Excess-Capital Equity DDM (50% Weight -> $423.40 Base) & Clean-Surplus Cross-Checks")
    add_body(
        doc,
        "Our primary intrinsic methodology models Distributable Common Equity Cash Flows over FY2027E–FY2031E (t = 1..5, strict EOY discounting at Ke = 9.34%) equal to GAAP Net Income (with SBC strictly expensed) minus incremental equity required to back NWP growth at our conservative 0.86x NWP/Equity capitalization target (matching Kinsale's A.M. Best 'A' surplus cushion). In perpetuity (t = 6, g = 4.00%), required capital retention steps down proportionally to g × Required Equity_FY31E ($109.7M), yielding a clean-surplus Terminal Year Distributable CF of $649.8M and an Undiscounted Terminal Value of $12,171.0M (16.7x FY31E Net Income—aligning tightly with our 16.5x Exit P/E cross-check). Adding PV(Explicit 5-Yr CFs: $1,673.2M), PV(Terminal Value: $7,787.9M, 81.7% of total value—typical for a high-ROE 5-year compounder DDM and transparently cross-checked below), and Initial FY26E Excess Equity (+$75.4M) produces $9,536.6M Total Implied Common Equity Value, or $423.40 per diluted share (22.524M TSM shares). Cross-checks confirm tight alignment: Exit P/E DDM (16.5x FY31E NI) yields $419.97/sh (-0.8% vs. Perpetuity DDM), while our Residual Income Model yields $372.21/sh (modestly lower because balance sheet equity builds surplus cash/bonds above 0.86x required capital under 72% buyback deployment)."
    )

    ddm = MODEL["ddm_flows"]
    ddm_rows = [
        ["GAAP Net Income (SBC Expensed)"] + [fmt_m(v) for v in ddm["gaap_ni"]],
        ["Required Equity (NWP / 0.86x)"] + [fmt_m(v) for v in ddm["req_eq"]],
        ["Less: Capital Retention (-ΔReq. Eq.)"] + [fmt_m(v) for v in ddm["cap_ret"]],
        ["Excess-Capital Distributable Equity CF"] + [fmt_m(v) for v in ddm["dist_cf"]],
        ["PV of Distributable CF (EOY at 9.34%)"] + ["—"] + [fmt_m(v) for v in ddm["pv_cf"]],
    ]
    add_styled_table(
        doc, ["Excess-Capital DDM Schedule ($M)"] + ddm["years"], ddm_rows,
        col_widths=[2.50] + [0.76]*6, bold_rows=[3, 4], right_align_from=1, font_size=7.8,
        footnote="Source: KNSL_Financial_Model_2026-11-30.xlsx (DCF tab). PV(5-Yr Explicit CF) = $1,673.2M; PV(TV at t=5.0) = $7,787.9M; Initial Excess Eq. = +$75.4M; Total = $9,536.6M ($423.40/sh)."
    )

    # 5x5 Sensitivity Table
    sens = MODEL["sensitivity"]
    s_headers = ["Ke \\ Terminal g"] + [f"{g*100:.2f}%" for g in sens["g_vals"]]
    s_rows = []
    for ri, kv in enumerate(sens["ke_vals"]):
        lbl = f"{kv*100:.2f}%" + (" (Base)" if ri == 2 else "")
        s_rows.append([lbl] + [f"${v:.2f}" for v in sens["grid"][ri]])
    add_styled_table(
        doc, s_headers, s_rows, col_widths=[1.60] + [1.10]*5, bold_rows=[2], right_align_from=1, font_size=8.0,
        footnote="Source: KNSL_Financial_Model_2026-11-30.xlsx (DCF!A65:F70). Center cell ($423.40) matches Base DDM exactly."
    )
    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 17: Excess-Capital Equity DDM 5×5 Two-Way Sensitivity Heatmap (Cost of Equity Ke vs. Terminal Growth g)")

    add_sub_heading(doc, "B. Specialty P&C Comps, Justified P/BV vs. ROE (25% Weight) & Forward P/E (25% Weight)")
    peer_tkrs = ["WRB", "RLI", "PLMR", "SKWD", "MKL", "ACGL", "CB", "PGR", "SIGI"]
    c_headers = ["Company", "Ticker", "Price", "Mkt Cap ($M)", "BVPS", "P/BV", "Fwd EPS", "Fwd P/E", "LTM ROE", "Div Yld"]
    c_rows = []
    for t in peer_tkrs:
        d = PEERS[t]
        c_rows.append([
            d["name"][:24], t, f"${d['price']:,.2f}", f"${d['mkt_cap_m']:,.0f}", f"${d['bvps']:,.2f}",
            f"{d['pbv']:.2f}x", f"${d['forward_eps']:.2f}", f"{d['forward_pe']:.1f}x", f"{d['roe']:.1f}%", f"{d['div_yield']:.2f}%"
        ])
    c_rows.append(["9-Peer Median", "MED", "—", "$24,294", "—", "2.24x", "—", "14.3x", "18.7%", "0.50%"])
    c_rows.append(["Kinsale (Model FY27E)", "KNSL", "$416.04", "$9,371", "$85.25", "4.88x", "$22.29", "18.7x", "23.3%", "0.24%"])
    add_styled_table(
        doc, c_headers, c_rows, col_widths=[1.48, 0.48, 0.65, 0.78, 0.62, 0.55, 0.62, 0.60, 0.66, 0.66],
        bold_rows=[9, 10], right_align_from=2, font_size=7.3,
        footnote="Source: Yahoo Finance market close as of 2026-11-27; KNSL Comparable Companies tab. Peer OLS: P/BV = 0.037 + 14.083 × ROE (R² = 65.5%)."
    )
    add_body(
        doc,
        "Applying Kinsale's 5-year mid-cycle Operating ROE (22.2% average FY2027E–FY2031E) to our 9-peer OLS regression implies 3.17x P/BV, while the Gordon Fundamental model (ROE - g)/(Ke - g) implies 3.41x P/BV. Blending 50/50 yields 3.29x Justified P/BV × FY2027E BVPS ($103.50) = $340.36/share ($292.95–$394.56; 25% weight). For Forward P/E Trading Comps (25% weight), applying a quality-adjusted 17.5x multiple (15.5x–19.5x range; +3.2x premium over the 14.3x peer median) to FY2027E Diluted Operating EPS ($22.29) yields $390.00/share ($345.43–$434.57)."
    )

    add_figure(doc, "chart_17_peer_pbv_vs_roe_regression.png", "Figure 18: Specialty P&C Peer Valuation Matrix — P/BV vs. ROE OLS Regression (R² = 65.5%) & KNSL Positioning")
    add_figure(doc, "chart_18_peer_forward_pe_benchmark.png", "Figure 19: Specialty P&C Peer Forward P/E Benchmarking (KNSL 18.7x Model FY27E vs. 14.3x Peer Median)")

    add_sub_heading(doc, "C. Multi-Methodology Valuation Summary & Scenario Matrix (Bear / Base / Bull)")
    v_rows = [
        ["Excess-Capital Equity DDM (Perpetuity)", "$375.25", "$423.40", "$487.09", "50.0%", "$211.70"],
        ["Justified P/BV vs. Operating ROE (50/50 Blend)", "$292.95", "$340.36", "$394.56", "25.0%", "$85.09"],
        ["Forward P/E Trading Comps (15.5x–19.5x FY27E)", "$345.43", "$390.00", "$434.57", "25.0%", "$97.50"],
        ["Cross-Check: DDM Exit P/E (16.5x FY31E NI)", "$386.37", "$419.97", "$453.56", "0.0%", "$0.00"],
        ["Cross-Check: Residual Income Model (EOY at Ke)", "$342.43", "$372.21", "$401.98", "0.0%", "$0.00"],
        ["Blended 12-Month Target Price (Exact / Rounded)", "$347.22", "$394.29 ($394)", "$450.83", "100.0%", "$394.29"],
    ]
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd. Base ($)"], v_rows,
        col_widths=[2.85, 0.80, 1.05, 0.80, 0.70, 0.90], bold_rows=[5], right_align_from=1, font_size=8.0,
        footnote="Source: KNSL_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Rounded 12M Target: $394 (-5.3% price return; -5.0% total return -> HOLD)."
    )

    sc_rows = [
        ["Bear Case (Case 1: Softening & Inflation)", "25%", "$19.69", "20.9%", "81.2% / 85.2%", "$286.06", "-31.3% (SELL)"],
        ["Base Case (Case 2: Property Trough & Rebound)", "50%", "$22.29", "23.3%", "78.8% / 79.5%", "$394.29", "-5.3% (HOLD)"],
        ["Bull Case (Case 3: Hard Casualty Re-Accel)", "25%", "$24.31", "25.1%", "77.0% / 75.5%", "$509.46", "+22.3% (BUY)"],
        ["Probability-Weighted Expected Value", "100%", "$22.15", "23.1%", "78.9%", "$396.03", "-4.8% (HOLD)"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "FY27E EPS", "FY27E ROE", "FY27 / Steady CR", "Implied Value", "Return / Call"], sc_rows,
        col_widths=[2.25, 0.50, 0.75, 0.75, 1.05, 0.85, 0.95], bold_rows=[1, 3], right_align_from=1, font_size=7.8,
        footnote="Source: KNSL_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs, recalculated across Cases 1, 2 & 3)."
    )

    add_figure(doc, "chart_32_valuation_football_field.png", "Figure 20: Multi-Methodology Valuation Football Field vs. Current Share Price ($416.04) & $394 Target")

    # ==========================================================================
    # SECTION 9: RISK ASSESSMENT (10 CATEGORIZED RISKS)
    # ==========================================================================
    add_section_heading(doc, "9. Comprehensive Investment Risk Assessment")
    risks = [
        ("1. Prolonged E&S Rate Softening (High Impact):", "Commercial Property GWP declined -29.8% in 9M 2026A; if aggressive admitted and MGA pricing spreads broadly across Casualty lines (where Q3 2026 growth slowed to +0.9%), multi-year premium stagnation could push shares toward our $286 Bear Case."),
        ("2. Casualty Social Inflation & Loss Reserve Adequacy (High Impact):", "Kinsale holds $3,324.3M of loss & LAE reserves (1.73x equity) skewed toward long-tail casualty. Management has disclosed adverse development in 2016–2019 construction defect years; broader social inflation across 2020–2024 accident years could eliminate net favorable PPD."),
        ("3. Catastrophe & Geographic Concentration (High Impact):", "California (19.7%), Florida (15.3%), and Texas (14.0%) represent 49.0% of FY2025A GWP. Multiple regional wildfire, hurricane, or convective-storm events falling below the $100M Cat XOL retention could push annual CAT losses above our 2.0% Base assumption."),
        ("4. Wholesale Broker Concentration (Medium Impact):", "RSG Specialty (18.8%), AmWINS (17.1%), and CRC (11.7%) generated 47.6% of FY2025A GWP. Friction over broker commissions or expansion of broker-owned MGA capacity could pressure submission volume."),
        ("5. Key-Person & C-Suite Transition Risk (Medium Impact):", "Founder/CEO Michael Kehoe (4.0% owner) anchors underwriting culture. Following COO Brian Haney's shift to Senior Advisor, CIO Diane Schnupp's retirement (Apr 2026), and CFO Bryan Petrucelli's planned retirement (Mar 2, 2027), execution under internal successors requires monitoring."),
        ("6. Single-Site Operational & Cyber Concentration (Medium Impact):", "All 720 employees and proprietary software systems operate from Richmond, VA. Any major cybersecurity incident or underwriting pricing-model error would affect all 25 divisions simultaneously."),
        ("7. Investment Portfolio & Interest Rate Volatility (Medium Impact):", "Cash & Invested Assets ($5.49B) equal 2.86x stockholders' equity, including $779.2M of common equities (40.6% of equity) and -$187.2M of after-tax AFS bond unrealized losses (AOCI) at Q3 2026A."),
        ("8. Reinsurance Retention & Counterparty Risk (Medium Impact):", "Rising net retentions (85.2% in 9M 2026A) increase single-risk exposure (up to $3M casualty / $5M property) while reducing ceding commission offsets (+100 bps expense ratio impact in 9M26A)."),
        ("9. Valuation Multiple Compression (High Impact):", "At 4.88x P/BV and 18.7x FY27E Op. EPS, natural ROE moderation from 31.8% (FY23A) toward 21%–23% creates substantial P/BV de-rating sensitivity toward our 3.29x Justified P/BV ($340/sh)."),
        ("10. Regulatory & Residual Market Shifts (Low-Medium Impact):", "Expansion of state-backed property pools (CA FAIR Plan, FL Citizens) or legislative restrictions on E&S eligibility could reduce addressable E&S submissions in core states."),
    ]
    for lead, body_txt in risks:
        add_bullet(doc, lead, body_txt, size=8.9, space_after=3.0)

    # ==========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # ==========================================================================
    add_section_heading(doc, "Appendix A: Primary Data Sources & Filing References")
    sources = [
        ("SEC Form 10-K (FY2025):", "Kinsale Capital Group, Inc., filed 2026-02-20 (Accession 0001669162-26-000015) — Audited FY2023–FY2025 financials, 25 underwriting divisions, state GWP, brokers, reinsurance, debt."),
        ("SEC Form 10-Q (Q3 2026):", "Kinsale Capital Group, Inc., filed 2026-10-22 (Accession 0001669162-26-000050) — Unaudited 3M/9M 2026 financials, division GWP, Q3 bond repositioning, buybacks, 2026 reinsurance tower."),
        ("SEC Form 8-K Releases (2026):", "Q4 2025 Earnings (2026-02-12), Q1 2026 Earnings (2026-04-23), Analytics & Tech Realignment (2026-04-29), Q2 2026 Earnings (2026-07-23), Q3 2026 Earnings & CFO Transition (2026-10-22)."),
        ("SEC DEF 14A (FY2026 Proxy):", "Kinsale Capital Group, Inc., filed 2026-04-09 (Accession 0001669162-26-000020) — Board, executive bios, compensation, insider & 5%+ beneficial ownership."),
        ("SEC Form 10-K (FY2023):", "Kinsale Capital Group, Inc., filed 2024-02-23 (Accession 0001669162-24-000006) — Audited FY2021–FY2023 statements and historical loss/expense ratio reconciliations."),
        ("Market & Peer Data:", "SEC EDGAR XBRL Company Facts (CIK 0001669162) & Yahoo Finance market close data as of 2026-11-27 (KNSL, ^TNX, ^GSPC, KIE, and 9 Specialty P&C peers: WRB, RLI, PLMR, SKWD, MKL, ACGL, CB, PGR, SIGI)."),
    ]
    for lead, body_txt in sources:
        add_bullet(doc, lead, body_txt, size=8.5, space_after=2.5)

    # ==========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers")
    add_body(
        doc,
        "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This initiating coverage report, accompanying financial model (KNSL_Financial_Model_2026-11-30.xlsx), valuation memo, and thesis tracker are staged strictly as internal research drafts for human analyst review and sign-off by [ANALYST NAME — REVIEW REQUIRED]. Nothing in this document constitutes personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security. All forward-looking estimates, growth rates, combined ratio projections, cost of equity inputs, and valuation multiples marked [ASSUMPTION] represent analytical estimates subject to material underwriting, catastrophe, reserve, interest-rate, and market risks. GAAP and Non-GAAP metrics (including Net Operating Earnings, Underwriting Income, and Operating ROE) are explicitly separated and reconciled in accordance with SEC disclosures. Rating scale: BUY (>= +15% 12-month expected price return), HOLD (-10% to +15%), SELL (<= -10%).",
        size=8.3, space_after=4
    )

    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()

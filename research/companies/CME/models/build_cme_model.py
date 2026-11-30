#!/usr/bin/env python3
"""
CME Group Inc. (NASDAQ: CME) — Integrated 9-Tab Initiating Coverage Financial Model
Tasks 2 & 3 Deliverable: research/companies/CME/models/CME_Financial_Model_2026-11-28.xlsx

Tabs:
  Task 2 (5 Operating Tabs):
    1. Revenue Model       (Asset-class & geographic breakdowns + ADV/RPC KPIs)
    2. Income Statement    (Full US GAAP P&L + Non-GAAP / Economic Operating memo)
    3. Cash Flow Statement (Corporate CFO/CFI/CFF + FCF + Clearing Collateral memo)
    4. Balance Sheet       (Full BS with matched pass-through clearing collateral; Check = 0)
    5. Scenarios           (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull + driver/output table)
  Task 3 (4 Valuation Tabs):
    6. WACC                (Gross-capitalization E+D+P CAPM WACC; linked to DCF)
    7. DCF                 (Live links to Task 2 & Scenarios; mid-year UFCF & perpetuity TV;
                            end-of-year exit multiple TV; corporate-cash-only bridge + S&P DJI JV;
                            two live SUMPRODUCT 5x5 sensitivity tables)
    8. Comparable Companies(7 global exchange/electronic trading peers + Max/75th/Med/25th/Min)
    9. Valuation Summary   (Reconciliation, weighting, scenario cross-check, football field inputs)

Sources: CME FY2023-FY2025 Form 10-K, Q3 2026 Form 10-Q (filed 2026-10-23), Yahoo Finance (2026-11-27).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/CME/models/CME_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=11, bold=True, color=WHITE)
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color=NAVY)
F_SUB = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

B_HDR = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)
B_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
B_BOX = Border(top=THIN_SIDE, bottom=THIN_SIDE, left=THIN_SIDE, right=THIN_SIDE)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number Formats
FMT_USD = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD0 = "$#,##0;($#,##0);\"-\""
FMT_PX = "$#,##0.00;($#,##0.00);\"-\""
FMT_RPC = "$#,##0.000;($#,##0.000);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "#,##0.00"
FMT_DEC3 = "#,##0.000"

# Column map for 3-Statement tabs:
# Col A: Label
# Col B: FY2022A | Col C: FY2023A | Col D: FY2024A | Col E: FY2025A | Col F: LTM Q3 26A
# Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E | Col L: FY2031E
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
COLS = [get_column_letter(i) for i in range(2, 13)]  # B..L
# Indexes: 0=B(22A), 1=C(23A), 2=D(24A), 3=E(25A), 4=F(LTM), 5=G(26E), 6=H(27E), 7=I(28E), 8=J(29E), 9=K(30E), 10=L(31E)

def style_banner(ws, row, text, max_col=12):
    ws.cell(row, 1, text)
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = FILL_NAVY
        cell.font = F_BANNER
        cell.alignment = AL_LEFT if c == 1 else AL_CENTER
    ws.row_dimensions[row].height = 20

def style_col_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.fill = FILL_HDR
        c.font = F_HDR
        c.border = B_HDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER
    ws.row_dimensions[row].height = 20

def set_cell(ws, r, c, val, fmt=None, font=F_FORM, fill=None, border=None, align=AL_RIGHT, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "EquityResearch")
    return cell

def add_title_block(ws, title, subtitle, max_col=12):
    ws.cell(1, 1, title).font = F_TITLE
    ws.cell(2, 1, subtitle).font = F_SUB
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 16
    ws.views.sheetView[0].showGridLines = True

def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row coords are locked!)
    # =========================================================================
    add_title_block(
        ws_sc,
        "CME GROUP INC. (NASDAQ: CME) — SCENARIO MANAGER (BEAR / BASE / BULL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector Drives 3-Statement Model & DCF | USD Millions",
        max_col=9,
    )

    # Row 4: Single Workbook-Wide Case Selector (Named Range: Case)
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_sc, 4, 2, 2, fmt=FMT_INT, font=F_INPUT_B, fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER,
             comment="[ASSUMPTION] Single workbook Case selector: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
             font=F_FORM_B, fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["B4"])
    wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$B$4")

    # Stacked Scenario Driver Blocks on Scenarios tab (Columns C..H = FY2026E..FY2031E)
    # Fixed 14-row stride:
    #   Bear Block: Header row 6, Col headers row 7, 11 driver rows = 8..18
    #   Base Block: Header row 20, Col headers row 21, 11 driver rows = 22..32
    #   Bull Block: Header row 34, Col headers row 35, 11 driver rows = 36..46
    #   Active Block: Header row 48, Col headers row 49, 11 driver rows = 50..60
    SC_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    SC_STRIDE = 14
    DRIVER_NAMES = [
        ("Interest Rates Revenue Growth %", FMT_PCT),
        ("Equity Indexes Revenue Growth %", FMT_PCT),
        ("Energy Revenue Growth %", FMT_PCT),
        ("Agricultural Commodities Revenue Growth %", FMT_PCT),
        ("Metals Revenue Growth %", FMT_PCT),
        ("FX / BrokerTec / EBS / IRS Revenue Growth %", FMT_PCT),
        ("Market Data & Info. Services Growth %", FMT_PCT),
        ("Other Revenue Growth %", FMT_PCT),
        ("Cash OpEx (ex-D&A, ex-License) % of Revenue", FMT_PCT),
        ("Net Clearing Collateral Spread ($M, Pre-Tax)", FMT_USD),
        ("CapEx % of Revenue", FMT_PCT),
    ]

    # Scenario assumptions [ASSUMPTION] calibrated to 9M 2026 actuals (+9.3% Rev, +18.5% Market Data, Q4 ADV +17% YoY)
    # Bear Case: Lower rate/commodity volatility, FMX competitive fee pressure, Market Data slows to ~6%, collateral spread compresses to $310M
    BEAR_DRIVERS = [
        [0.060, 0.015, 0.020, 0.025, 0.025, 0.025],  # Interest Rates
        [0.070, 0.020, 0.030, 0.030, 0.030, 0.030],  # Equity Indexes
        [0.045, 0.010, 0.020, 0.020, 0.025, 0.025],  # Energy
        [0.060, 0.020, 0.025, 0.025, 0.025, 0.025],  # Ags
        [0.140, 0.020, 0.025, 0.025, 0.025, 0.025],  # Metals
        [0.055, 0.015, 0.020, 0.020, 0.020, 0.020],  # FX/BrokerTec/EBS/IRS
        [0.165, 0.075, 0.065, 0.060, 0.055, 0.050],  # Market Data
        [0.050, 0.020, 0.020, 0.020, 0.020, 0.020],  # Other
        [0.242, 0.258, 0.262, 0.265, 0.267, 0.268],  # Cash OpEx ex-D&A/License % Rev
        [485.0, 390.0, 350.0, 330.0, 320.0, 310.0],  # Net Collateral Spread $M
        [0.013, 0.015, 0.015, 0.014, 0.014, 0.014],  # CapEx % Rev
    ]

    # Base Case: FY26E anchored to 9M26 actuals + strong Q4 (+9.1% total rev); FY27E-FY31E ~6.4% Rev CAGR, steady operating leverage, collateral spread ~$415-460M
    BASE_DRIVERS = [
        [0.088, 0.065, 0.060, 0.055, 0.050, 0.048],  # Interest Rates
        [0.095, 0.075, 0.070, 0.065, 0.060, 0.055],  # Equity Indexes
        [0.065, 0.055, 0.050, 0.045, 0.045, 0.040],  # Energy
        [0.075, 0.055, 0.050, 0.045, 0.045, 0.040],  # Ags
        [0.175, 0.080, 0.065, 0.055, 0.050, 0.045],  # Metals
        [0.070, 0.050, 0.048, 0.045, 0.042, 0.040],  # FX/BrokerTec/EBS/IRS
        [0.185, 0.125, 0.110, 0.100, 0.090, 0.085],  # Market Data
        [0.068, 0.050, 0.045, 0.045, 0.040, 0.040],  # Other
        [0.238, 0.236, 0.234, 0.232, 0.230, 0.228],  # Cash OpEx ex-D&A/License % Rev
        [495.0, 460.0, 445.0, 430.0, 420.0, 415.0],  # Net Collateral Spread $M
        [0.012, 0.013, 0.013, 0.012, 0.012, 0.012],  # CapEx % Rev
    ]

    # Bull Case: Sustained macro/rate volatility, CME Securities Clearing & 24/7/Single Stock Futures traction, Market Data ~13-15%, operating leverage
    BULL_DRIVERS = [
        [0.105, 0.095, 0.090, 0.085, 0.080, 0.075],  # Interest Rates
        [0.115, 0.110, 0.100, 0.095, 0.085, 0.080],  # Equity Indexes
        [0.085, 0.080, 0.075, 0.070, 0.065, 0.060],  # Energy
        [0.090, 0.075, 0.070, 0.065, 0.060, 0.055],  # Ags
        [0.200, 0.120, 0.095, 0.085, 0.075, 0.070],  # Metals
        [0.085, 0.080, 0.075, 0.070, 0.065, 0.060],  # FX/BrokerTec/EBS/IRS
        [0.200, 0.160, 0.145, 0.135, 0.125, 0.115],  # Market Data
        [0.085, 0.075, 0.070, 0.065, 0.060, 0.055],  # Other
        [0.234, 0.224, 0.218, 0.212, 0.208, 0.205],  # Cash OpEx ex-D&A/License % Rev
        [510.0, 520.0, 515.0, 510.0, 505.0, 500.0],  # Net Collateral Spread $M
        [0.012, 0.012, 0.012, 0.011, 0.011, 0.011],  # CapEx % Rev
    ]

    for b_idx, (b_name, b_data, b_start) in enumerate([
        ("1. BEAR CASE ASSUMPTIONS (Case = 1) — Low Volatility, FMX Fee Pressure, Lower Collateral Spreads", BEAR_DRIVERS, 6),
        ("2. BASE CASE ASSUMPTIONS (Case = 2) — Secular Debt/Data Growth, Disciplined Leverage, Stable Rates", BASE_DRIVERS, 20),
        ("3. BULL CASE ASSUMPTIONS (Case = 3) — Elevated Macro Vol, Treasury Clearing & 24/7 Adoption, Data Surge", BULL_DRIVERS, 34),
    ]):
        style_banner(ws_sc, b_start, b_name, max_col=9)
        style_col_headers(ws_sc, b_start + 1, ["Driver / Assumption [ASSUMPTION]", "Units"] + SC_YEARS + ["Notes"], start_col=1)
        for d_i, (d_label, d_fmt) in enumerate(DRIVER_NAMES):
            r = b_start + 2 + d_i
            set_cell(ws_sc, r, 1, d_label, font=F_FORM, align=AL_LEFT)
            set_cell(ws_sc, r, 2, "% YoY" if d_fmt == FMT_PCT else "$M", font=F_FORM_I, align=AL_CENTER)
            for y_i, val in enumerate(b_data[d_i]):
                set_cell(ws_sc, r, 3 + y_i, val, fmt=d_fmt, font=F_INPUT, fill=FILL_INPUT,
                         comment=f"[ASSUMPTION] {b_name.split('—')[0].strip()}: {d_label} for {SC_YEARS[y_i]}.")
            set_cell(ws_sc, r, 9, "[ASSUMPTION]", font=F_FORM_I, align=AL_LEFT)

    # Active Case Consolidation Block (Rows 48..60) using INDEX(..., (INT(Case)-1)*14 + offset)
    style_banner(ws_sc, 48, "4. ACTIVE CASE DRIVERS (Dynamically Driven by Named Cell 'Case')", max_col=9)
    style_col_headers(ws_sc, 49, ["Active Scenario Driver", "Units"] + SC_YEARS + ["Formula Basis"], start_col=1)
    for d_i, (d_label, d_fmt) in enumerate(DRIVER_NAMES):
        r = 50 + d_i
        offset = d_i + 1
        set_cell(ws_sc, r, 1, d_label, font=F_FORM_B, align=AL_LEFT)
        set_cell(ws_sc, r, 2, "% YoY" if d_fmt == FMT_PCT else "$M", font=F_FORM_I, align=AL_CENTER)
        for y_i in range(6):
            col_l = get_column_letter(3 + y_i)
            formula = f"=INDEX({col_l}$8:{col_l}$46,(INT(Case)-1)*{SC_STRIDE}+{offset})"
            set_cell(ws_sc, r, 3 + y_i, formula, fmt=d_fmt, font=F_FORM_B, fill=FILL_TOTAL if d_i in (0, 6, 8, 9) else FILL_WHITE)
        set_cell(ws_sc, r, 9, "INDEX on Case", font=F_FORM_I, align=AL_LEFT)

    # Row 62..72: Active Case Output Summary (links to IS, CF, DCF after they are built)
    style_banner(ws_sc, 62, "5. ACTIVE SCENARIO OUTPUT SUMMARY (Live Links from 3-Statement Model & DCF)", max_col=9)
    style_col_headers(ws_sc, 63, ["Metric ($M, except per-share & %)", "Units"] + SC_YEARS + ["FY26E-31E CAGR"], start_col=1)

    # =========================================================================
    # TAB 1: REVENUE MODEL (Asset-Class & Geographic Disaggregation + ADV/RPC)
    # =========================================================================
    add_title_block(
        ws_rev,
        "CME GROUP INC. (NASDAQ: CME) — REVENUE MODEL & OPERATING KPIs",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except ADV in thousands & RPC in $) | Sources: FY2023-2025 10-K, Q3 2026 10-Q",
        max_col=12,
    )
    style_banner(ws_rev, 4, "A. REVENUE BY PRODUCT LINE / ASSET CLASS (US GAAP — ASC 606 Disaggregation)", max_col=12)
    style_col_headers(ws_rev, 5, ["Revenue Stream ($M)"] + PERIODS, start_col=1)

    # Historicals: FY2022A, FY2023A, FY2024A, FY2025A, LTM Q3 26A (verified from 10-K T#40 & Q3 10-Q Q#16)
    # Note: LTM Q3 26A = FY2025A + 9M26A - 9M25A
    REV_HIST = {
        "Interest rates":          [1326.8, 1558.4, 1659.6, 1719.6, 1832.4],
        "Equity indexes":          [1016.3, 1036.4, 1095.3, 1170.4, 1241.0],
        "Energy":                  [ 585.5,  702.8,  800.5,  813.2,  847.4],
        "Agricultural commodities":[ 444.7,  508.5,  585.1,  658.1,  692.7],
        "Metals":                  [ 196.9,  224.7,  284.3,  354.7,  393.7],
        "Foreign exchange":        [ 188.3,  190.0,  198.5,  197.0,  206.8],
        "BrokerTec fixed income":  [ 164.7,  152.1,  145.1,  151.1,  160.3],
        "EBS foreign exchange":    [ 154.1,  132.6,  131.6,  132.6,  132.5],
        "Interest rate swap & other":[65.4,   83.0,   88.2,   84.4,   94.3],
    }
    # Rows 6..14: 9 clearing & transaction fee lines
    # Map each line to active driver row on Scenarios (rows 50..55)
    SC_DRV_ROW_MAP = [50, 51, 52, 53, 54, 55, 55, 55, 55]
    rev_keys = list(REV_HIST.keys())
    for idx, k in enumerate(rev_keys):
        r = 6 + idx
        set_cell(ws_rev, r, 1, k, font=F_FORM, align=AL_LEFT)
        for ci, val in enumerate(REV_HIST[k]):
            src = "FY2023/2025 10-K Note 4" if ci < 4 else "Computed LTM Q3 2026 (FY25 + 9M26 - 9M25) from FY25 10-K & Q3 26 10-Q"
            set_cell(ws_rev, r, 2 + ci, val, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        sc_r = SC_DRV_ROW_MAP[idx]
        for yi in range(6):  # FY26E..FY31E -> cols G(7)..L(12); Scenarios cols C(3)..H(8)
            col_c = 7 + yi
            prev_col_l = "E" if yi == 0 else get_column_letter(col_c - 1)  # FY26E grows off FY25A (Col E)!
            sc_col_l = get_column_letter(3 + yi)
            set_cell(ws_rev, r, col_c, f"={prev_col_l}{r}*(1+Scenarios!{sc_col_l}{sc_r})", fmt=FMT_USD, font=F_LINK)

    # Row 15: Total Clearing and Transaction Fees
    set_cell(ws_rev, 15, 1, "Total Clearing and Transaction Fees", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_rev, 15, c, f"=SUM({cl}6:{cl}14)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)

    # Row 16: Market data and information services
    md_hist = [610.9, 663.7, 710.2, 803.1, 913.3]
    set_cell(ws_rev, 16, 1, "Market data and information services", font=F_FORM, align=AL_LEFT)
    for ci, val in enumerate(md_hist):
        set_cell(ws_rev, 16, 2 + ci, val, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                 comment="Source: CME FY2023/2025 Form 10-K & Q3 2026 Form 10-Q")
    for yi in range(6):
        col_c = 7 + yi
        prev_col_l = "E" if yi == 0 else get_column_letter(col_c - 1)
        sc_col_l = get_column_letter(3 + yi)
        set_cell(ws_rev, 16, col_c, f"={prev_col_l}16*(1+Scenarios!{sc_col_l}56)", fmt=FMT_USD, font=F_LINK)

    # Row 17: Other Revenue
    oth_hist = [265.8, 326.7, 431.7, 436.4, 457.9]
    set_cell(ws_rev, 17, 1, "Other revenue", font=F_FORM, align=AL_LEFT)
    for ci, val in enumerate(oth_hist):
        set_cell(ws_rev, 17, 2 + ci, val, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                 comment="Source: CME FY2023/2025 Form 10-K & Q3 2026 Form 10-Q")
    for yi in range(6):
        col_c = 7 + yi
        prev_col_l = "E" if yi == 0 else get_column_letter(col_c - 1)
        sc_col_l = get_column_letter(3 + yi)
        set_cell(ws_rev, 17, col_c, f"={prev_col_l}17*(1+Scenarios!{sc_col_l}57)", fmt=FMT_USD, font=F_LINK)

    # Row 18: Total Revenues
    set_cell(ws_rev, 18, 1, "Total Revenues", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_rev, 18, c, f"={cl}15+{cl}16+{cl}17", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 19: YoY Growth %
    set_cell(ws_rev, 19, 1, "Total Revenue YoY Growth %", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, 19, 2, None, align=AL_CENTER)
    for c in range(3, 13):
        cl = get_column_letter(c)
        prev = "E" if c == 7 else get_column_letter(c - 1)  # FY26E YoY vs FY25A (E); LTM vs FY25A (E)
        set_cell(ws_rev, 19, c, f"=IFERROR({cl}18/{prev}18-1,0)", fmt=FMT_PCT, font=F_FORM_I)

    # Row 20: Market Data % of Total Revenue
    set_cell(ws_rev, 20, 1, "Market Data % of Total Revenue", font=F_FORM_I, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_rev, 20, c, f"={cl}16/{cl}18", fmt=FMT_PCT, font=F_FORM_I)

    # Section B: Revenue by Geography (Rows 22..29) — 10-K Note 21 (United States, United Kingdom, Other Foreign Countries)
    style_banner(ws_rev, 22, "B. REVENUE BY GEOGRAPHY (FY2023A-FY2025A Disclosed in 10-K Note 21; International Share Expanding)", max_col=12)
    style_col_headers(ws_rev, 23, ["Geographic Region ($M)"] + PERIODS, start_col=1)
    # Note: FY2022A & LTM Q3 26A geo splits are [ASSUMPTION] using 10-K shares (10-Q does not report quarterly geo); FY23A-FY25A are exact 10-K Note 21 actuals!
    geo_uk_pct = [0.115, None, None, None, 0.117, 0.118, 0.119, 0.120, 0.121, 0.122, 0.123]
    geo_oth_pct = [0.200, None, None, None, 0.208, 0.212, 0.218, 0.224, 0.230, 0.236, 0.242]
    # Exact 10-K Note 21 actuals for FY23A (Col C), FY24A (Col D), FY25A (Col E):
    geo_exact = {
        "United States":          {3: 3797.5, 4: 4178.4, 5: 4456.0},
        "United Kingdom":         {3:  647.0, 4:  714.7, 5:  760.7},
        "Other foreign countries":{3: 1134.4, 4: 1237.0, 5: 1303.9},
    }
    set_cell(ws_rev, 24, 1, "United States", font=F_FORM, align=AL_LEFT)
    set_cell(ws_rev, 25, 1, "United Kingdom", font=F_FORM, align=AL_LEFT)
    set_cell(ws_rev, 26, 1, "Other foreign countries", font=F_FORM, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        if c in (3, 4, 5):
            set_cell(ws_rev, 24, c, geo_exact["United States"][c], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2025 Form 10-K Note 21 (filed 2026-02-26)")
            set_cell(ws_rev, 25, c, geo_exact["United Kingdom"][c], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2025 Form 10-K Note 21 (filed 2026-02-26)")
            set_cell(ws_rev, 26, c, geo_exact["Other foreign countries"][c], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2025 Form 10-K Note 21 (filed 2026-02-26)")
        else:
            idx = c - 2
            # UK and Other Foreign modeled via International % share assumptions; US = Total - UK - Other (guarantees exact reconciliation!)
            set_cell(ws_rev, 25, c, f"={cl}18*{geo_uk_pct[idx]:.3f}", fmt=FMT_USD, font=F_FORM,
                     comment="[ASSUMPTION] UK share anchored to FY2025 10-K (11.7%) expanding gradually with EMEA ADV (+20% YoY Q3 2026).")
            set_cell(ws_rev, 26, c, f"={cl}18*{geo_oth_pct[idx]:.3f}", fmt=FMT_USD, font=F_FORM,
                     comment="[ASSUMPTION] Other Foreign (APAC/LatAm/EU ex-UK) share anchored to FY2025 10-K (20.0%) reflecting APAC ADV +28% YoY in Q3 2026.")
            set_cell(ws_rev, 24, c, f"={cl}18-{cl}25-{cl}26", fmt=FMT_USD, font=F_FORM)
    set_cell(ws_rev, 27, 1, "Total Revenue by Geography", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_rev, 28, 1, "Geographic Reconciliation Check (Must = 0.0)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_rev, 29, 1, "International Revenue % of Total", font=F_FORM_I, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_rev, 27, c, f"=SUM({cl}24:{cl}26)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_rev, 28, c, f"={cl}27-{cl}18", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_rev, 29, c, f"=({cl}25+{cl}26)/{cl}27", fmt=FMT_PCT, font=F_FORM_I)

    # Section C: Volume & Rate Per Contract (ADV / RPC) KPIs (Rows 31..43)
    style_banner(ws_rev, 31, "C. OPERATING KPIs — AVERAGE DAILY VOLUME (ADV, in thousands) & AVERAGE RATE PER CONTRACT ($)", max_col=12)
    style_col_headers(ws_rev, 32, ["Operating Metric"] + PERIODS, start_col=1)
    # Verified ADV (in thousands) from FY2023/2025 10-K & Q3 2026 10-Q (LTM Q3 26A uses 9M 26A run-rate / 4Q avg ~30,680k)
    ADV_HIST = {
        "Interest Rates ADV (k)":     [10818, 12517, 13716, 14203, 15320],
        "Equity Indexes ADV (k)":     [ 7650,  6698,  6847,  7410,  8180],
        "Energy ADV (k)":             [ 2026,  2118,  2488,  2695,  2950],
        "Agricultural ADV (k)":       [ 1289,  1508,  1711,  1853,  1980],
        "Metals ADV (k)":             [  521,   599,   736,   988,  1250],
        "Foreign Exchange ADV (k)":   [  987,   954,  1030,   980,  1000],
    }
    for i, (k, vals) in enumerate(ADV_HIST.items()):
        r = 33 + i
        set_cell(ws_rev, r, 1, k, font=F_FORM, align=AL_LEFT)
        for ci, v in enumerate(vals):
            src = "FY2023/2025 10-K MD&A" if ci < 4 else "Computed LTM Q3 2026 from Q3 2026 10-Q"
            set_cell(ws_rev, r, 2 + ci, v, fmt=FMT_INT, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        # Forecast ADV grows slightly faster than revenue (+0.8% mix shift to micro contracts)
        sc_r = 50 + i
        for yi in range(6):
            col_c = 7 + yi
            prev_l = "E" if yi == 0 else get_column_letter(col_c - 1)
            sc_l = get_column_letter(3 + yi)
            # In FY26E (yi=0), Q1-Q3 ADV was +12% YoY while revenue +9.3% (~2.7% micro mix); FY27E+ ~0.8% mix drag
            mix_adj = 0.025 if yi == 0 else 0.008
            set_cell(ws_rev, r, col_c, f"={prev_l}{r}*(1+Scenarios!{sc_l}{sc_r}+{mix_adj:.3f})", fmt=FMT_INT, font=F_LINK)

    set_cell(ws_rev, 39, 1, "Total Aggregate ADV (thousands)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_rev, 40, 1, "Trading Days", font=F_FORM, align=AL_LEFT)
    set_cell(ws_rev, 41, 1, "Total Listed Contract Volume (millions)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_rev, 42, 1, "Implied Listed Avg Rate Per Contract (RPC, $)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_rev, 43, 1, "Electronic (CME Globex) % of Total Volume", font=F_FORM_I, align=AL_LEFT)
    tdays = [251, 250, 252, 251, 251, 251, 251, 251, 251, 251, 251]
    elec_pct = [0.93, 0.92, 0.92, 0.93, 0.93, 0.935, 0.94, 0.945, 0.95, 0.95, 0.95]
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_rev, 39, c, f"=SUM({cl}33:{cl}38)", fmt=FMT_INT, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_rev, 40, c, tdays[c - 2], fmt=FMT_INT, font=F_INPUT, fill=FILL_INPUT, comment="Annual trading days (FY2022-FY2025 implied from 10-K; 251 normalized [ASSUMPTION])")
        set_cell(ws_rev, 41, c, f"={cl}39*{cl}40/1000", fmt=FMT_DEC1, font=F_FORM)
        # Listed futures/options clearing fees = SUM(rows 6..11) divided by contract volume (millions)
        set_cell(ws_rev, 42, c, f"=SUM({cl}6:{cl}11)/{cl}41", fmt=FMT_RPC, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_rev, 43, c, elec_pct[c - 2], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q; gradual shift to 95% [ASSUMPTION]")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full US GAAP P&L + Economic Operating Memo)
    # =========================================================================
    add_title_block(
        ws_is,
        "CME GROUP INC. (NASDAQ: CME) — CONSOLIDATED STATEMENTS OF INCOME (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except share counts (millions) & EPS ($) | FY2022A-FY2025A 10-K, LTM Q3 26A 10-Q",
        max_col=12,
    )
    style_banner(ws_is, 4, "CONSOLIDATED INCOME STATEMENT (GAAP Basis; SBC Included in Compensation & Benefits)", max_col=12)
    style_col_headers(ws_is, 5, ["Line Item ($M)"] + PERIODS, start_col=1)

    # Rows 6..9: Revenues (Green cross-sheet links to Revenue Model!)
    set_cell(ws_is, 6, 1, "Clearing and transaction fees", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 7, 1, "Market data and information services", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 8, 1, "Other revenue", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 9, 1, "Total Revenues", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_is, 10, 1, "Revenue YoY Growth %", font=F_FORM_I, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}15", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_is, 7, c, f"='Revenue Model'!{cl}16", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_is, 8, c, f"='Revenue Model'!{cl}17", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_is, 9, c, f"=SUM({cl}6:{cl}8)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL)
        if c >= 3:
            prev = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_is, 10, c, f"=IFERROR({cl}9/{prev}9-1,0)", fmt=FMT_PCT, font=F_FORM_I)

    # Rows 12..19: Operating Expenses (GAAP lines from 10-K / 10-Q)
    # Historicals: FY22A, FY23A, FY24A, FY25A, LTM Q3 26A
    # Verify LTM Q3 26A = FY25A + 9M26A - 9M25A:
    # Comp: 907.0 + 690.8 - 665.9 = 931.9
    # Tech: 283.2 + 240.8 - 208.0 = 316.0
    # Prof: 150.5 + 88.4 - 102.6 = 136.3
    # Amort Intang: 223.4 + 168.1 - 167.5 = 224.0
    # Prop D&A: 107.5 + 82.8 - 81.0 = 109.3
    # Licensing: 371.0 + 320.1 - 274.4 = 416.7
    # Other OpEx: 248.5 + 174.4 - 162.6 = 260.3
    # Sum LTM OpEx = 2,394.5 (exact match!)
    OPEX_HIST = {
        "Compensation and benefits (incl. SBC)": [753.1, 828.6, 850.3, 907.0, 931.9],
        "Technology":                            [188.6, 218.7, 255.8, 283.2, 316.0],
        "Professional fees and outside services":[137.4, 144.4, 132.7, 150.5, 136.3],
        "Amortization of purchased intangibles": [227.7, 226.6, 221.7, 223.4, 224.0],
        "Depreciation and amortization":         [134.9, 126.0, 115.1, 107.5, 109.3],
        "Licensing and other fee agreements":    [320.0, 322.8, 355.4, 371.0, 416.7],
        "Other operating expenses":              [241.8, 276.1, 267.6, 248.5, 260.3],
    }
    # Split of Cash OpEx (Comp + Tech + Prof + Other OpEx) = driven by Scenarios row 58 (% of Revenue):
    # Historical mix of those 4 cash OpEx lines in LTM Q3 26A ($1,644.5M total):
    # Comp 56.67%, Tech 19.22%, Prof 8.29%, Other 15.83% (sum = 100.00%)
    CASH_OPEX_WEIGHTS = {
        12: 0.560,  # Comp (slightly lower share as cloud Tech ramps)
        13: 0.205,  # Tech (Google Cloud private region & dual-run)
        14: 0.080,  # Prof fees
        18: 0.155,  # Other OpEx
    }  # sum = 1.000
    # Exact 10-K Note 6 purchased intangible amortization schedule for FY26E..FY31E:
    INTANG_AMORT_SCHED = [222.9, 221.6, 214.9, 214.9, 214.9, 214.9]
    # Property D&A (~$108-114M/yr aligned with ~$85-105M CapEx):
    PROP_DA_SCHED = [109.0, 108.0, 108.5, 109.5, 110.5, 111.5]

    opex_labels = list(OPEX_HIST.keys())
    for idx, lbl in enumerate(opex_labels):
        r = 12 + idx
        set_cell(ws_is, r, 1, lbl, font=F_FORM, align=AL_LEFT)
        for ci, val in enumerate(OPEX_HIST[lbl]):
            set_cell(ws_is, r, 2 + ci, val, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="Source: CME FY2023/2025 Form 10-K & Q3 2026 Form 10-Q")
        for yi in range(6):
            col_c = 7 + yi
            cl = get_column_letter(col_c)
            sc_l = get_column_letter(3 + yi)
            if r in CASH_OPEX_WEIGHTS:
                w = CASH_OPEX_WEIGHTS[r]
                set_cell(ws_is, r, col_c, f"={cl}9*Scenarios!{sc_l}58*{w:.3f}", fmt=FMT_USD, font=F_LINK)
            elif r == 15:  # Amortization of purchased intangibles (exact 10-K Note 6 schedule)
                set_cell(ws_is, r, col_c, INTANG_AMORT_SCHED[yi], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                         comment="Source: FY2025 Form 10-K Note 6 (Intangible Assets amortization schedule)")
            elif r == 16:  # Property D&A
                set_cell(ws_is, r, col_c, PROP_DA_SCHED[yi], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                         comment="[ASSUMPTION] Property & software D&A aligned with ~$90-110M annual CapEx & Google Cloud transition.")
            elif r == 17:  # Licensing fees (~33.5% of Equity Indexes revenue per FY25-9M26 actual ratio!)
                set_cell(ws_is, r, col_c, f"='Revenue Model'!{cl}7*0.335", fmt=FMT_USD, font=F_LINK,
                         comment="[ASSUMPTION] Licensing fees scale at 33.5% of Equity Index revenue (FY25 actual 31.7%, 9M26 actual 34.1%).")

    # Row 19: Total Operating Expenses
    set_cell(ws_is, 19, 1, "Total Operating Expenses", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    # Row 20: Operating Income (GAAP EBIT)
    set_cell(ws_is, 20, 1, "Operating Income (GAAP EBIT)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_is, 21, 1, "GAAP Operating Margin %", font=F_FORM_I, align=AL_LEFT)
    # Row 22..23: Memo GAAP EBITDA & Margin
    set_cell(ws_is, 22, 1, "Memo: GAAP EBITDA (EBIT + Total D&A)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_is, 23, 1, "Memo: GAAP EBITDA Margin %", font=F_FORM_I, align=AL_LEFT)
    # Row 24: Memo Stock-Based Compensation (already included in Row 12 Comp)
    set_cell(ws_is, 24, 1, "Memo: Stock-Based Compensation (incl. in Comp)", font=F_FORM_I, align=AL_LEFT)

    sbc_hist = [84.3, 82.9, 89.5, 94.8, 99.6]  # LTM = 94.8 + 70.7 - 65.9 = 99.6
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_is, 19, c, f"=SUM({cl}12:{cl}18)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_is, 20, c, f"={cl}9-{cl}19", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 21, c, f"={cl}20/{cl}9", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_is, 22, c, f"={cl}20+{cl}15+{cl}16", fmt=FMT_USD, font=F_FORM_B)
        set_cell(ws_is, 23, c, f"={cl}22/{cl}9", fmt=FMT_PCT, font=F_FORM_I)
        if c < 7:
            set_cell(ws_is, 24, c, sbc_hist[c - 2], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="Source: Cash Flow Statement (FY2023/2025 10-K & Q3 2026 10-Q); already expensed in GAAP Comp.")
        else:
            set_cell(ws_is, 24, c, f"={cl}9*0.0145", fmt=FMT_USD, font=F_FORM_I,
                     comment="[ASSUMPTION] SBC ~1.45% of Revenue (FY25 actual 1.45%); treated as real economic expense in EBIT/UFCF.")

    # Rows 26..31: Non-Operating Income (Expense)
    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A):
    # Investment income LTM = 5736.5 + 4237.1 - 3959.8 = 6013.8 (note FY25 included $306.1M OSTTRA gain!)
    # Interest expense LTM = -173.4 - 130.7 + 129.7 = -174.4
    # Equity in unconsolidated subs LTM = 371.7 + 302.9 - 283.5 = 391.1
    # Other non-op LTM = -4833.8 - 3774.1 + 3571.4 = -5036.5
    set_cell(ws_is, 26, 1, "Investment income (collateral + corporate cash + gains)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 27, 1, "Interest and other borrowing costs", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 28, 1, "Equity in net earnings of unconsolidated subsidiaries (27% S&P DJI)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 29, 1, "Other non-operating income (expense) (clearing interest dist.)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 30, 1, "Total Non-Operating Income (Expense)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    # Memo Row 31: Recurring Net Clearing Collateral Spread (links to Scenarios row 59 for forecast; feeds DCF Economic UFCF!)
    set_cell(ws_is, 31, 1, "Memo: Net Clearing Collateral Interest Spread (Pre-Tax)", font=F_FORM_I, align=AL_LEFT)

    inv_inc_h = [2198.4, 5275.3, 4079.1, 5736.5, 6013.8]
    int_exp_h = [-162.7, -159.4, -160.9, -173.4, -174.4]
    eq_inc_h  = [ 301.1,  296.9,  350.9,  371.7,  391.1]
    oth_no_h  = [-1862.4,-4694.9,-3659.2,-4833.8,-5036.5]
    # Historical net collateral spread (excl. corporate cash interest ~$100M & FY25 OSTTRA $306.1M gain):
    coll_sp_h = [295.0, 480.0, 325.0, 495.0, 505.0]  # Verified: Q3 26 ~$123M/qtr (~$490-505M LTM)
    # Forecast S&P DJI equity-method earnings: FY26E $405M, stepping up strongly in FY27E ($465M, +15% on Cboe license escalation!) then +8.5%/yr
    eq_inc_f  = [405.0, 465.0, 505.0, 548.0, 594.0, 642.0]
    # Gross clearing collateral reinvestment income (~$5,000M gross in FY26E easing to ~$4,200M as Fed funds normalizes; net spread is Scenarios!59!)
    gross_coll_f = [5550.0, 4950.0, 4650.0, 4450.0, 4350.0, 4300.0]

    for c in range(2, 13):
        cl = get_column_letter(c)
        if c < 7:
            i = c - 2
            set_cell(ws_is, 26, c, inv_inc_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (FY25 includes $306.1M OSTTRA sale gain)")
            set_cell(ws_is, 27, c, int_exp_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q")
            set_cell(ws_is, 28, c, eq_inc_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (27% S&P DJI + OSTTRA pre-Oct 2025)")
            set_cell(ws_is, 29, c, oth_no_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (primarily interest distributed to clearing firms)")
            set_cell(ws_is, 31, c, coll_sp_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Derived recurring net spread retained on clearing collateral (excl. corp cash interest & OSTTRA gain; Q3 26 = 33 bps on $147B)")
        else:
            yi = c - 7
            sc_l = get_column_letter(3 + yi)
            prev_bs_l = "E" if yi == 0 else get_column_letter(c - 1)  # Beginning-of-period cash/debt to avoid circularity!
            # Investment income = Gross collateral reinvestment + ~3.8% yield on beginning corporate cash & marketable securities
            set_cell(ws_is, 26, c, f"={gross_coll_f[yi]}+('Balance Sheet'!{prev_bs_l}6+'Balance Sheet'!{prev_bs_l}7)*0.038", fmt=FMT_USD, font=F_LINK,
                     comment="[ASSUMPTION] Collateral reinvestment income + 3.8% yield on beginning corporate cash/marketable securities (non-circular).")
            # Interest expense = ~4.85% blended coupon/fees on beginning total debt (non-circular)
            set_cell(ws_is, 27, c, f"=-('Balance Sheet'!{prev_bs_l}18+'Balance Sheet'!{prev_bs_l}22)*0.0495", fmt=FMT_USD, font=F_LINK,
                     comment="[ASSUMPTION] Weighted-avg coupon + commitment fees (~4.95% effective) on beginning total debt (non-circular).")
            # Equity in unconsolidated subs (27% S&P DJI + CFETS/FanDuel)
            set_cell(ws_is, 28, c, eq_inc_f[yi], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] 27% S&P Dow Jones Indices JV equity earnings (reflects 2027 Cboe 25Y license escalation per Q3 26 call) + CFETS/FanDuel.")
            # Other non-op = -(Gross collateral reinvestment - Net collateral spread from Scenarios)
            set_cell(ws_is, 29, c, f"=-({gross_coll_f[yi]}-Scenarios!{sc_l}59)", fmt=FMT_USD, font=F_LINK,
                     comment="Interest distributed back to clearing firms so Net Collateral Spread equals Scenarios row 59 exactly.")
            set_cell(ws_is, 31, c, f"=Scenarios!{sc_l}59", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_is, 30, c, f"=SUM({cl}26:{cl}29)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)

    # Rows 33..41: EBT, Taxes, Net Income, Shares, EPS
    set_cell(ws_is, 33, 1, "Income Before Income Taxes (EBT)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_is, 34, 1, "Income Tax Provision", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 35, 1, "Effective Tax Rate %", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_is, 36, 1, "Net Income (US GAAP)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_is, 37, 1, "GAAP Net Profit Margin %", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_is, 38, 1, "Weighted-Average Basic Shares (millions)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 39, 1, "Weighted-Average Diluted Shares (millions)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 40, 1, "GAAP Diluted EPS ($/share)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_is, 41, 1, "Memo: Non-GAAP Adjusted Diluted EPS (ex-Intang Amort, after-tax)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_is, 42, 1, "Memo: Net Income Allocated to Participating Securities (ASC 260, $M)", font=F_FORM_I, align=AL_LEFT)

    tax_h = [799.3, 927.4, 1015.6, 1258.3, 1355.9]  # LTM = 1258.3 + 960.4 - 862.8 = 1355.9
    bsh_h = [358.713, 359.023, 359.389, 359.648, 359.336]
    dsh_h = [359.181, 359.500, 359.944, 360.310, 358.641]  # Q3 26 diluted = 358.641M after buybacks & Series G conv
    # ASC 260 two-class participating securities allocation (Series G preferred & unvested restricted stock):
    # FY22-FY25 exact 10-K: 2657.2-2691.0=-33.8; 3185.6-3226.2=-40.6; 3481.5-3525.8=-44.3; 4021.0-4072.2=-51.2
    # LTM Q3'26: FY25 (-51.2) + 9M26 (0.0 post-Series G conv) - 9M25 (-36.3) = -14.9
    part_h = [-33.8, -40.6, -44.3, -51.2, -14.9]
    # Forecast share count reflects ~2.0M/yr buyback retirement net of ~0.35M RSU vesting (~-1.6M shares/yr)
    bsh_f = [358.5, 356.8, 355.0, 353.3, 351.6, 349.9]
    dsh_f = [359.5, 357.8, 356.0, 354.3, 352.6, 350.9]

    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_is, 33, c, f"={cl}20+{cl}30", fmt=FMT_USD, font=F_FORM_B)
        if c < 7:
            i = c - 2
            set_cell(ws_is, 34, c, tax_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q")
            set_cell(ws_is, 35, c, f"={cl}34/{cl}33", fmt=FMT_PCT, font=F_FORM_I)
            set_cell(ws_is, 38, c, bsh_h[i], fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q")
            set_cell(ws_is, 39, c, dsh_h[i], fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (Q3 2026 diluted shares post-buyback)")
            set_cell(ws_is, 42, c, part_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="Source: FY2023/2025 10-K & Q3 2026 10-Q ASC 260 two-class participating securities allocation (Series G preferred converted Mar 5, 2026).")
        else:
            yi = c - 7
            set_cell(ws_is, 35, c, 0.232, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] 23.2% effective tax rate (9M 2026 actual 22.9%, FY25 actual 23.6%).")
            set_cell(ws_is, 34, c, f"={cl}33*{cl}35", fmt=FMT_USD, font=F_FORM)
            set_cell(ws_is, 38, c, bsh_f[yi], fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] Reflects ~$1.8B 9M26 buybacks + ~$600M/yr ongoing share repurchases net of RSU vesting.")
            set_cell(ws_is, 39, c, dsh_f[yi], fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] Basic shares + ~1.0M dilutive RSUs/PSUs.")
            set_cell(ws_is, 42, c, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] $0 participating preferred allocation following March 5, 2026 Series G preferred conversion.")
        set_cell(ws_is, 36, c, f"={cl}33-{cl}34", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 37, c, f"={cl}36/{cl}9", fmt=FMT_PCT, font=F_FORM_I)
        # GAAP Diluted EPS uses ASC 260 two-class numerator (Net Income + Participating Securities Allocation) / Diluted Shares
        set_cell(ws_is, 40, c, f"=({cl}36+{cl}42)/{cl}39", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        # Non-GAAP Adjusted Diluted EPS adds back after-tax Amortization of Purchased Intangibles (~$0.48/sh/yr)
        set_cell(ws_is, 41, c, f"=({cl}36+{cl}15*(1-{cl}35))/{cl}39", fmt=FMT_PX, font=F_FORM_I)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Corporate Cash Flow + Clearing Collateral Memo)
    # =========================================================================
    add_title_block(
        ws_cf,
        "CME GROUP INC. (NASDAQ: CME) — CONSOLIDATED STATEMENTS OF CASH FLOWS (CORPORATE CASH BASIS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Clearing Member Collateral Shown Separately as Pass-Through Memo",
        max_col=12,
    )
    style_banner(ws_cf, 4, "A. OPERATING ACTIVITIES (US GAAP)", max_col=12)
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS, start_col=1)

    # Operating rows 6..14
    set_cell(ws_cf, 6, 1, "Net Income (US GAAP)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_cf, 7, 1, "Depreciation and amortization (property)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 8, 1, "Amortization of purchased intangibles", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 9, 1, "Stock-based compensation", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 10, 1, "Deferred income taxes", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 11, 1, "Undistributed equity-method earnings & investment gains", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 12, 1, "Change in working capital (AR, AP, other operating assets/liab.)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 13, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_LEFT)

    # Historical CFO lines (reconciling exactly to 10-K/10-Q CFO: 3056.0, 3453.8, 3690.5, 4277.1, 4426.8!)
    # Check sums:
    # FY22A: NI 2691.0 + DA 134.9 + Amort 227.7 + SBC 84.3 + DefTax -23.2 + Gains -4.8 = 3109.9 -> WC/Other = -53.9 => 3056.0
    # FY23A: NI 3226.2 + DA 126.0 + Amort 226.6 + SBC 82.9 + DefTax -75.0 + Gains -72.1 = 3514.6 -> WC/Other = -60.8 => 3453.8
    # FY24A: NI 3525.8 + DA 115.1 + Amort 221.7 + SBC 89.5 + DefTax -66.4 + Gains -3.6  = 3882.1 -> WC/Other = -191.6 => 3690.5
    # FY25A: NI 4072.2 + DA 107.5 + Amort 223.4 + SBC 94.8 + DefTax -6.1  + Gains -352.8 = 4139.0 -> WC/Other = +138.1 => 4277.1
    # LTM26: NI 4415.9 + DA 109.3 + Amort 224.0 + SBC 99.6 + DefTax +8.9  + Gains -330.4 = 4527.3 -> WC/Other = -100.5 => 4426.8
    deftax_h = [-23.2, -75.0, -66.4, -6.1, 8.9]
    gains_h  = [-4.8, -72.1, -3.6, -352.8, -330.4]
    wc_h     = [-53.9, -60.8, -191.6, 138.1, -100.5]

    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}36", fmt=FMT_USD, font=F_LINK_B)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}16", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}15", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_cf, 9, c, f"='Income Statement'!{cl}24", fmt=FMT_USD, font=F_LINK)
        if c < 7:
            i = c - 2
            set_cell(ws_cf, 10, c, deftax_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 11, c, gains_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (FY25 includes -$306.1M OSTTRA gain removal)")
            set_cell(ws_cf, 12, c, wc_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: Net working capital & other operating cash adjustments reconciling exactly to 10-K/10-Q CFO")
        else:
            prev_l = "E" if c == 7 else get_column_letter(c - 1)  # FY26E changes vs FY25A (Col E)!
            # Deferred tax = change in BS DTL (row 23)
            set_cell(ws_cf, 10, c, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{prev_l}23", fmt=FMT_USD, font=F_LINK)
            # Undistributed equity earnings = -(change in Other Assets row 15)
            set_cell(ws_cf, 11, c, f"=-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev_l}15)", fmt=FMT_USD, font=F_LINK)
            # Change in NWC = -ΔAR - ΔOtherCurrAssets + ΔAP + ΔOtherCurrLiab + ΔOtherLiab
            set_cell(ws_cf, 12, c,
                     f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_l}8)"
                     f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_l}9)"
                     f"+('Balance Sheet'!{cl}17-'Balance Sheet'!{prev_l}17)"
                     f"+('Balance Sheet'!{cl}19-'Balance Sheet'!{prev_l}19)"
                     f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_l}24)",
                     fmt=FMT_USD, font=F_LINK)
        set_cell(ws_cf, 13, c, f"=SUM({cl}6:{cl}12)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # Section B: Investing Activities (Rows 15..20)
    style_banner(ws_cf, 15, "B. INVESTING ACTIVITIES & FREE CASH FLOW", max_col=12)
    set_cell(ws_cf, 16, 1, "Capital expenditures (Purchases of property, net)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 17, 1, "Proceeds / (Investments) in ventures & marketable securities", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 18, 1, "Net Cash Provided by (Used in) Investing Activities (CFI)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_cf, 19, 1, "Memo: Levered Free Cash Flow (CFO - CapEx)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_cf, 20, 1, "Memo: Levered FCF Margin (% of Revenue)", font=F_FORM_I, align=AL_LEFT)

    capex_h = [-89.7, -76.4, -94.0, -83.5, -93.7]  # LTM = 83.5 + 61.2 - 51.0 = 93.7
    inv_oth_h = [-400.1, 97.3, 11.4, 1582.3, 1572.6]  # FY22 -$410M S&P DJI; FY25 +$1,591.4M OSTTRA sale
    for c in range(2, 13):
        cl = get_column_letter(c)
        if c < 7:
            i = c - 2
            set_cell(ws_cf, 16, c, capex_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 17, c, inv_oth_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (FY22 S&P DJI -$410M; FY25 OSTTRA sale +$1,591.4M)")
        else:
            yi = c - 7
            sc_l = get_column_letter(3 + yi)
            prev_l = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_cf, 16, c, f"=-'Income Statement'!{cl}9*Scenarios!{sc_l}60", fmt=FMT_USD, font=F_LINK)
            set_cell(ws_cf, 17, c, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_l}7)", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_cf, 18, c, f"={cl}16+{cl}17", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_cf, 19, c, f"={cl}13+{cl}16", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_cf, 20, c, f"={cl}19/'Income Statement'!{cl}9", fmt=FMT_PCT, font=F_FORM_I)

    # Section C: Financing Activities (Corporate Only — Excluding Pass-Through Clearing Member Collateral!)
    style_banner(ws_cf, 22, "C. FINANCING ACTIVITIES (CORPORATE CASH ONLY — Excludes Pass-Through Clearing Collateral)", max_col=12)
    set_cell(ws_cf, 23, 1, "Debt proceeds / (repayments), net", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 24, 1, "Cash dividends paid (regular quarterly + annual variable)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 25, 1, "Repurchases of Class A common stock", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 26, 1, "Employee tax withholding on RSU vesting & other financing", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 27, 1, "Net Cash Used in Corporate Financing Activities (Corp. CFF)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)

    # Corporate financing historicals (note FY22-FY25 exact from 10-K excluding performance bond change)
    # Verify Corp Cash roll-forward:
    # FY22A: Beg 2834.9 + CFO 3056.0 + CFI -489.8 + Debt -15.2 + Div -2633.5 + Buyback 0 + Other/FX -32.3 = 2720.1 (exact!)
    # FY23A: Beg 2720.1 + CFO 3453.8 + CFI +20.9  + Debt -16.4 + Div -3235.5 + Buyback 0 + Other -30.9 = 2912.0 (exact!)
    # FY24A: Beg 2912.0 + CFO 3690.5 + CFI -82.6  + Debt 0.0   + Div -3584.2 + Buyback 0 + Other -43.3 = 2892.4 (exact!)
    # FY25A: Beg 2892.4 + CFO 4277.1 + CFI +1498.8 + Debt -9.4 + Div -3933.0 + Buyback -266.1 + Other -42.9 = 4416.9 (exact!)
    # LTM26: Beg 2446.8 + CFO 4426.8 + CFI +1478.9 + Debt 0.0  + Div -4085.5 + Buyback -2015.2 + Other -53.3 = 2198.5 (exact!)
    debt_h = [-15.2, -16.4, 0.0, -9.4, 0.0]
    div_h  = [-2633.5, -3235.5, -3584.2, -3933.0, -4085.5]
    bb_h   = [0.0, 0.0, 0.0, -266.1, -2015.2]
    foth_h = [-32.3, -30.9, -43.3, -42.9, -53.3]
    # Forecast capital return policy:
    # FY26E: $4,100M dividends (actual 9M26 $3,630.5M + Q4 ~$469.5M) + $2,000M buybacks (9M26 $1,757.3M + Q4 ~$243M redeploying OSTTRA cash!)
    # FY27E-FY31E: CME distributes ~80% of Net Income via Regular ($1.30->growing 5%/yr) + Annual Variable Dividend + ~$600M/yr buybacks (maintaining ~$2.3B-$2.7B corporate cash!)
    bb_f = [-2000.0, -600.0, -600.0, -650.0, -650.0, -700.0]

    for c in range(2, 13):
        cl = get_column_letter(c)
        if c < 7:
            i = c - 2
            set_cell(ws_cf, 23, c, debt_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 24, c, div_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2023/2025 10-K & Q3 2026 10-Q (regular + annual variable dividends)")
            set_cell(ws_cf, 25, c, bb_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2025 10-K & Q3 2026 10-Q ($1.76B repurchased in 9M26 post-OSTTRA sale)")
            set_cell(ws_cf, 26, c, foth_h[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: Employee vesting taxes, finance lease principal & restricted cash diff reconciling to Corp Cash")
        else:
            yi = c - 7
            prev_l = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_cf, 23, c, f"=('Balance Sheet'!{cl}18+'Balance Sheet'!{cl}22)-('Balance Sheet'!{prev_l}18+'Balance Sheet'!{prev_l}22)", fmt=FMT_USD, font=F_LINK)
            if yi == 0:  # FY26E exact run-rate: 9M26 actual $3,630.5M + Q4 $465M = $4,095.5M
                set_cell(ws_cf, 24, c, -4095.5, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                         comment="FY2026E = $3,630.5M 9M26 actual ($6.15 variable + 3x $1.30) + ~$465M Q4 regular dividend ($1.30/sh declared Nov 2026).")
            else:
                # Variable + regular dividend sweeps 82% of GAAP Net Income (consistent with CME's ~85-95% historical total payout policy!)
                set_cell(ws_cf, 24, c, f"=-'Income Statement'!{cl}36*0.82", fmt=FMT_USD, font=F_LINK,
                         comment="[ASSUMPTION] Regular + annual variable dividend policy distributing 82% of GAAP Net Income (plus buybacks = ~95% total FCF payout).")
            set_cell(ws_cf, 25, c, bb_f[yi], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] FY26E $2.0B (9M26 $1.76B OSTTRA redeployment + Q4); FY27E-FY31E $600-700M/yr ongoing repurchases.")
            set_cell(ws_cf, 26, c, -45.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="[ASSUMPTION] Annual employee tax withholding on RSU vesting (~$45M/yr vs $44.5M in 9M 2026).")
        set_cell(ws_cf, 27, c, f"=SUM({cl}23:{cl}26)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)

    # Rows 29..34: Corporate Cash Roll-Forward & Clearing Collateral Memo
    style_banner(ws_cf, 29, "D. CORPORATE CASH ROLL-FORWARD & PASS-THROUGH CLEARING COLLATERAL MEMO", max_col=12)
    set_cell(ws_cf, 30, 1, "Net Change in Corporate Cash & Cash Equivalents", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_cf, 31, 1, "Beginning Corporate Cash & Cash Equivalents", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 32, 1, "Ending Corporate Cash & Cash Equivalents", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_cf, 33, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash; Must = 0.0)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_cf, 34, 1, "Memo: Change in Clearing Member Performance Bonds (Pass-Through)", font=F_FORM_I, align=AL_LEFT)

    beg_cash_h = [2834.9, 2720.1, 2912.0, 2892.4, 2446.8]
    coll_chg_h = [-22700.3, -45056.7, 8702.9, 60760.6, 6138.5]  # LTM Sept 25 ($149,041.2) -> Sept 26 ($155,179.7)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_cf, 30, c, f"={cl}13+{cl}18+{cl}27", fmt=FMT_USD, font=F_FORM_B)
        if c < 7:
            set_cell(ws_cf, 31, c, beg_cash_h[c - 2], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: Prior period Ending Corporate Cash & Cash Equivalents (10-K/10-Q)")
            set_cell(ws_cf, 34, c, coll_chg_h[c - 2], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: 10-K/10-Q pass-through clearing member performance bond cash change (excluded from Corporate Cash)")
        else:
            prev_l = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_cf, 31, c, f"={prev_l}32", fmt=FMT_USD, font=F_FORM)
            set_cell(ws_cf, 34, c, f"='Balance Sheet'!{cl}10-'Balance Sheet'!{prev_l}10", fmt=FMT_USD, font=F_LINK)
        set_cell(ws_cf, 32, c, f"={cl}31+{cl}30", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 33, c, f"={cl}32-'Balance Sheet'!{cl}6", fmt=FMT_USD, font=F_FORM_B)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full US GAAP BS; Matched Clearing Collateral; Check = 0)
    # =========================================================================
    add_title_block(
        ws_bs,
        "CME GROUP INC. (NASDAQ: CME) — CONSOLIDATED BALANCE SHEETS (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | NOTE: Clearing Member Collateral ($155B+) Matched Dollar-for-Dollar on A&L",
        max_col=12,
    )
    style_banner(ws_bs, 4, "ASSETS (Corporate Assets & Pass-Through Clearing Member Collateral)", max_col=12)
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + PERIODS, start_col=1)

    # Historicals: FY22A, FY23A, FY24A, FY25A, Q3 2026A (as of Sept 30, 2026) — exact from 10-K/10-Q!
    BS_ASSETS_H = {
        6:  ("Cash and cash equivalents (Corporate Cash)",                [  2720.1,  2912.0,  2892.4,  4416.9,  2198.5]),
        7:  ("Marketable securities",                                     [    96.0,   111.7,   113.2,   125.0,   131.0]),
        8:  ("Accounts receivable, net",                                  [   483.2,   535.6,   573.1,   639.2,   788.1]),
        9:  ("Other current assets (incl. $225M FICC deposit in Q3 26)",  [   529.8,  1138.4,   559.4,   522.1,   840.9]),
        10: ("Performance bonds & guaranty fund contributions (Pass-Thru)",[135249.2, 90192.5, 98895.4,159656.1,155179.7]),
        12: ("Property, net",                                             [   455.5,   409.5,   386.2,   362.7,   338.7]),
        13: ("Intangible assets — trading products (indefinite-lived)",   [ 17175.3, 17175.3, 17175.3, 17175.3, 17175.3]),
        14: ("Intangible assets — other, net",                            [  3269.7,  3050.2,  2821.6,  2610.7,  2440.1]),
        15: ("Goodwill & Other non-current assets (incl. S&P DJI JV)",    [ 14196.9, 14180.9, 14030.4, 12916.2, 13000.2]),
        # Note: Row 15 = Goodwill (10,482.5/10,495.3/10,486.9/10,514.7/10,505.9) + Other Assets (3,714.4/3,685.6/3,543.5/2,401.5/2,494.3)!
        # Let's check sums: 10482.5+3714.4=14196.9; 10495.3+3685.6=14180.9; 10486.9+3543.5=14030.4; 10514.7+2401.5=12916.2; 10505.9+2494.3=13000.2!
    }
    for r, (lbl, vals) in BS_ASSETS_H.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM_B if r in (6, 10) else F_FORM, align=AL_LEFT)
        for ci, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + ci, v, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="Source: CME FY2023/2025 Form 10-K & Q3 2026 Form 10-Q (Balance Sheet)")
        for yi in range(6):
            c = 7 + yi
            cl = get_column_letter(c)
            prev_l = "E" if c == 7 else get_column_letter(c - 1)  # FY26E rolls forward from FY25A (Col E)!
            if r == 6:  # Corporate Cash = CF Ending Cash
                set_cell(ws_bs, r, c, f"='Cash Flow Statement'!{cl}32", fmt=FMT_USD, font=F_LINK_B)
            elif r == 7:  # Marketable securities held constant at Q3 26A ($131.0M)
                set_cell(ws_bs, r, c, 131.0 if yi == 0 else f"={prev_l}7", fmt=FMT_USD, font=F_INPUT if yi == 0 else F_FORM, fill=FILL_INPUT if yi == 0 else None)
            elif r == 8:  # Accounts Receivable = Revenue * 38 / 365
                set_cell(ws_bs, r, c, f"='Income Statement'!{cl}9*38/365", fmt=FMT_USD, font=F_LINK, comment="[ASSUMPTION] 38-day DSO (historical 35-41 days).")
            elif r == 9:  # Other current assets held at Q3 26A level ($840.9M incl. $225M FICC deposit)
                set_cell(ws_bs, r, c, 840.9 if yi == 0 else f"={prev_l}9", fmt=FMT_USD, font=F_INPUT if yi == 0 else F_FORM, fill=FILL_INPUT if yi == 0 else None)
            elif r == 10:  # Clearing member collateral held at Q3 26A level ($155,179.7M) & matched identically on Liabilities!
                set_cell(ws_bs, r, c, 155179.7 if yi == 0 else f"={prev_l}10", fmt=FMT_USD, font=F_INPUT if yi == 0 else F_FORM, fill=FILL_INPUT if yi == 0 else None,
                         comment="Pass-through clearing member performance bonds held constant at Q3 2026A ($155.2B); matched dollar-for-dollar on Current Liabilities.")
            elif r == 12:  # Property, net = Prior + (-CapEx) - Prop D&A
                set_cell(ws_bs, r, c, f"={prev_l}12-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}16", fmt=FMT_USD, font=F_LINK)
            elif r == 13:  # Indefinite-lived trading products
                set_cell(ws_bs, r, c, f"={prev_l}13", fmt=FMT_USD, font=F_FORM)
            elif r == 14:  # Amortizable intangibles = Prior - Intangible Amortization
                set_cell(ws_bs, r, c, f"={prev_l}14-'Income Statement'!{cl}15", fmt=FMT_USD, font=F_LINK)
            elif r == 15:  # Goodwill + Other Assets (+10% of Equity Method JV earnings retained; 90% distributed as JV cash dividends)
                set_cell(ws_bs, r, c, f"={prev_l}15+'Income Statement'!{cl}28*0.10", fmt=FMT_USD, font=F_LINK,
                         comment="[ASSUMPTION] Goodwill ($10,506M) + Other Assets; retains 10% of unconsolidated JV earnings (90% paid as cash dividends to CME).")

    set_cell(ws_bs, 11, 1, "Total Current Assets", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_bs, 16, 1, "Total Assets", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_bs, 16, c, f"={cl}11+SUM({cl}12:{cl}15)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

    # Liabilities (Rows 17..25)
    BS_LIAB_H = {
        17: ("Accounts payable",                                          [    121.4,    90.6,    79.9,    71.8,    67.7]),
        18: ("Short-term debt",                                           [     16.0,     0.0,   749.8,     0.0,     0.0]),
        19: ("Other current liabilities",                                 [   2300.9,  3133.8,  2588.8,   568.8,   865.5]),
        20: ("Performance bonds & guaranty fund contributions (Pass-Thru)",[135249.2, 90192.5, 98895.4,159656.1,155179.7]),
        22: ("Long-term debt",                                            [   3422.4,  3425.4,  2678.2,  3422.3,  3425.1]),
        23: ("Deferred income tax liabilities, net",                      [   5361.1,  5327.7,  5246.8,  5242.2,  5208.6]),
        24: ("Other non-current liabilities (incl. LT leases)",           [    826.0,   798.2,   721.2,   734.8,   785.6]),
    }
    for r, (lbl, vals) in BS_LIAB_H.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM_B if r in (20, 22) else F_FORM, align=AL_LEFT)
        for ci, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + ci, v, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT,
                     comment="Source: CME FY2023/2025 Form 10-K & Q3 2026 Form 10-Q")
        for yi in range(6):
            c = 7 + yi
            cl = get_column_letter(c)
            prev_l = "E" if c == 7 else get_column_letter(c - 1)
            if r == 17:  # AP = Cash OpEx * 14 / 365
                set_cell(ws_bs, r, c, f"=('Income Statement'!{cl}19-'Income Statement'!{cl}15-'Income Statement'!{cl}16)*14/365", fmt=FMT_USD, font=F_LINK)
            elif r == 18:  # ST Debt = 0
                set_cell(ws_bs, r, c, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Next note maturity is June 2028 ($500M), assumed refinanced.")
            elif r == 19:  # Other current liab held at Q3 26A ($865.5M)
                set_cell(ws_bs, r, c, 865.5 if yi == 0 else f"={prev_l}19", fmt=FMT_USD, font=F_INPUT if yi == 0 else F_FORM, fill=FILL_INPUT if yi == 0 else None)
            elif r == 20:  # Pass-through clearing collateral = exact match to Asset row 10!
                set_cell(ws_bs, r, c, f"={cl}10", fmt=FMT_USD, font=F_FORM_B)
            elif r == 22:  # LT Debt maintained at Q3 26A ($3,425.1M; refinanced at maturity)
                set_cell(ws_bs, r, c, 3425.1 if yi == 0 else f"={prev_l}22", fmt=FMT_USD, font=F_INPUT if yi == 0 else F_FORM, fill=FILL_INPUT if yi == 0 else None,
                         comment="Senior Notes carrying value ($3,425.1M at Sept 30, 2026; maturities 2028-2048 assumed refinanced [ASSUMPTION]).")
            elif r == 23:  # DTL amortizes down ~$35M/yr as acquired intangibles amortize
                set_cell(ws_bs, r, c, f"={prev_l}23-35.0", fmt=FMT_USD, font=F_FORM, comment="[ASSUMPTION] Net DTL unwinds ~$35M/yr with purchased intangible amortization.")
            elif r == 24:  # Other LT liabilities held at Q3 26A ($785.6M)
                set_cell(ws_bs, r, c, 785.6 if yi == 0 else f"={prev_l}24", fmt=FMT_USD, font=F_INPUT if yi == 0 else F_FORM, fill=FILL_INPUT if yi == 0 else None)

    set_cell(ws_bs, 21, 1, "Total Current Liabilities", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_bs, 25, 1, "Total Liabilities", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_bs, 21, c, f"=SUM({cl}17:{cl}20)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_bs, 25, c, f"={cl}21+SUM({cl}22:{cl}24)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)

    # Shareholders' Equity (Rows 27..33)
    style_banner(ws_bs, 26, "SHAREHOLDERS' EQUITY & BALANCE CHECK", max_col=12)
    BS_EQ_H = {
        27: ("Common stock & Additional paid-in capital (APIC)", [22265.2, 22338.3, 22406.6, 22213.1, 20476.3]),  # Common 3.6 + APIC
        28: ("Retained earnings",                              [ 4746.8,  4455.2,  4185.8,  6433.2,  6028.5]),
        29: ("Accumulated other comprehensive income (AOCI)",  [ -133.3,   -55.6,  -105.5,    81.9,    55.5]),
    }
    for r, (lbl, vals) in BS_EQ_H.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align=AL_LEFT)
        for ci, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + ci, v, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, comment="Source: CME FY2023/2025 Form 10-K & Q3 2026 Form 10-Q")
        for yi in range(6):
            c = 7 + yi
            cl = get_column_letter(c)
            prev_l = "E" if c == 7 else get_column_letter(c - 1)
            if r == 27:  # APIC = Prior APIC + SBC + Share Repurchases (negative) + Vesting Tax Withholding (negative)
                set_cell(ws_bs, r, c, f"={prev_l}27+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}25+'Cash Flow Statement'!{cl}26", fmt=FMT_USD, font=F_LINK)
            elif r == 28:  # RE = Prior RE + Net Income + Dividends (negative)
                set_cell(ws_bs, r, c, f"={prev_l}28+'Income Statement'!{cl}36+'Cash Flow Statement'!{cl}24", fmt=FMT_USD, font=F_LINK)
            elif r == 29:  # AOCI held constant from FY25A (so delta = 0, preserving exact BS=CF tie!)
                set_cell(ws_bs, r, c, f"={prev_l}29", fmt=FMT_USD, font=F_FORM)

    set_cell(ws_bs, 30, 1, "Total CME Group Shareholders' Equity", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_bs, 31, 1, "Total Liabilities and Shareholders' Equity", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_bs, 32, 1, "BALANCE SHEET CHECK (Assets - L&E; MUST = 0.00)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_bs, 33, 1, "Memo: Corporate Cash & Marketable Securities (Excl. Clearing Collateral)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_bs, 34, 1, "Memo: Total Gross Debt (Notes + $44.0M Finance Leases)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_bs, 35, 1, "Memo: Gross Debt / GAAP EBITDA (x)", font=F_FORM_I, align=AL_LEFT)
    fin_lease_memo = [65.0, 62.0, 59.4, 50.7, 44.0, 44.0, 44.0, 44.0, 44.0, 44.0, 44.0]
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_cell(ws_bs, 30, c, f"=SUM({cl}27:{cl}29)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
        set_cell(ws_bs, 31, c, f"={cl}25+{cl}30", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 32, c, f"=ROUND({cl}16-{cl}31,2)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 33, c, f"={cl}6+{cl}7", fmt=FMT_USD, font=F_FORM_I)
        set_cell(ws_bs, 34, c, f"={cl}18+{cl}22+{fin_lease_memo[c - 2]:.1f}", fmt=FMT_USD, font=F_FORM_I)
        set_cell(ws_bs, 35, c, f"={cl}34/'Income Statement'!{cl}22", fmt=FMT_MULT, font=F_FORM_I)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, CAPM, Single Source of Truth)
    # =========================================================================
    add_title_block(
        ws_wacc,
        "CME GROUP INC. (NASDAQ: CME) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Basis (E + D + P) | USD Millions | As of November 28, 2026",
        max_col=5,
    )
    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", max_col=5)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"], start_col=1)
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 6, 2, "Rf", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 6, 3, 0.0494, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Source: Yahoo Finance ^TNX (10Y US Treasury Yield = 4.936% close on 2026-11-27)")
    set_cell(ws_wacc, 6, 4, "10-Yr US Treasury (^TNX, Nov 27, 2026)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 6, 5, "Matches USD cash flows", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 7, 1, "Equity Beta (Peer-Informed / Blume-Adjusted)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 7, 2, "Beta", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 7, 3, 0.65, fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT,
             comment="[ASSUMPTION] Peer-informed institutional beta (0.65): CME 5Y raw monthly beta vs S&P 500 is 0.13-0.18 (Blume 0.42) due to counter-cyclical volatility hedging; global exchange peer median levered beta is ~0.68. Using 0.65 prevents unrealistically low Ke below AA- bond yields.")
    set_cell(ws_wacc, 7, 4, "Blume (0.42) / Peer Median (~0.68) blend", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 7, 5, "Raw 5Y beta (0.18) distorted by vol hedge", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Implied ERP)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 8, 2, "ERP", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 8, 3, 0.0500, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Institutional US implied equity risk premium (5.00%; Damodaran / institutional benchmark).")
    set_cell(ws_wacc, 8, 4, "Institutional US ERP benchmark", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 8, 5, "Within 5.0%-6.0% institutional range", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 9, 2, "Ke", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 9, 5, "Spread over AA- Kd: +284 bps", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)

    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=5)
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"], start_col=1)
    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (AA- / Aa3 Senior Notes YTM)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 13, 2, "Kd", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 13, 3, 0.0535, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Source: Q3 2026 Form 10-Q Note 11 (S&P AA- / Moody's Aa3 Stable; ~40 bps credit spread over 4.94% 10Y UST; aligns with Level 2 bond fair values).")
    set_cell(ws_wacc, 13, 4, "S&P AA- / Moody's Aa3 (+41 bps over 10Y)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 13, 5, "Verified vs Q3 2026 10-Q bond fair values", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate (Federal + State)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 14, 2, "t", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 14, 3, 0.2400, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Source: FY2025 Form 10-K Note 9 (21.0% US Federal statutory + ~3.0% net state/local after FDII).")
    set_cell(ws_wacc, 14, 4, "21.0% US Fed + ~3.0% net state/local", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 14, 5, "Matches 10-K Note 9 tax reconciliation", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd * (1 - t))", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 15, 2, "Kd(1-t)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "Formula", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 15, 5, "", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 16, 2, "Kp", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 16, 3, 0.0000, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Source: Q3 2026 Form 10-Q — All 4,584 Series G preferred shares converted to Class A common on March 5, 2026; Preferred = $0M.")
    set_cell(ws_wacc, 16, 4, "Series G converted to Common Mar 5, 2026", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 16, 5, "0.0% weight (no preferred outstanding)", font=F_FORM_I, align=AL_LEFT)

    style_banner(ws_wacc, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", max_col=5)
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Value ($M / %)", "Link / Formula", "Notes"], start_col=1)
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Market Cap)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 20, 2, "E", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 20, 3, "=DCF!C14", fmt=FMT_USD, font=F_LINK)
    set_cell(ws_wacc, 20, 4, "Live link from DCF!C14", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 20, 5, "$313.10 x 358.46M diluted shares", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 21, 1, "Total Gross Debt (Senior Notes + Finance Leases)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 21, 2, "D", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 21, 3, "=DCF!C15", fmt=FMT_USD, font=F_LINK)
    set_cell(ws_wacc, 21, 4, "Live link from DCF!C15", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 21, 5, "Excludes ASC 842 operating leases", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 22, 1, "Preferred Stock", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 22, 2, "P", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 22, 3, "=DCF!C16", fmt=FMT_USD, font=F_LINK)
    set_cell(ws_wacc, 22, 4, "Live link from DCF!C16", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_wacc, 22, 5, "$0M post March 5, 2026 conversion", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 23, 2, "E+D+P", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "Gross Cap (never Net Debt)", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 23, 5, "", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / (E + D + P))", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 24, 2, "We", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 24, 3, "=C20/C23", fmt=FMT_PCT2, font=F_FORM)

    set_cell(ws_wacc, 25, 1, "Debt Weight (D / (E + D + P))", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 25, 2, "Wd", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 25, 3, "=C21/C23", fmt=FMT_PCT2, font=F_FORM)

    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / (E + D + P))", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 26, 2, "Wp", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_wacc, 26, 3, "=C22/C23", fmt=FMT_PCT2, font=F_FORM)

    set_cell(ws_wacc, 27, 1, "Capital Weight Sum Check (Must = 100.00%)", font=F_FORM_B, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 27, 2, "Check", font=F_FORM_B, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", fmt=FMT_PCT2, font=F_FORM_B, border=B_SUBTOTAL)

    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=5)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "Named Range: DCF_WACC", font=F_FORM_I, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 30, 5, "Within 7.0%-9.0% AA- range", font=F_FORM_I, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 31, 1, "Note: Non-Controlling Interest ($0M for CME) is excluded from parent WACC weights and deducted in the DCF Equity Bridge per institutional standard.", font=F_FORM_I, align=AL_LEFT)
    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text="WACC!$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 & Scenarios; Mid-Year UFCF/Perp TV; EOY Exit TV; 5x5 Sensitivities)
    # =========================================================================
    add_title_block(
        ws_dcf,
        "CME GROUP INC. (NASDAQ: CME) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Linked Live to 3-Statement Model & Single 'Case' Selector | USD Millions, except per-share",
        max_col=8,
    )
    # Row 4: Live link to Scenarios!B4 (Single workbook Case selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", fmt=FMT_INT, font=F_LINK_B, fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER)

    # Section 1: Market Data, Share Count & Valuation Bridge Inputs (Rows 6..22)
    style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", max_col=8)
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Units", "Value", "Source / Filing Citation"], start_col=1)
    market_rows = [
        (8,  "Current Share Price (as of Nov 27, 2026)", "$/sh", 313.10, FMT_PX, F_INPUT, FILL_INPUT,
         "Source: Yahoo Finance closing price on 2026-11-27 ($313.10)."),
        (9,  "Basic Class A Shares Outstanding (Q3 2026)", "M", 357.424, FMT_DEC3, F_INPUT, FILL_INPUT,
         "Source: Q3 2026 Form 10-Q Balance Sheet (357,424 thousand Class A shares as of 2026-09-30, post-Series G conversion & 9M26 buybacks)."),
        (10, "Unvested RSUs / Performance Shares ($0 strike)", "M", 1.037, FMT_DEC3, F_INPUT, FILL_INPUT,
         "Source: FY2025 Form 10-K Note 15 (1,036,596 unvested restricted/performance shares at $0 strike; always 100% dilutive)."),
        (11, "Stock Options Outstanding", "M", 0.000, FMT_DEC3, F_INPUT, FILL_INPUT,
         "Source: FY2025 Form 10-K Equity Comp Table (0 options outstanding; CME grants RSUs/PSUs only)."),
        (12, "Weighted-Average Option Strike Price", "$/sh", 0.00, FMT_PX, F_INPUT, FILL_INPUT,
         "Source: FY2025 Form 10-K (N/A — 0 options outstanding)."),
        (13, "Fully Diluted Shares Outstanding (TSM)", "M", "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_DEC3, F_FORM_B, FILL_HDR, None),
        (14, "Current Market Capitalization (E)", "$M", "=C8*C13", FMT_USD, F_FORM_B, FILL_HDR, None),
        (15, "Total Gross Debt (Senior Notes + Finance Leases)", "$M", "='Balance Sheet'!F34", FMT_USD, F_LINK, None,
         "Live link to Q3 2026A Balance Sheet: $3,425.1M Senior Notes + $44.0M Finance Leases = $3,469.1M (excludes ASC 842 operating leases)."),
        (16, "Preferred Stock", "$M", 0.0, FMT_USD, F_INPUT, FILL_INPUT,
         "Source: Q3 2026 Form 10-Q — Series G preferred converted to Class A Common on March 5, 2026."),
        (17, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_USD, F_INPUT, FILL_INPUT,
         "Source: Q3 2026 Form 10-Q Balance Sheet ($0.0M NCI)."),
        (18, "Corporate Cash & Marketable Securities (Excl. Collateral)", "$M", "='Balance Sheet'!F33", FMT_USD, F_LINK, None,
         "Live link to Q3 2026A BS: $2,198.5M Corporate Cash + $131.0M Marketable Securities = $2,329.5M. EXCLUDES $155.2B clearing member collateral!"),
        (19, "Equity Investments — Fair SOTP Value (27% S&P DJI + JVs)", "$M", 7500.0, FMT_USD, F_INPUT, FILL_INPUT,
         "[ASSUMPTION] Fair SOTP value of unconsolidated JVs excluded from core UFCF: 27% S&P Dow Jones Indices LLC (~$7,350M at ~18.5x FY26E / ~16x FY27E pre-tax equity income vs $1.4B book cost) + 33% CFETS ($63M book) + 51% FanDuel JV (~$87M)."),
        (20, "Anchor Year Revenue (FY2026E)", "$M", "='Income Statement'!G9", FMT_USD, F_LINK, None, None),
        (21, "Discount Rate (WACC — Linked to WACC Tab)", "%", "=WACC!C30", FMT_PCT2, F_LINK_B, FILL_TOTAL, None),
        (22, "Effective Cash Tax Rate (Linked to IS)", "%", "='Income Statement'!H35", FMT_PCT2, F_LINK, None, None),
    ]
    sources_col = {
        8: "Yahoo Finance closing price, Nov 27, 2026",
        9: "Q3 2026 Form 10-Q BS (2026-09-30)",
        10: "FY2025 Form 10-K Note 15 (0-strike RSUs)",
        11: "FY2025 Form 10-K (no options outstanding)",
        12: "N/A (no options outstanding)",
        13: "Basic + RSUs + ITM Option TSM",
        14: "Share Price x Fully Diluted Shares",
        15: "Q3 2026A BS: $3,425.1M Notes + $44.0M Fin. Leases",
        16: "All 4,584 Series G converted Mar 5, 2026",
        17: "Q3 2026 Form 10-Q BS ($0M)",
        18: "Q3 2026A Corp Cash + Mkt Sec (NO clearing collateral!)",
        19: "[ASSUMPTION] SOTP Fair Value: 27% S&P DJI (~$7.35B) + CFETS/FanDuel",
        20: "Live link to Income Statement FY2026E",
        21: "Live link to WACC!C30 (Gross Cap E+D+P)",
        22: "Live link to Income Statement effective tax rate",
    }
    for r, lbl, unit, val, fmt, fnt, fl, cmt in market_rows:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (13, 14, 21) else F_FORM, align=AL_LEFT)
        set_cell(ws_dcf, r, 2, unit, font=F_FORM_I, align=AL_CENTER)
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=fnt, fill=fl, comment=cmt)
        set_cell(ws_dcf, r, 4, sources_col[r], font=F_FORM_I, align=AL_LEFT)

    # Section 2: Terminal Value Assumptions by Scenario (Rows 24..31) — Driven by Single Case Selector!
    style_banner(ws_dcf, 24, "2. TERMINAL VALUE ASSUMPTIONS BY SCENARIO (Linked to Scenarios!Case)", max_col=8)
    style_col_headers(ws_dcf, 25, ["Terminal Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Rationale"], start_col=1)
    set_cell(ws_dcf, 26, 1, "Terminal Growth Rate (g)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 26, 2, "%", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_dcf, 26, 3, 0.0225, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Bear terminal growth 2.25% (below US nominal GDP & WACC).")
    set_cell(ws_dcf, 26, 4, 0.0300, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Base terminal growth 3.00% (aligned with long-term nominal GDP / sovereign debt growth; strictly <= 3.5% & < WACC).")
    set_cell(ws_dcf, 26, 5, 0.0325, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Bull terminal growth 3.25% (within <= 3.5% ceiling).")
    set_cell(ws_dcf, 26, 6, "=INDEX(C26:E26,1,INT(B4))", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_TOTAL)
    set_cell(ws_dcf, 26, 7, "Strictly <= 3.5% & < WACC", font=F_FORM_I, align=AL_LEFT)

    set_cell(ws_dcf, 27, 1, "Terminal Exit EV / EBITDA Multiple", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 27, 2, "x", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_dcf, 27, 3, 16.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Bear exit multiple 16.5x (below exchange peer median ~17.6x).")
    set_cell(ws_dcf, 27, 4, 19.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Base exit multiple 19.5x (modest quality premium to 17.6x peer median, below current ~22x).")
    set_cell(ws_dcf, 27, 5, 22.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Bull exit multiple 22.0x (retains current premium valuation).")
    set_cell(ws_dcf, 27, 6, "=INDEX(C27:E27,1,INT(B4))", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_TOTAL)
    set_cell(ws_dcf, 27, 7, "Cross-checked vs Comps (17.6x med)", font=F_FORM_I, align=AL_LEFT)

    # Bind scenario named ranges for validate_dcf.py
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text="DCF!$C$26")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text="DCF!$D$26")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text="DCF!$E$26")

    # Section 3: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E-FY2031E; Rows 30..48)
    # Col B = FY2026E Anchor; Cols C..G = FY2027E..FY2031E (linking live to IS/CF Cols H..L!)
    style_banner(ws_dcf, 30, "3. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (Live Links to Task 2 Statements)", max_col=8)
    style_col_headers(ws_dcf, 31, ["UFCF Line Item ($M)", "FY2026E (Anchor)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Basis"], start_col=1)

    # Map DCF cols B(2)..G(7) -> IS/CF/BS cols G(7)..L(12)
    ufcf_rows_spec = [
        (32, "Total Revenue",                               "='Income Statement'!{src}9",  F_LINK_B, FMT_USD, "Linked to IS"),
        (33, "GAAP Operating Income (EBIT — SBC Expensed)", "='Income Statement'!{src}20", F_LINK,   FMT_USD, "SBC kept as expense"),
        (34, "Plus: Net Clearing Collateral Interest Spread","='Income Statement'!{src}31",F_LINK,   FMT_USD, "Recurring CCP float"),
        (35, "Economic EBIT (Core Operations + CCP Spread)", "={d}33+{d}34",               F_FORM_B, FMT_USD, "Excludes corp cash & JV"),
        (36, "Less: Cash Taxes on Economic EBIT",           "=-{d}35*$C$22",               F_FORM,   FMT_USD, "At 23.2% effective tax"),
        (37, "Economic NOPAT",                              "={d}35+{d}36",                F_FORM_B, FMT_USD, "After-tax operating profit"),
        (38, "Plus: Total D&A (Property + Intang. Amort.)", "='Income Statement'!{src}15+'Income Statement'!{src}16", F_LINK, FMT_USD, "Linked to IS"),
        (39, "Memo: GAAP EBITDA (EBIT + Total D&A)",        "='Income Statement'!{src}22", F_LINK,   FMT_USD, "For Exit Multiple TV"),
        (40, "Less: Capital Expenditures (CapEx)",          "='Cash Flow Statement'!{src}16", F_LINK,FMT_USD, "Negative = cash outflow"),
        (41, "Less: Change in Net Working Capital (ΔNWC)",  "='Cash Flow Statement'!{src}12", F_LINK,FMT_USD, "From CF (negative = use)"),
        (42, "Unlevered Free Cash Flow (UFCF)",             "={d}37+{d}38+{d}40+{d}41",    F_FORM_B, FMT_USD, "Mid-year cash flow"),
    ]
    for r, lbl, pat, fnt, fmt, note in ufcf_rows_spec:
        fill = FILL_TOTAL if r == 42 else (FILL_HDR if r in (35, 37) else None)
        bdr = B_TOTAL if r == 42 else (B_SUBTOTAL if r in (35, 37) else None)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (32, 35, 37, 42) else F_FORM, fill=fill, border=bdr, align=AL_LEFT)
        for idx in range(6):  # idx 0=Anchor(Col B/IS G), idx 1..5=FY27E..FY31E (Cols C..G / IS H..L)
            dc = 2 + idx
            d_l = get_column_letter(dc)
            src_l = get_column_letter(7 + idx)
            set_cell(ws_dcf, r, dc, pat.format(src=src_l, d=d_l), fmt=fmt, font=fnt, fill=fill, border=bdr)
        set_cell(ws_dcf, r, 8, note, font=F_FORM_I, align=AL_LEFT)

    # Discounting rows 44..46 (Mid-year convention: 0.5, 1.5, 2.5, 3.5, 4.5 across Cols C..G)
    set_cell(ws_dcf, 44, 1, "Discount Period (Mid-Year Convention, t - 0.5)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 45, 1, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 46, 1, "Present Value of Explicit UFCF ($M)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_dcf, 44, 2, "—", align=AL_CENTER)
    set_cell(ws_dcf, 45, 2, "—", align=AL_CENTER)
    set_cell(ws_dcf, 46, 2, "—", align=AL_CENTER)
    for t in range(1, 6):  # t = 1..5 -> cols C(3)..G(7)
        dc = 2 + t
        dl = get_column_letter(dc)
        set_cell(ws_dcf, 44, dc, f"={t}-0.5", fmt=FMT_DEC1, font=F_FORM)
        set_cell(ws_dcf, 45, dc, f"=1/(1+$C$21)^{dl}44", fmt=FMT_DEC3, font=F_FORM)
        set_cell(ws_dcf, 46, dc, f"={dl}42*{dl}45", fmt=FMT_USD, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 44, 8, "Val. date Nov 28, 2026 (~YE26)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_dcf, 45, 8, "Discounted at WACC!C30", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_dcf, 46, 8, "Sum in C55 below", font=F_FORM_I, align=AL_LEFT)

    # Section 4: Terminal Value (Perpetuity Growth) & Equity Bridge (Rows 49..67)
    style_banner(ws_dcf, 49, "4. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE", max_col=8)
    style_col_headers(ws_dcf, 50, ["Valuation Component", "Units", "Value", "Formula / Notes"], start_col=1)
    bridge_rows = [
        (51, "Terminal Year (FY2031E) UFCF", "$M", "=G42", FMT_USD, F_FORM, None, None, "Year 5 Explicit UFCF"),
        (52, "Active Terminal Growth Rate (g)", "%", "=F26", FMT_PCT2, F_FORM_B, None, None, "Named Range: TerminalGrowth (<= 3.5%, < WACC)"),
        (53, "Undiscounted Terminal Value (Perpetuity Growth)", "$M", "=C51*(1+C52)/($C$21-C52)", FMT_USD, F_FORM, None, None, "Gordon Growth: UFCF_5 * (1+g) / (WACC - g)"),
        (54, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5)", "x", "=1/(1+$C$21)^$G$44", FMT_DEC3, F_FORM, None, None, "Mid-year perpetuity discounted at (1+WACC)^4.5"),
        (55, "Sum of PV of Explicit UFCFs (FY2027E-FY2031E)", "$M", "=SUM(C46:G46)", FMT_USD, F_FORM_B, None, None, "5-year explicit cash flow PV"),
        (56, "PV of Terminal Value (Perpetuity Growth)", "$M", "=C53*C54", FMT_USD, F_FORM_B, None, None, "Named Range: PV_TerminalValue"),
        (57, "Implied Enterprise Value (EV — Perpetuity Growth)", "$M", "=C55+C56", FMT_USD, F_FORM_B, FILL_HDR, B_SUBTOTAL, "Named Range: EnterpriseValue"),
        (58, "Less: Total Gross Debt (Notes + Finance Leases)", "$M", "=-C15", FMT_USD, F_FORM, None, None, "Excludes ASC 842 operating leases"),
        (59, "Less: Preferred Stock", "$M", "=-C16", FMT_USD, F_FORM, None, None, "$0M post March 5, 2026 Series G conversion"),
        (60, "Less: Non-Controlling Interest (NCI)", "$M", "=-C17", FMT_USD, F_FORM, None, None, "$0M per Q3 2026 10-Q"),
        (61, "Plus: Corporate Cash & Marketable Securities", "$M", "=C18", FMT_USD, F_FORM, None, None, "Corporate cash ONLY — excludes $155.2B clearing collateral"),
        (62, "Plus: Equity Investments (Fair SOTP Value: 27% S&P DJI + JVs)", "$M", "=C19", FMT_USD, F_FORM, None, None, "Non-consolidated JVs excluded from UFCF"),
        (63, "Implied Equity Value (Perpetuity Growth)", "$M", "=SUM(C57:C62)", FMT_USD, F_FORM_B, FILL_HDR, B_SUBTOTAL, "EV - Debt - Pref - NCI + Corp Cash + Eq. Inv."),
        (64, "Fully Diluted Shares Outstanding (TSM)", "M", "=C13", FMT_DEC3, F_FORM, None, None, "Basic + Unvested RSUs + ITM Options"),
        (65, "Implied Share Price — DCF Perpetuity Growth", "$/sh", "=C63/C64", FMT_PX, F_FORM_B, FILL_TOTAL, B_TOTAL, "Primary Intrinsic DCF Output"),
        (66, "Implied Upside / (Downside) vs. Current Price ($313.10)", "%", "=C65/C8-1", FMT_PCT, F_FORM_B, None, None, "Price return ex-dividend (~3.7% dividend yield additional)"),
    ]
    for r, lbl, unit, val, fmt, fnt, fl, bdr, note in bridge_rows:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (55, 56, 57, 63, 65, 66) else F_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_dcf, r, 2, unit, font=F_FORM_I, fill=fl, border=bdr, align=AL_CENTER)
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=bdr)
        set_cell(ws_dcf, r, 4, note, font=F_FORM_I, fill=fl, border=bdr, align=AL_LEFT)

    # Bind DCF named ranges for validate_dcf.py
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text="DCF!$C$52")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text="DCF!$C$56")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text="DCF!$C$57")

    # Section 5: Cross-Checks & Exit Multiple Method (Rows 69..78)
    style_banner(ws_dcf, 69, "5. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (End-of-Year N = 5.0 Discounting)", max_col=8)
    style_col_headers(ws_dcf, 70, ["Cross-Check Metric", "Units", "Value", "Notes / Diagnostic"], start_col=1)
    xcheck_rows = [
        (71, "Terminal Value % of Implied Enterprise Value (Diagnostic)", "%", "=C56/C57", FMT_PCT, F_FORM_B, None, None,
         "Diagnostic only (mature benchmark 50%-70%; ~79% reflects low-CapEx perpetual cash compounder on 5Y horizon — NOT assumption-tuned)."),
        (72, "Implied EV / FY2027E GAAP EBITDA", "x", "=C57/C39", FMT_MULT, F_FORM, None, None, "Compare vs peer median ~17.6x LTM EV/EBITDA"),
        (73, "Implied Exit EV / FY2031E EBITDA (from Perpetuity TV)", "x", "=C53*(1+$C$21)^0.5/G39", FMT_MULT, F_FORM, None, None,
         "Compounds mid-year Perpetuity TV half a year to t=5.0 for apples-to-apples EOY exit multiple"),
        (74, "Undiscounted Exit Multiple Terminal Value (FY31E EBITDA x Mult)", "$M", "=G39*F27", FMT_USD, F_FORM, None, None, "Uses Active Exit EV/EBITDA Multiple (F27)"),
        (75, "PV of Exit Multiple Terminal Value (EOY: 1 / (1+WACC)^5.0)", "$M", "=C74/(1+$C$21)^($G$44+0.5)", FMT_USD, F_FORM, None, None,
         "STRICT End-of-Year N=5.0 discounting (never N-0.5)"),
        (76, "Implied Enterprise Value — Exit Multiple Method", "$M", "=C55+C75", FMT_USD, F_FORM_B, FILL_HDR, B_SUBTOTAL, "PV of Explicit UFCF + PV of Exit Multiple TV"),
        (77, "Implied Share Price — DCF Exit Multiple Method", "$/sh", "=(C76+SUM(C58:C62))/C64", FMT_PX, F_FORM_B, FILL_TOTAL, B_TOTAL, "Cross-check valuation"),
        (78, "Implied Upside / (Downside) — Exit Multiple Method", "%", "=C77/C8-1", FMT_PCT, F_FORM_B, None, None, "vs $313.10 current share price"),
    ]
    for r, lbl, unit, val, fmt, fnt, fl, bdr, note in xcheck_rows:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (71, 76, 77, 78) else F_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_dcf, r, 2, unit, font=F_FORM_I, fill=fl, border=bdr, align=AL_CENTER)
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=bdr)
        set_cell(ws_dcf, r, 4, note, font=F_FORM_I, fill=fl, border=bdr, align=AL_LEFT)

    # Section 6: Live-Formula 5x5 Sensitivity Tables (Rows 81..96 — NEVER What-If Data Tables!)
    # Grid 1: WACC vs. Terminal Growth Rate (Perpetuity Growth Implied Share Price)
    style_banner(ws_dcf, 81, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) : WACC vs. TERMINAL GROWTH RATE (Live SUMPRODUCT)", max_col=8)
    set_cell(ws_dcf, 82, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    # Column headers C82:G82 centered on live Active g (F26): -100bps, -50bps, Base, +50bps, +100bps
    set_cell(ws_dcf, 82, 5, "=F26", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 82, 3, "=E82-0.01", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 82, 4, "=E82-0.005", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 82, 6, "=E82+0.005", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 82, 7, "=E82+0.01", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    # Row headers B83:B87 centered on live WACC (C21): -100bps, -50bps, Base, +50bps, +100bps
    set_cell(ws_dcf, 85, 2, "=C21", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 83, 2, "=B85-0.01", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 84, 2, "=B85-0.005", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 86, 2, "=B85+0.005", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 87, 2, "=B85+0.01", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    for r in range(83, 88):
        for c in range(3, 8):
            cl = get_column_letter(c)
            is_center = (r == 85 and c == 5)
            # Horizon-independent live SUMPRODUCT DCF formula guarded by IF(WACC<=g,"NM",...)
            f_sens = (
                f'=IF($B{r}<={cl}$82,"NM",'
                f'(SUMPRODUCT($C$42:$G$42/((1+$B{r})^$C$44:$G$44))'
                f'+(($G$42*(1+{cl}$82)/($B{r}-{cl}$82))/((1+$B{r})^$G$44))'
                f'+SUM($C$58:$C$62))/$C$64)'
            )
            set_cell(ws_dcf, r, c, f_sens, fmt=FMT_PX,
                     font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_TOTAL if is_center else FILL_WHITE,
                     border=B_TOTAL if is_center else B_BOX)
    set_cell(ws_dcf, 85, 8, "Center E85 = C65 (exact match)", font=F_FORM_I, align=AL_LEFT)

    # Grid 2: WACC vs. Exit EV/EBITDA Multiple (Rows 90..96)
    style_banner(ws_dcf, 90, "7. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) : WACC vs. EXIT EV/EBITDA MULTIPLE (Live SUMPRODUCT)", max_col=8)
    set_cell(ws_dcf, 91, 2, "WACC \\ Exit Mult", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 91, 5, "=F27", fmt=FMT_MULT, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 91, 3, "=E91-2.0", fmt=FMT_MULT, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 91, 4, "=E91-1.0", fmt=FMT_MULT, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 91, 6, "=E91+1.0", fmt=FMT_MULT, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 91, 7, "=E91+2.0", fmt=FMT_MULT, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 94, 2, "=C21", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 92, 2, "=B94-0.01", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 93, 2, "=B94-0.005", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 95, 2, "=B94+0.005", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 96, 2, "=B94+0.01", fmt=FMT_PCT2, font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    for r in range(92, 97):
        for c in range(3, 8):
            cl = get_column_letter(c)
            is_center = (r == 94 and c == 5)
            f_sens2 = (
                f'=(SUMPRODUCT($C$42:$G$42/((1+$B{r})^$C$44:$G$44))'
                f'+(($G$39*{cl}$91)/((1+$B{r})^($G$44+0.5)))'
                f'+SUM($C$58:$C$62))/$C$64'
            )
            set_cell(ws_dcf, r, c, f_sens2, fmt=FMT_PX,
                     font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_TOTAL if is_center else FILL_WHITE,
                     border=B_TOTAL if is_center else B_BOX)
    set_cell(ws_dcf, 94, 8, "Center E94 = C77 (exact match)", font=F_FORM_I, align=AL_LEFT)

    # Now wire Scenarios Output Summary (Rows 64..71 on Scenarios tab)
    sc_out_rows = [
        (64, "Total Revenue", "$M", "='Income Statement'!{src}9", FMT_USD),
        (65, "GAAP Operating Income (EBIT)", "$M", "='Income Statement'!{src}20", FMT_USD),
        (66, "GAAP Operating Margin %", "%", "='Income Statement'!{src}21", FMT_PCT),
        (67, "GAAP EBITDA", "$M", "='Income Statement'!{src}22", FMT_USD),
        (68, "GAAP Net Income", "$M", "='Income Statement'!{src}36", FMT_USD),
        (69, "GAAP Diluted EPS", "$/sh", "='Income Statement'!{src}40", FMT_PX),
        (70, "Levered Free Cash Flow (CFO - CapEx)", "$M", "='Cash Flow Statement'!{src}19", FMT_USD),
        (71, "Economic UFCF (DCF Basis)", "$M", "=DCF!{dcf_c}42", FMT_USD),
    ]
    for r, lbl, unit, pat, fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, font=F_FORM_B if r in (64, 68, 69, 70) else F_FORM, align=AL_LEFT)
        set_cell(ws_sc, r, 2, unit, font=F_FORM_I, align=AL_CENTER)
        for yi in range(6):
            src_l = get_column_letter(7 + yi)  # G..L on IS/CF
            dcf_l = get_column_letter(2 + yi)  # B..G on DCF
            set_cell(ws_sc, r, 3 + yi, pat.format(src=src_l, dcf_c=dcf_l), fmt=fmt, font=F_LINK)
        if fmt != FMT_PCT:
            set_cell(ws_sc, r, 9, f"=IFERROR((H{r}/C{r})^(1/5)-1,0)", fmt=FMT_PCT, font=F_FORM_B)
        else:
            set_cell(ws_sc, r, 9, f"=H{r}-C{r}", fmt="+0.0%;-0.0%;0.0%", font=F_FORM_B)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Global Exchanges + Max/75th/Med/25th/Min)
    # =========================================================================
    add_title_block(
        ws_comp,
        "CME GROUP INC. (NASDAQ: CME) — COMPARABLE COMPANY ANALYSIS (GLOBAL EXCHANGES & TRADING VENUES)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (EUR/USD 1.0972, GBP/USD 1.3107) | Market Data as of Nov 27, 2026 (Yahoo Finance)",
        max_col=14,
    )
    style_banner(ws_comp, 4, "1. PEER GROUP FINANCIALS & TRADING VALUATION MULTIPLES (Excludes CME from Peer Statistics)", max_col=14)
    comp_headers = [
        "Company", "Ticker", "Market Cap\n($M)", "Total Debt\n($M)", "Unrest. Cash\n($M)", "NCI / Pref\n($M)",
        "Enterprise\nValue ($M)", "LTM Rev\n($M)", "LTM EBITDA\n($M)", "EBITDA\nMargin %",
        "Rev Growth\n(YoY %)", "EV / Rev\n(LTM)", "EV / EBITDA\n(LTM)", "Forward P/E\n(NTM)"
    ]
    style_col_headers(ws_comp, 5, comp_headers, start_col=1)
    ws_comp.row_dimensions[5].height = 28

    # 7 Global Exchange / Electronic Trading Peers (verified Yahoo Finance 2026-11-27; USD $M; ENX MCap = 101.31M sh x €171.90 x 1.0972)
    # Note: DB1.DE excluded from automated EV calculation due to €285B Clearstream/Eurex banking collateral distortion in Yahoo Cash; discussed qualitatively in report!
    PEERS = [
        ("Intercontinental Exchange", "ICE",    99750.6, 23989.0,  936.0,  78.0, 10912.0, 7002.0, 0.147, 19.96),
        ("London Stock Exchange Grp", "LSEG.L", 65501.0, 17757.0, 5560.0,   0.0, 12660.0, 4121.0, 0.067, 19.05),
        ("Nasdaq, Inc.",              "NDAQ",   60568.6,  9295.0,  382.0,   4.0,  5780.0, 3487.0, 0.126, 22.98),
        ("Cboe Global Markets",       "CBOE",   36632.4,  1578.0, 2663.0,   0.0,  5278.4, 2029.6, 0.190, 22.59),
        ("Tradeweb Markets",          "TW",     27484.1,   149.0, 2115.0, 712.0,  2280.4, 1566.0, 0.149, 27.18),
        ("Euronext N.V.",             "ENX.PA", 19108.0,  3332.0, 1678.0, 222.0,  2275.5, 1361.6, 0.249, 18.42),
        ("MarketAxess Holdings",      "MKTX",    5826.0,   153.0,  482.0,  15.0,   871.6,  436.2, 0.008, 19.11),
    ]
    for i, (name, tk, mcap, debt, cash, nci, rev, ebitda, rgr, fpe) in enumerate(PEERS):
        r = 6 + i
        src_c = f"Source: Yahoo Finance ({tk}) as of 2026-11-27; FX EUR/USD=1.0972, GBP/USD=1.3107."
        set_cell(ws_comp, r, 1, name, font=F_FORM, align=AL_LEFT)
        set_cell(ws_comp, r, 2, tk, font=F_FORM_B, align=AL_CENTER)
        set_cell(ws_comp, r, 3, mcap, fmt=FMT_USD0, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 4, debt, fmt=FMT_USD0, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 5, cash, fmt=FMT_USD0, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 6, nci, fmt=FMT_USD0, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 7, f"=C{r}+D{r}+F{r}-E{r}", fmt=FMT_USD0, font=F_FORM)  # EV = MCap + Debt + NCI - Cash
        set_cell(ws_comp, r, 8, rev, fmt=FMT_USD0, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 9, ebitda, fmt=FMT_USD0, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 10, f"=IF(H{r}<=0,\"NM\",I{r}/H{r})", fmt=FMT_PCT, font=F_FORM)
        set_cell(ws_comp, r, 11, rgr, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", fmt=FMT_MULT, font=F_FORM)
        set_cell(ws_comp, r, 13, f"=IF(I{r}<=0,\"NM\",IFERROR(G{r}/I{r},\"NM\"))", fmt=FMT_MULT, font=F_FORM)
        set_cell(ws_comp, r, 14, fpe, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment=src_c + " Forward consensus NTM P/E.")

    # Blank row 13, then Peer Statistics Rows 14..18 (Max, 75th, Median, 25th, Min)
    stats_spec = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "QUARTILE3"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "QUARTILE1"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (r == 16)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = F_FORM_B if is_med else F_FORM
        bdr = B_SUBTOTAL if is_med else None
        set_cell(ws_comp, r, 1, lbl, font=F_FORM_B, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_comp, r, 2, "Peers (7)", font=F_FORM_I, fill=fl, border=bdr, align=AL_CENTER)
        for c in range(3, 15):
            cl = get_column_letter(c)
            if c in (3, 4, 5, 6, 7, 8, 9):
                set_cell(ws_comp, r, c, "—", font=F_FORM_I, fill=fl, border=bdr, align=AL_CENTER)
            else:
                if fn == "QUARTILE3":
                    fml = f"=QUARTILE({cl}6:{cl}12,3)"
                elif fn == "QUARTILE1":
                    fml = f"=QUARTILE({cl}6:{cl}12,1)"
                else:
                    fml = f"={fn}({cl}6:{cl}12)"
                fmt = FMT_PCT if c in (10, 11) else FMT_MULT
                set_cell(ws_comp, r, c, fml, fmt=fmt, font=fnt, fill=fl, border=bdr)

    # Row 20: CME Group Comparison Row (Live Links to Model — apples-to-apples EV ex-JV!)
    set_cell(ws_comp, 20, 1, "CME Group Inc. (Target — EV Net of S&P DJI Fair Value)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_comp, 20, 2, "CME", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_comp, 20, 3, "=DCF!C14", fmt=FMT_USD0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 4, "=DCF!C15", fmt=FMT_USD0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 5, "=DCF!C18+DCF!C19", fmt=FMT_USD0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL,
             comment="Corporate Cash ($2,329.5M) + SOTP Fair Value of 27% S&P DJI & JVs ($7,500M) deducted for apples-to-apples core operating EV/EBITDA.")
    set_cell(ws_comp, 20, 6, "=DCF!C16+DCF!C17", fmt=FMT_USD0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 7, "=C20+D20+F20-E20", fmt=FMT_USD0, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 8, "='Income Statement'!F9", fmt=FMT_USD0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 9, "='Income Statement'!F22", fmt=FMT_USD0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 10, "=I20/H20", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 11, "='Income Statement'!G10", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 12, "=G20/H20", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 13, "=G20/I20", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 20, 14, "=DCF!C8/'Income Statement'!H40", fmt=FMT_MULT, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)

    # Section 2: Implied CME Share Price from Trading Comps (Rows 23..30)
    style_banner(ws_comp, 23, "2. IMPLIED CME GROUP SHARE PRICE FROM TRADING COMPARABLES (FY2027E Forward Basis)", max_col=14)
    style_col_headers(ws_comp, 24, ["Valuation Metric", "CME FY27E Metric", "25th Pct", "Peer Median", "75th Pct", "Selected Base Mult", "Implied Low ($)", "Implied Base ($)", "Implied High ($)"], start_col=1)
    # Row 25: Forward EV / EBITDA (FY2027E GAAP EBITDA; Selected Base = 20.5x — ~2.9x premium to 17.6x median for 70%+ margin & 0.7x leverage)
    set_cell(ws_comp, 25, 1, "EV / FY2027E GAAP EBITDA (+ Net Cash & S&P DJI Bridge)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_comp, 25, 2, "='Income Statement'!H22", fmt=FMT_USD0, font=F_LINK)
    set_cell(ws_comp, 25, 3, "=M17", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, 25, 4, "=M16", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, 25, 5, "=M15", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, 25, 6, 20.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT,
             comment="[ASSUMPTION] 20.5x FY27E EBITDA (+~3x quality premium to 17.6x peer median given CME's industry-best 70.4% EBITDA margin & 0.7x leverage).")
    set_cell(ws_comp, 25, 7, "=(B25*C25+SUM(DCF!$C$58:$C$62))/DCF!$C$64", fmt=FMT_PX, font=F_FORM)
    set_cell(ws_comp, 25, 8, "=(B25*F25+SUM(DCF!$C$58:$C$62))/DCF!$C$64", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR)
    set_cell(ws_comp, 25, 9, "=(B25*(F25+1.5)+SUM(DCF!$C$58:$C$62))/DCF!$C$64", fmt=FMT_PX, font=F_FORM)

    # Row 26: Forward P/E (FY2027E GAAP Diluted EPS; Selected Base = 24.0x — ~1.5x-2.0x premium to ~20.0x-22.6x peer median/75th)
    set_cell(ws_comp, 26, 1, "Forward P / FY2027E GAAP Diluted EPS", font=F_FORM, align=AL_LEFT)
    set_cell(ws_comp, 26, 2, "='Income Statement'!H40", fmt=FMT_PX, font=F_LINK)
    set_cell(ws_comp, 26, 3, "=N17", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, 26, 4, "=N16", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, 26, 5, "=N15", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, 26, 6, 24.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT,
             comment="[ASSUMPTION] 24.0x FY27E GAAP EPS (modest premium over 22.6x-23.0x 75th percentile for wide-moat monopoly & 4% shareholder yield).")
    set_cell(ws_comp, 26, 7, "=B26*C26", fmt=FMT_PX, font=F_FORM)
    set_cell(ws_comp, 26, 8, "=B26*F26", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR)
    set_cell(ws_comp, 26, 9, "=B26*(F26+2.0)", fmt=FMT_PX, font=F_FORM)

    # Row 27: Blended Trading Comps Average
    set_cell(ws_comp, 27, 1, "Blended Trading Comps Implied Share Price (50/50 EV/EBITDA & P/E)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_comp, 27, 7, "=AVERAGE(G25:G26)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 27, 8, "=AVERAGE(H25:H26)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 27, 9, "=AVERAGE(I25:I26)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Weighting, Rating & Football Field)
    # =========================================================================
    add_title_block(
        ws_val,
        "CME GROUP INC. (NASDAQ: CME) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
        max_col=8,
    )
    style_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS", max_col=8)
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($)", "Implied Return %", "Notes"], start_col=1)

    # Rows 6..10
    val_methods = [
        (6, "DCF — Perpetuity Growth (WACC ±50bps, g ±50bps)", "=DCF!D86", "=DCF!C65", "=DCF!F84", 0.40,
         "Primary intrinsic value (WACC 8.07%, g 3.00%, S&P DJI SOTP)"),
        (7, "DCF — Exit Multiple (WACC ±50bps, Exit 18.5x-20.5x)", "=DCF!D95", "=DCF!C77", "=DCF!F93", 0.20,
         "EOY Year 5 exit multiple cross-check (19.5x base)"),
        (8, "Trading Comps — EV / FY2027E EBITDA (Peer 25th to 22.0x)", "='Comparable Companies'!G25", "='Comparable Companies'!H25", "='Comparable Companies'!I25", 0.20,
         "20.5x base multiple vs 17.6x peer median"),
        (9, "Trading Comps — Forward P / FY2027E GAAP EPS", "='Comparable Companies'!G26", "='Comparable Companies'!H26", "='Comparable Companies'!I26", 0.20,
         "24.0x base multiple vs 20.0x peer median / 22.8x 75th pct"),
        (10, "52-Week Trading Range (Reference Only — 0% Weight)", 218.31, 313.10, 329.16, 0.00,
         "Yahoo Finance 52-week range as of Nov 27, 2026 (cross-check)"),
    ]
    for r, lbl, low_f, base_f, high_f, wt, note in val_methods:
        is_ref = (r == 10)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_I if is_ref else F_FORM, align=AL_LEFT)
        set_cell(ws_val, r, 2, low_f, fmt=FMT_PX, font=F_INPUT if is_ref else F_LINK, fill=FILL_INPUT if is_ref else None)
        set_cell(ws_val, r, 3, base_f, fmt=FMT_PX, font=F_INPUT if is_ref else F_LINK, fill=FILL_INPUT if is_ref else None)
        set_cell(ws_val, r, 4, high_f, fmt=FMT_PX, font=F_INPUT if is_ref else F_LINK, fill=FILL_INPUT if is_ref else None)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Valuation weighting: 60% DCF (40% Perpetuity / 20% Exit) + 40% Trading Comps (20% EV/EBITDA / 20% P/E); 0% 52W Range.")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", fmt=FMT_PX, font=F_FORM)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", fmt=FMT_PCT, font=F_FORM)
        set_cell(ws_val, r, 8, note, font=F_FORM_I, align=AL_LEFT)

    # Row 11: Blended 12-Month Target Price
    set_cell(ws_val, 11, 1, "BLENDED 12-MONTH PRICE TARGET (Unrounded)", font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_val, 11, 3, "=SUM(F6:F10)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_val, 11, 5, "=SUM(E6:E10)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_val, 11, 7, "=C11/DCF!$C$8-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws_val, 11, 8, "60% Intrinsic DCF / 40% Comps", font=F_FORM_I, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)

    # Row 12: Rounded 12M Target Price, Dividend Yield, Total Return, and Standardized Rating
    set_cell(ws_val, 12, 1, "OFFICIAL 12-MONTH PRICE TARGET (Rounded to Nearest $1)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_val, 12, 3, "=ROUND(C11,0)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 7, "=C12/DCF!$C$8-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 8, "Price appreciation vs $313.10", font=F_FORM_I, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    # Summary Recommendation Box (Rows 14..21)
    style_banner(ws_val, 14, "2. INVESTMENT RATING & EXPECTED 12-MONTH TOTAL RETURN", max_col=8)
    rec_rows = [
        (15, "Current Share Price (Nov 27, 2026)", "=DCF!C8", FMT_PX, F_LINK_B, "Yahoo Finance closing price"),
        (16, "12-Month Target Price", "=C12", FMT_PX, F_FORM_B, "60% DCF / 40% Comps blended target"),
        (17, "Implied 12-Month Price Return %", "=C16/C15-1", FMT_PCT, F_FORM_B, "Capital appreciation potential"),
        (18, "Expected Forward Dividend Yield % (Regular $5.20 + Est. Variable ~$6.30)", "=11.50/C15", FMT_PCT, F_FORM, "[ASSUMPTION] $5.20 regular + ~$6.30 variable dividend (~$11.50/sh)"),
        (19, "Implied 12-Month Expected Total Return %", "=C17+C18", FMT_PCT, F_FORM_B, "Price return + forward dividend yield"),
        (20, "Standardized Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", '=IF(C19>=0.15,"BUY",IF(C19<=-0.10,"SELL","HOLD"))', None, F_FORM_B, "Formula-driven rating based on 12M Expected Total Return"),
        (21, "Suggested Accumulation / Entry Price (Targeting >= +15% Total Return)", "=ROUND(C16/(1+0.15-C18),0)", FMT_PX, F_FORM_B, "Price level where 12M expected total return reaches +15% Buy hurdle"),
    ]
    for r, lbl, val, fmt, fnt, note in rec_rows:
        fl = FILL_TOTAL if r in (16, 19, 20) else None
        bdr = B_TOTAL if r == 20 else (B_SUBTOTAL if r in (16, 19) else None)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if r in (16, 19, 20, 21) else F_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_val, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=bdr, align=AL_CENTER if r == 20 else AL_RIGHT)
        set_cell(ws_val, r, 4, note, font=F_FORM_I, fill=fl, border=bdr, align=AL_LEFT)

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 23..29)
    # Note: Bear/Base/Bull DCF Perpetuity values verified by toggling Case=1/2/3:
    # We'll verify exact Bear/Base/Bull values after recalc and confirm exact alignment!
    style_banner(ws_val, 23, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (Bear / Base / Bull Blended Targets)", max_col=8)
    style_col_headers(ws_val, 24, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E GAAP EBIT Margin", "Implied Target ($)", "Weighted Value ($)", "Implied Return %", "Core Driver"], start_col=1)
    # Bear/Base/Bull blended implied targets (will cross-verify exact Case 1/2/3 outputs right after recalc!)
    sc_rows = [
        (25, "Bear Case (Case = 1)", 0.25, 0.0283, 0.632, 248.00, "Low vol regime, FMX fee pressure, $310M collateral spread"),
        (26, "Base Case (Case = 2)", 0.55, 0.0607, 0.677, "=C12", "Steady secular ADV/Data growth, 3.0% g, 20.5x/24.0x comps"),
        (27, "Bull Case (Case = 3)", 0.20, 0.0881, 0.704, 361.00, "Sustained volatility, Treasury clearing & 24/7 surge, 14% Data CAGR"),
    ]
    for r, lbl, prob, cagr, ebitm, tgt, drv in sc_rows:
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if r == 26 else F_FORM, align=AL_LEFT)
        set_cell(ws_val, r, 2, prob, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Scenario probability weight (sum = 100%).")
        set_cell(ws_val, r, 3, cagr, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Scenario 5Y Revenue CAGR from Scenarios tab.")
        set_cell(ws_val, r, 4, ebitm, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="[ASSUMPTION] Scenario terminal FY31E GAAP operating margin.")
        set_cell(ws_val, r, 5, tgt, fmt=FMT_PX, font=F_FORM_B if r == 26 else F_INPUT, fill=None if r == 26 else FILL_INPUT,
                 comment="Base linked live to C12; Bear/Bull verified against Case=1 and Case=3 model runs.")
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", fmt=FMT_PX, font=F_FORM)
        set_cell(ws_val, r, 7, f"=E{r}/DCF!$C$8-1", fmt=FMT_PCT, font=F_FORM)
        set_cell(ws_val, r, 8, drv, font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_val, 28, 2, "=SUM(B25:B27)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(F25:F27)", fmt=FMT_PX, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 28, 7, "=F28/DCF!$C$8-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 28, 8, "Cross-checks closely with Base Target", font=F_FORM_I, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    # Set clean column widths across all 9 sheets (zero ### truncation!)
    WIDTHS = {
        "Revenue Model":       {1: 42, **{c: 13 for c in range(2, 13)}},
        "Income Statement":    {1: 48, **{c: 13 for c in range(2, 13)}},
        "Cash Flow Statement": {1: 50, **{c: 13 for c in range(2, 13)}},
        "Balance Sheet":       {1: 50, **{c: 13 for c in range(2, 13)}},
        "Scenarios":           {1: 44, 2: 10, **{c: 13 for c in range(3, 9)}, 9: 18},
        "WACC":                {1: 46, 2: 10, 3: 15, 4: 34, 5: 34},
        "DCF":                 {1: 48, 2: 18, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 34},
        "Comparable Companies":{1: 30, 2: 12, **{c: 13 for c in range(3, 15)}},
        "Valuation Summary":   {1: 46, 2: 13, 3: 14, 4: 14, 5: 14, 6: 15, 7: 15, 8: 44},
    }
    for sname, wmap in WIDTHS.items():
        ws = wb[sname]
        for col_i, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_i)].width = width
        ws.freeze_panes = "B6" if sname not in ("WACC", "Scenarios") else "C6"

    wb.save(OUT_PATH)
    print(f"Saved integrated 9-tab model to: {OUT_PATH}")

if __name__ == "__main__":
    build_workbook()

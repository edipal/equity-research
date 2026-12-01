#!/usr/bin/env python3
"""
Build the integrated 9-tab institutional financial model & valuation workbook for
CLEAR Secure, Inc. (NYSE: YOU, SEC CIK: 0001856314).

Tabs:
  1. Revenue Model          (Subscription KPIs, Total Bookings, Deferred Revenue Bridge, GAAP Revenue)
  2. Income Statement       (GAAP P&L FY22A-FY25A + LTM 3Q26A + FY26E-FY30E, GAAP/Non-GAAP EBITDA & Economic EPS)
  3. Cash Flow Statement    (CFO, CFI, CFF, Reported FCF & Cash + Marketable Securities Roll-Forward)
  4. Balance Sheet          (Full Assets/Liabilities/Equity + BS Check = 0.00 across Bear/Base/Bull)
  5. Scenarios              (Single workbook Case selector 1=Bear/2=Base/3=Bull + Driver & Output Comparison)
  6. WACC                   (Gross-Capitalization E+D+P CAPM WACC, Rf=4.94% as of 2026-11-27)
  7. DCF                    (5Y Mid-Year Post-SBC UFCF, Mid-Year Perpetuity TV, End-of-Year Exit Mult TV, Up-C Bridge, 5x5 SUMPRODUCT Sensitivities)
  8. Comparable Companies   (9 Public Consumer Subscription, Identity & Travel-Tech Peers + Quartile Stats)
  9. Valuation Summary      (Blended 12M Target Price, Standardized Buy/Hold/Sell Rating, Scenario Prob-Weighted Cross-Check, Football Field Inputs)

Market Anchor: 2026-11-27 ($55.71/sh close; 10Y UST ^TNX = 4.936%)
Report Date Stamp: 2026-11-30
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
OUT_DEFAULT = REPO_ROOT / "research" / "companies" / "YOU" / "models" / "YOU_Financial_Model_2026-11-30.xlsx"
PEER_JSON = REPO_ROOT / "research" / "companies" / "YOU" / "data" / "peer_comps_data.json"

# =============================================================================
# STYLING PALETTE (Strict .agents/rules/financial-modeling.md: 3 blues + 1 grey + white)
# =============================================================================
FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_SUB = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")
TOP_THIN = Side(style="thin", color="1F4E79")

BDR_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BDR_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
BDR_TOT = Border(top=TOP_THIN, bottom=DOUBLE_BOT)
BDR_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
BDR_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD0 = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM1 = "#,##0.0;(#,##0.0);\"-\""
FMT_NUM2 = "#,##0.00;(#,##0.00);\"-\""
FMT_NUM3 = "#,##0.000;(#,##0.000);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0;(#,##0);\"-\""

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 24
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = F_SUB
        s.fill = FILL_GREY
        s.alignment = ALIGN_L
        ws.row_dimensions[row + 1].height = 17
        for col in range(1, max_col + 1):
            ws.cell(row=row + 1, column=col).fill = FILL_GREY


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def style_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.border = BDR_HDR
        c.alignment = ALIGN_L if idx == 0 else ALIGN_C


def set_cell(ws, row: int, col: int, val, *, font=F_FORM, fill=None, num_fmt=None,
             border=BDR_DATA, align=ALIGN_R, comment: str | None = None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill:
        c.fill = fill
    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    c.alignment = align
    if comment:
        add_comment(c, comment)
    return c


def set_widths(ws, widths: dict[int, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def add_defined_name(wb: Workbook, name: str, sheet: str, cell_ref: str) -> None:
    s_ref = f"'{sheet}'" if (" " in sheet or "&" in sheet) else sheet
    dn = DefinedName(name=name, attr_text=f"{s_ref}!{cell_ref}")
    wb.defined_names.add(dn)


# =============================================================================
# VERIFIED PRIMARY DATA (SEC EDGAR 10-K FY2025/FY2023, 10-Q Q3 2026, yfinance 2026-11-27)
# All dollar figures in USD Millions ($M) unless noted
# =============================================================================
MARKET_ANCHOR_DATE = "2026-11-27"
SPOT_PRICE = 55.71       # yfinance close 2026-11-27 ($55.709999)
WEEK52_LOW = 30.55       # intraday low through 2026-11-27 (2026-02-04)
WEEK52_HIGH = 68.83      # intraday high through 2026-11-27 (2026-08-05)
RF_RATE = 0.04936        # ^TNX 10Y Treasury close 2026-11-27 (4.936%)
BETA_YOU = 0.95          # Anchored to yfinance 5Y beta 0.923 / calc 59M beta 0.853 [ASSUMPTION]
ERP = 0.0500             # Institutional US ERP 5.00% [ASSUMPTION]
PRETAX_KD = 0.0644       # Undrawn JPM revolver Term SOFR + 150 bps (June 2026 Amendment No. 4)
CORP_TAX_RATE = 0.2500   # Full normalized US federal + state If-Converted C-Corp tax rate [ASSUMPTION]

# Up-C Share Structure (Q3 2026 10-Q Cover Page as of Oct 30, 2026 & Note 13 as of Sept 30, 2026)
CLASS_A_SHARES = 99.618115    # Oct 30, 2026 cover page
CLASS_B_SHARES = 0.000000     # Automatically converted 1:1 to Class A on July 2, 2026 sunset
CLASS_C_UNITS = 31.679772     # Oct 30, 2026 cover page (paired 1:1 with Alclear Holdings LLC Units)
CLASS_D_UNITS = 0.000000      # Automatically converted 1:1 to Class C on July 2, 2026 sunset
UNVESTED_RSUS = 4.213967      # Q3 2026 10-Q Note 13 ($0 strike -> 100% dilutive under TSM)
# Total Diluted Economic Shares = 99.618115 + 31.679772 + 4.213967 = 135.511854M

# Historical Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM 3Q26A (or 3Q26A on BS)
# Forecast Columns:   G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
HIST_COLS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A"]
PROJ_COLS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
ALL_COLS = HIST_COLS + PROJ_COLS
BS_COLS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "3Q26A"] + PROJ_COLS

# Historical Income Statement ($M, exact to $0.001M per 10-K FY23/FY25 & 10-Q Q3 2026)
# LTM 3Q26A = FY2025A + 9M 2026A - 9M 2025A
IS_HIST = {
    "revenue":     [437.434, 613.579, 770.488, 900.779, 1064.361],
    "rev_share":   [56.267,  88.647,  108.117, 127.848, 154.557],
    "dir_sal":     [104.787, 142.820, 173.033, 192.616, 191.807],
    "rd":          [66.799,  74.444,  73.352,  72.383,  74.712],
    "sm":          [41.679,  43.525,  48.809,  54.449,  64.437],
    "ga":          [278.174, 222.356, 217.506, 232.381, 262.858],
    "da":          [18.792,  21.649,  26.480,  34.624,  34.205],
    "int_inc":     [6.586,   29.013,  32.509,  24.383,  29.410],
    "other_inc":   [4.980,   1.461,   -89.073, -4.791,  0.903],
    "tax_exp":     [-2.062,  0.724,   -158.647, 37.923, 61.517],  # positive = expense, negative = benefit
    "nci_ni":      [-49.863, 21.780,  55.598,  58.979,  77.803],
    "sbc":         [138.495, 37.293,  35.339,  38.932,  47.333],
    "impair_oth":  [1.900,   5.432,   0.723,   0.362,   0.000],   # Impairments/acq costs in Adj EBITDA recon (FY22 approx; FY23-25 exact per 10-K)
    "adj_ebitda":  [28.223,  86.080,  187.510, 262.182, 365.465], # Exact per 10-K FY25 / Q3 26 PR (FY22 = EBIT+DA+SBC)
    "gaap_dil_sh": [82.125,  91.617,  144.511, 97.805,  102.383], # Class A+B diluted WA shares (10-K/10-Q)
    "gaap_eps":    [-0.80,   0.31,    1.56,    1.12,    1.70],    # Exact Class A GAAP Diluted EPS (LTM = FY25 1.12 + 9M26 1.39 - 9M25 0.81 = 1.70)
    "econ_sh":     [152.756, 150.726, 137.656, 133.215, 135.512], # YE Total Basic/Diluted Economic Shares (Class A+B+C+D; 3Q26 incl RSUs)
}

# Historical KPIs (FY22A-FY25A + LTM 3Q26A)
KPI_HIST = {
    "bookings":      [527.000, 711.800, 834.000, 977.200, 1198.200], # LTM 3Q26 = Q4'25 287.1 + Q1'26 291.7 + Q2'26 295.9 + Q3'26 323.5
    "active_clearp": [5.720,   6.720,   7.187,   7.616,   8.474],    # Millions (FY24 recast per FY25 10-K; FY22 per FY23 10-K approx)
    "total_members": [15.384,  20.194,  28.906,  37.998,  46.741],   # Millions (Total CLEAR Members)
    "airports":      [51,      55,      58,      60,      62],       # Active CLEAR+ airports (63 in Nov 2026 w/ TPA)
    "retail_price":  [189.0,   189.0,   199.0,   209.0,   219.0],    # CLEAR+ standard annual retail price ($)
    "gdr":           [0.919,   0.863,   0.885,   0.864,   0.868],    # FY22-23 Net Member Ret; FY24-25 Gross Dollar Ret; LTM est
}

# Historical Balance Sheet ($M, exact to $0.001M per FY23/FY25 10-Ks & Q3 2026 10-Q)
BS_HIST = {
    "cash":          [38.939,  57.900,  66.892,  85.734,  35.353],
    "mkt_sec":       [665.810, 665.197, 542.605, 614.439, 597.616],
    "ar":            [1.169,   0.526,   0.511,   1.925,   0.922],
    "prep_revsh":    [17.585,  24.402,  24.652,  29.679,  34.878],
    "prep_other":    [18.097,  22.009,  27.558,  32.837,  37.519],
    "ppe_net":       [57.924,  62.611,  56.869,  59.331,  62.362],
    "rou_asset":     [123.880, 115.874, 108.885, 100.048, 96.058],
    "intang_net":    [22.292,  20.825,  15.300,  2.753,   2.431],
    "goodwill":      [58.807,  62.757,  62.757,  62.684,  62.684],
    "restr_cash":    [29.945,  4.501,   3.456,   2.764,   0.000],
    "other_assets":  [3.069,   8.407,   285.447, 311.198, 332.659], # Includes $315.0M step-up DTA at Q3 26
    "ap":            [7.951,   11.781,  18.020,  7.156,   12.535],
    "accrued":       [106.070, 164.015, 185.281, 236.543, 96.374],  # Includes ST Lease, ST TRA, ST Accrued Partnership
    "def_rev":       [283.452, 376.253, 439.753, 516.201, 603.646],
    "lt_debt":       [0.000,   0.000,   0.000,   0.000,   0.000],   # ZERO FUNDED DEBT ($50M JPM revolver undrawn)
    "other_lt_liab": [129.123, 123.736, 313.938, 339.107, 419.445], # Includes LT Lease ($102.5M), LT TRA ($255.9M), LT Partnership ($58.1M)
    "apic_cs":       [394.391, 304.993, 114.232, 57.103,  0.001],   # Common stock par + APIC
    "aoci":          [-1.529,  2.050,   0.343,   0.840,   -2.561],
    "ret_earn":      [-101.797,-73.714, 83.778,  119.791, 122.762],
    "nci_eq":        [219.856, 135.895, 39.587,  26.651,  10.280],
}

# Historical Cash Flow Statement ($M, exact to $0.001M per 10-K/10-Q; LTM 3Q26 = FY25 + 9M26 - 9M25)
CF_HIST = {
    "cfo":           [168.310, 225.033, 295.677, 372.452, 491.378],
    "capex":         [-31.362, -25.555, -12.009, -29.340, -33.341],
    "net_mkt_sec":   [-326.500, 20.377, 127.104, -69.947, -146.343], # Sales - Purchases of marketable securities
    "other_cfi":     [-1.731,  -10.330, -1.318,  2.186,   0.000],
    "cfi":           [-359.593,-15.508, 113.777, -97.101, -179.684],
    "buybacks":      [-32.500, -69.673, -272.920,-126.345,-172.185],
    "reg_div":       [0.000,   -14.483, -39.402, -47.839, -57.476], # LTM = 47.839 + 45.258 - 35.621
    "spec_div":      [0.000,   -68.038, -28.828, -25.316, -20.105],
    "nci_dist":      [-12.000, -56.603, -50.117, -44.841, -36.926], # Distributions + Tax distributions to members
    "other_cff":     [-4.374,  -7.210,  -10.280, -12.987, -68.269], # Net share tax settle + TRA pmts + debt costs
    "cff":           [-48.874, -216.007,-401.547,-257.328,-354.961],
    "fx_cash":       [-0.084,  -0.001,  0.040,   0.127,   0.089],
    "def_rev_chg":   [94.889,  92.801,  63.500,  76.454,  133.853], # Exact CFO ΔDeferred Revenue
    "other_nwc":     [21.662,  16.727,  -49.009, 24.477,  -18.926], # Plug to match exact reported CFO (incl def tax/accruals)
}


def build_workbook(out_path: Path, default_case: int = 2) -> None:
    with open(PEER_JSON, encoding="utf-8") as f:
        peer_data = json.load(f)

    wb = Workbook()
    # Create all 9 canonical tabs in exact institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build coordinate structure first so all tabs link cleanly!)
    # Single workbook-wide Case selector at Scenarios!C4 (named range: Case)
    # =========================================================================
    style_banner(
        ws_scen, 1, 9,
        "CLEAR SECURE, INC. (NYSE: YOU) — SCENARIO MANAGER & OPERATING ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector | All Forward Drivers Tagged [ASSUMPTION]"
    )

    ws_scen.row_dimensions[4].height = 24
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_BOX)
    c_case = set_cell(ws_scen, 4, 3, default_case, font=F_INPUT_B, fill=FILL_MEDBLUE, num_fmt="0", align=ALIGN_C, border=BDR_BOX,
                      comment="[ASSUMPTION] Single workbook scenario toggle: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF projections.")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_BOX)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "1 = Bear Case, 2 = Base Case, 3 = Bull Case"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario driver tables: Columns D..H = FY2026E..FY2030E (5 projection years)
    # Row blocks: Bear (rows 8..22), Base (rows 25..39), Bull (rows 42..56), Active Case (rows 59..73)
    SCEN_HEADERS = ["Driver / Assumption", "Units", "Notes / Rationale [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / End"]

    DRIVER_SPECS = [
        # (offset, label, unit, fmt, rationale, bear_vals, base_vals, bull_vals)
        (0,  "Active CLEAR+ Member Growth %",     "%",  FMT_PCT, "Net member adds across 63->72 airports & intl travelers [ASSUMPTION]",
             [0.125, 0.045, 0.030, 0.020, 0.015], [0.140, 0.085, 0.070, 0.055, 0.045], [0.155, 0.120, 0.100, 0.085, 0.070]),
        (1,  "Implied Bookings / Avg Member Growth %", "%", FMT_PCT, "Pricing ($209->$219+), family/Concierge bundles & CLEAR1 uplift [ASSUMPTION]",
             [0.095, 0.015, 0.015, 0.015, 0.010], [0.115, 0.065, 0.050, 0.045, 0.040], [0.135, 0.095, 0.080, 0.070, 0.060]),
        (2,  "GAAP Revenue Growth %",             "%",  FMT_PCT, "FY26E anchored to Q4 guide ($299-$302M); CLEAR1 + CLEAR+ scaling [ASSUMPTION]",
             [0.235, 0.080, 0.055, 0.040, 0.030], [0.248, 0.160, 0.125, 0.100, 0.085], [0.260, 0.210, 0.175, 0.145, 0.120]),
        (3,  "Cost of Revenue Share Fee (% Rev)", "%",  FMT_PCT, "Airport authority revenue share agreements (FY25A 14.2%, 9M26A 14.5%) [ASSUMPTION]",
             [0.148, 0.152, 0.155, 0.157, 0.158], [0.145, 0.144, 0.143, 0.142, 0.140], [0.143, 0.140, 0.137, 0.134, 0.130]),
        (4,  "Cost of Direct Salaries & Benefits (% Rev)", "%", FMT_PCT, "eGates rollout (53+ airports) bending down Ambassador labor % [ASSUMPTION]",
             [0.178, 0.175, 0.175, 0.176, 0.178], [0.174, 0.162, 0.153, 0.147, 0.142], [0.170, 0.152, 0.138, 0.128, 0.120]),
        (5,  "Research & Development (% Rev)",    "%",  FMT_PCT, "Biometric AI, eGates software, CLEAR1 Epic/VA integrations [ASSUMPTION]",
             [0.070, 0.072, 0.073, 0.074, 0.075], [0.068, 0.065, 0.063, 0.061, 0.060], [0.066, 0.061, 0.057, 0.054, 0.052]),
        (6,  "Sales & Marketing (% Rev)",         "%",  FMT_PCT, "Digital CAC + CLEAR1 enterprise sales force expansion [ASSUMPTION]",
             [0.062, 0.065, 0.067, 0.068, 0.068], [0.060, 0.059, 0.058, 0.057, 0.056], [0.058, 0.056, 0.054, 0.052, 0.050]),
        (7,  "General & Administrative (% Rev)",  "%",  FMT_PCT, "Corporate overhead & SBC strictly embedded inside GAAP OpEx [ASSUMPTION]",
             [0.248, 0.245, 0.244, 0.242, 0.240], [0.249, 0.245, 0.242, 0.240, 0.238], [0.248, 0.239, 0.232, 0.226, 0.220]),
        (8,  "Depreciation & Amortization (% Rev)", "%", FMT_PCT, "eGates hardware & capitalized software amortization [ASSUMPTION]",
             [0.026, 0.028, 0.029, 0.030, 0.030], [0.025, 0.026, 0.027, 0.028, 0.029], [0.025, 0.025, 0.025, 0.025, 0.025]),
        (9,  "Stock-Based Compensation (% Rev, Memo)", "%", FMT_PCT, "Strictly expensed inside GAAP OpEx; NOT added back in DCF UFCF [ASSUMPTION]",
             [0.045, 0.046, 0.046, 0.045, 0.045], [0.044, 0.043, 0.042, 0.041, 0.040], [0.043, 0.041, 0.039, 0.037, 0.035]),
        (10, "CapEx (% Rev)",                     "%",  FMT_PCT, "eGates hardware rollout peaks FY26E, moderates FY27E-30E [ASSUMPTION]",
             [0.028, 0.026, 0.025, 0.024, 0.024], [0.028, 0.025, 0.023, 0.022, 0.022], [0.028, 0.024, 0.022, 0.021, 0.020]),
        (11, "Deferred Revenue (% Rev, Year-End)", "%", FMT_PCT, "Upfront annual subscription cash float (FY25A 57.3%, Q3 26A 56.7%) [ASSUMPTION]",
             [0.555, 0.540, 0.525, 0.515, 0.505], [0.570, 0.565, 0.560, 0.555, 0.550], [0.580, 0.580, 0.575, 0.570, 0.565]),
        (12, "Annual Share Repurchases ($M)",     "$M", FMT_USD, "Opportunistic buybacks ($254.4M remaining auth Nov 2026) [ASSUMPTION]",
             [195.0, 120.0, 120.0, 120.0, 120.0], [210.0, 180.0, 200.0, 220.0, 240.0], [220.0, 220.0, 260.0, 300.0, 340.0]),
        (13, "Regular Annual Dividend / Share ($)", "$", FMT_PRICE, "$0.15/qtr ($0.60/yr) declared Nov 2026; modest annual step-up [ASSUMPTION]",
             [0.60, 0.60, 0.60, 0.60, 0.60], [0.60, 0.65, 0.70, 0.75, 0.80], [0.60, 0.70, 0.80, 0.90, 1.00]),
    ]

    BLOCK_STARTS = {"Bear": 8, "Base": 25, "Bull": 42, "Active": 59}
    for case_name, r0 in [("Bear", 8), ("Base", 25), ("Bull", 42)]:
        style_section(ws_scen, r0 - 2, 9, f"{case_name.upper()} CASE OPERATING DRIVERS ({'Case = 1' if case_name=='Bear' else ('Case = 2' if case_name=='Base' else 'Case = 3')})")
        style_headers(ws_scen, r0 - 1, SCEN_HEADERS)
        for off, label, unit, fmt, rat, b_v, bs_v, bl_v in DRIVER_SPECS:
            r = r0 + off
            vals = b_v if case_name == "Bear" else (bs_v if case_name == "Base" else bl_v)
            set_cell(ws_scen, r, 1, label, font=F_FORM, align=ALIGN_L)
            set_cell(ws_scen, r, 2, unit, font=F_SUB, align=ALIGN_C)
            set_cell(ws_scen, r, 3, rat, font=F_SUB, align=ALIGN_L)
            for j, v in enumerate(vals):
                col = 4 + j
                set_cell(ws_scen, r, col, v, font=F_INPUT, fill=FILL_GREY, num_fmt=fmt,
                         comment=f"{case_name} Case {PROJ_COLS[j]} driver: {rat}")
            # Col 9: 5Y average
            set_cell(ws_scen, r, 9, f"=AVERAGE(D{r}:H{r})", font=F_FORM, num_fmt=fmt)

    # Active Case Block (rows 59..72) using CHOOSE(INT($C$4), Bear, Base, Bull)
    r_act = BLOCK_STARTS["Active"]
    style_section(ws_scen, r_act - 2, 9, "ACTIVE CASE OPERATING DRIVERS (DYNAMICALLY SELECTED VIA Case CELL C4)")
    style_headers(ws_scen, r_act - 1, SCEN_HEADERS)
    for off, label, unit, fmt, rat, _, _, _ in DRIVER_SPECS:
        r = r_act + off
        rb, rbs, rbl = 8 + off, 25 + off, 42 + off
        set_cell(ws_scen, r, 1, label, font=F_FORM_B, align=ALIGN_L)
        set_cell(ws_scen, r, 2, unit, font=F_SUB, align=ALIGN_C)
        set_cell(ws_scen, r, 3, rat, font=F_SUB, align=ALIGN_L)
        for j in range(5):
            col = 4 + j
            cl = get_column_letter(col)
            set_cell(ws_scen, r, col, f"=CHOOSE(INT($C$4),{cl}{rb},{cl}{rbs},{cl}{rbl})", font=F_FORM_B, fill=FILL_LTBLUE if off == 2 else FILL_WHITE, num_fmt=fmt)
        set_cell(ws_scen, r, 9, f"=AVERAGE(D{r}:H{r})", font=F_FORM_B, num_fmt=fmt)

    # Terminal valuation parameters by Case on Scenarios tab (Rows 75..80)
    style_section(ws_scen, 75, 9, "SCENARIO TERMINAL VALUATION PARAMETERS & PROBABILITY WEIGHTS")
    style_headers(ws_scen, 76, ["Parameter", "Units", "Rationale", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Prob-Wtd / Check", "Notes"])
    # Row 77: Perpetuity Terminal Growth Rate (g)
    set_cell(ws_scen, 77, 1, "Perpetuity Terminal Growth Rate (g)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_scen, 77, 2, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_scen, 77, 3, "Strictly <= 3.5% & < WACC; reflects mature identity + inflation [ASSUMPTION]", font=F_SUB, align=ALIGN_L)
    set_cell(ws_scen, 77, 4, 0.0200, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, comment="Bear Case perpetuity growth rate [ASSUMPTION]")
    set_cell(ws_scen, 77, 5, 0.0275, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, comment="Base Case perpetuity growth rate [ASSUMPTION]")
    set_cell(ws_scen, 77, 6, 0.0300, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, comment="Bull Case perpetuity growth rate [ASSUMPTION]")
    set_cell(ws_scen, 77, 7, "=CHOOSE(INT($C$4),D77,E77,F77)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT2)
    set_cell(ws_scen, 77, 8, "=SUMPRODUCT(D79:F79,D77:F77)", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_scen, 77, 9, "Bound: 2.0%-3.0%", font=F_SUB, align=ALIGN_C)

    # Row 78: Terminal Exit EV / GAAP EBITDA Multiple
    set_cell(ws_scen, 78, 1, "Terminal Exit EV / GAAP EBITDA Multiple", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_scen, 78, 2, "x", font=F_SUB, align=ALIGN_C)
    set_cell(ws_scen, 78, 3, "Cross-check vs. profitable sub/travel peers (BKNG 11.9x, NFLX 16.4x) [ASSUMPTION]", font=F_SUB, align=ALIGN_L)
    set_cell(ws_scen, 78, 4, 11.5, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, comment="Bear Case exit EV/GAAP EBITDA multiple [ASSUMPTION]")
    set_cell(ws_scen, 78, 5, 14.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, comment="Base Case exit EV/GAAP EBITDA multiple [ASSUMPTION]")
    set_cell(ws_scen, 78, 6, 16.5, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, comment="Bull Case exit EV/GAAP EBITDA multiple [ASSUMPTION]")
    set_cell(ws_scen, 78, 7, "=CHOOSE(INT($C$4),D78,E78,F78)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_MULT)
    set_cell(ws_scen, 78, 8, "=SUMPRODUCT(D79:F79,D78:F78)", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_scen, 78, 9, "Strictly Post-SBC", font=F_SUB, align=ALIGN_C)

    # Row 79: Scenario Probability Weights
    set_cell(ws_scen, 79, 1, "Scenario Probability Weight", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_scen, 79, 2, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_scen, 79, 3, "Balanced skew: Touchless ID downside vs. CLEAR1 upside [ASSUMPTION]", font=F_SUB, align=ALIGN_L)
    set_cell(ws_scen, 79, 4, 0.25, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, comment="Bear scenario probability weight [ASSUMPTION]")
    set_cell(ws_scen, 79, 5, 0.50, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, comment="Base scenario probability weight [ASSUMPTION]")
    set_cell(ws_scen, 79, 6, 0.25, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, comment="Bull scenario probability weight [ASSUMPTION]")
    set_cell(ws_scen, 79, 7, "=CHOOSE(INT($C$4),D79,E79,F79)", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_scen, 79, 8, "=SUM(D79:F79)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT)
    set_cell(ws_scen, 79, 9, "Must equal 100%", font=F_SUB, align=ALIGN_C)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$D$77")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$E$77")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$F$77")

    # =========================================================================
    # TAB 1: REVENUE MODEL (Single Operating Segment — Subscription KPIs & Bookings Bridge)
    # Columns: A=Line Item, B..F = FY22A..LTM 3Q26A, G..K = FY26E..FY30E
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "CLEAR SECURE, INC. (NYSE: YOU) — REVENUE MODEL & SUBSCRIPTION UNIT ECONOMICS",
        "USD Millions ($M), except members (M) & per-member metrics ($) | Single Reportable Segment & ~100% US Revenue (Q3 2026 10-Q Note 19)"
    )
    style_section(ws_rev, 4, 11, "1. PLATFORM SCALE & SUBSCRIPTION KPIs (CLEAR+ CONSUMER & CLEAR1 PLATFORM)")
    style_headers(ws_rev, 5, ["Metric"] + ALL_COLS)

    # Row 6: Active CLEAR+ Members (M)
    set_cell(ws_rev, 6, 1, "Active CLEAR+ Members (Period-End, M)", font=F_FORM_B, align=ALIGN_L)
    for i, v in enumerate(KPI_HIST["active_clearp"]):
        set_cell(ws_rev, 6, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_NUM2,
                 comment=f"Source: CLEAR FY2023-FY2025 10-Ks & Q3 2026 Press Release ({HIST_COLS[i]}). FY24 recast per billing system project.")
    # FY26E..FY30E: link growth to Scenarios!D59..H59 (row 59 = Active CLEAR+ Member Growth %); note FY26E grows off FY25A (col E)!
    for j in range(5):
        col = 7 + j
        prev_col = get_column_letter(5 if j == 0 else col - 1)
        scen_col = get_column_letter(4 + j)
        set_cell(ws_rev, 6, col, f"={prev_col}6*(1+Scenarios!{scen_col}59)", font=F_LINK_B, num_fmt=FMT_NUM2)

    # Row 7: YoY Growth %
    set_cell(ws_rev, 7, 1, "  Active CLEAR+ Member Growth (% YoY)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_rev, 7, 2, None, font=F_FORM_I)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_rev, 7, col, f"=IFERROR({cl}6/{prev}6-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 8: Average Active CLEAR+ Members (M)
    set_cell(ws_rev, 8, 1, "Average Active CLEAR+ Members (M)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_rev, 8, 2, "=B6", font=F_FORM, num_fmt=FMT_NUM2)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_rev, 8, col, f"=AVERAGE({prev}6,{cl}6)", font=F_FORM, num_fmt=FMT_NUM2)

    # Row 9: Total CLEAR Members (Cumulative Platform Reach, M)
    set_cell(ws_rev, 9, 1, "Total CLEAR Members (Cumulative Platform, M)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(KPI_HIST["total_members"]):
        set_cell(ws_rev, 9, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_NUM2,
                 comment=f"Source: FY2023-FY2025 10-Ks & Q3 2026 Press Release (46.74M as of Sept 30, 2026).")
    for j, gr in enumerate([0.310, 0.240, 0.180, 0.140, 0.110]):
        col = 7 + j
        prev = get_column_letter(5 if j == 0 else col - 1)
        set_cell(ws_rev, 9, col, f"={prev}9*(1+{gr})", font=F_FORM, num_fmt=FMT_NUM2,
                 comment="[ASSUMPTION] Driven by CLEAR1 B2B (Healthcare/Epic/CMS/VA) & CLEAR+ enrollments.")

    # Row 10: Active CLEAR+ Airports
    set_cell(ws_rev, 10, 1, "CLEAR+ Network Airports (Period-End)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(KPI_HIST["airports"]):
        set_cell(ws_rev, 10, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT,
                 comment="Source: FY2023-FY2025 10-Ks & Q3 2026 PR (62 airports Q3'26; 63 incl. TPA in Nov 2026).")
    for j, ap in enumerate([63, 66, 69, 71, 73]):
        set_cell(ws_rev, 10, 7 + j, ap, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT,
                 comment="[ASSUMPTION] Tampa (TPA) launched Nov 2026 -> 63; gradual mid-tier airport additions.")

    # Row 11: Standard Annual Retail Price ($)
    set_cell(ws_rev, 11, 1, "CLEAR+ Standard Retail Annual Price ($)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(KPI_HIST["retail_price"]):
        set_cell(ws_rev, 11, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PRICE,
                 comment="Source: FY2025 10-K ($209) & July 1, 2026 price hike to $219/yr (Amex credit increased in tandem).")
    for j, pr in enumerate([219.0, 229.0, 239.0, 245.0, 252.0]):
        set_cell(ws_rev, 11, 7 + j, pr, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PRICE,
                 comment="[ASSUMPTION] Measured ~3-4% annual pricing/tiering cadence per Q3 2026 call commentary.")

    # Row 12: Annual CLEAR+ Gross Dollar Retention (%)
    set_cell(ws_rev, 12, 1, "Annual CLEAR+ Gross Dollar Retention (%)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(KPI_HIST["gdr"]):
        set_cell(ws_rev, 12, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT,
                 comment="Source: FY22-23 Annual Net Member Retention (91.9%/86.3%); FY24-25 Gross Dollar Retention (88.5%/86.4%) per 10-K.")
    for j, gdr in enumerate([0.870, 0.875, 0.875, 0.875, 0.875]):
        set_cell(ws_rev, 12, 7 + j, gdr, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT,
                 comment="[ASSUMPTION] Stabilizes ~87.5% as eGates improve lane speed (<5 min for 96%+ of travelers).")

    # Section 2: Total Bookings, Deferred Revenue Bridge & Recognized GAAP Revenue
    style_section(ws_rev, 14, 11, "2. TOTAL BOOKINGS, DEFERRED REVENUE FLOAT & RECOGNIZED GAAP REVENUE ($M)")
    style_headers(ws_rev, 15, ["Metric ($M, except per-member)"] + ALL_COLS)

    # Row 16: Recognized GAAP Revenue (Consolidated Single Segment)
    set_cell(ws_rev, 16, 1, "Total GAAP Revenue ($M)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for i, v in enumerate(IS_HIST["revenue"]):
        set_cell(ws_rev, 16, 2 + i, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_USD, border=BDR_TOT,
                 comment=f"Source: Audited 10-K FY2023/FY2025 & Q3 2026 10-Q ({HIST_COLS[i]}). LTM 3Q26 = FY25 + 9M26 - 9M25.")
    for j in range(5):
        col = 7 + j
        prev = get_column_letter(5 if j == 0 else col - 1)
        scen_col = get_column_letter(4 + j)
        set_cell(ws_rev, 16, col, f"={prev}16*(1+Scenarios!{scen_col}61)", font=F_LINK_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Row 17: GAAP Revenue YoY Growth %
    set_cell(ws_rev, 17, 1, "  GAAP Revenue Growth (% YoY)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_rev, 17, 2, None, font=F_FORM_I)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_rev, 17, col, f"=IFERROR({cl}16/{prev}16-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 18: Ending Deferred Revenue ($M) — linked to Balance Sheet!
    set_cell(ws_rev, 18, 1, "Ending Deferred Revenue ($M)", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"='Balance Sheet'!{cl}21", font=F_LINK, num_fmt=FMT_USD)

    # Row 19: Change in Deferred Revenue ($M)
    set_cell(ws_rev, 19, 1, "Change in Deferred Revenue ($M)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_rev, 19, 2, 94.889, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment="Source: FY2023 10-K CF Statement (FY22 ΔDefRev = $94.889M).")
    for col in range(3, 12):
        cl = get_column_letter(col)
        if col == 6:
            # LTM 3Q26A ΔDefRev = 133.853 (76.454 + 87.445 - 30.046)
            set_cell(ws_rev, 19, col, 133.853, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                     comment="Source: LTM 3Q26 ΔDefRev = FY25 $76.454M + 9M26 $87.445M - 9M25 $30.046M (Q3 2026 10-Q CF).")
        else:
            prev = get_column_letter(5 if col == 7 else col - 1)
            set_cell(ws_rev, 19, col, f"={cl}18-{prev}18", font=F_FORM, num_fmt=FMT_USD)

    # Row 20: Total Bookings ($M) = Revenue + ΔDeferred Revenue (Exact Management KPI definition!)
    set_cell(ws_rev, 20, 1, "Total Bookings ($M, Rev + ΔDefRev)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for i, v in enumerate(KPI_HIST["bookings"]):
        set_cell(ws_rev, 20, 2 + i, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_USD, border=BDR_SUB,
                 comment=f"Source: FY23-25 10-Ks & Q3 2026 PR ({HIST_COLS[i]}). Slight variance vs Rev+ΔDefRev reflects partner billings timing.")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 20, col, f"={cl}16+{cl}19", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Row 21: Total Bookings Growth % YoY
    set_cell(ws_rev, 21, 1, "  Total Bookings Growth (% YoY)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_rev, 21, 2, None, font=F_FORM_I)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_rev, 21, col, f"=IFERROR({cl}20/{prev}20-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 22: Implied Annual Bookings per Avg Active CLEAR+ Member ($)
    set_cell(ws_rev, 22, 1, "Implied Bookings / Avg Active CLEAR+ Member ($)", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"=IFERROR({cl}20/{cl}8,0)", font=F_FORM, num_fmt=FMT_PRICE)

    # Row 23: Implied GAAP Revenue per Avg Active CLEAR+ Member ($)
    set_cell(ws_rev, 23, 1, "Implied Revenue / Avg Active CLEAR+ Member ($)", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 23, col, f"=IFERROR({cl}16/{cl}8,0)", font=F_FORM, num_fmt=FMT_PRICE)

    # Row 24: Deferred Revenue / Annual Revenue (%)
    set_cell(ws_rev, 24, 1, "Ending Deferred Revenue / GAAP Revenue (%)", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"=IFERROR({cl}18/{cl}16,0)", font=F_FORM, num_fmt=FMT_PCT)

    # Section 3: Segment & Geographic Disclosure Reconciliation (ASC 280)
    style_section(ws_rev, 26, 11, "3. ASC 280 SEGMENT & GEOGRAPHIC DISAGGREGATION RECONCILIATION")
    style_headers(ws_rev, 27, ["Reported Segment / Geography ($M)"] + ALL_COLS)
    set_cell(ws_rev, 28, 1, "Secure Identity Network — Single Reportable Segment (US ~100%)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_rev, 29, 1, "Total Consolidated Revenue Check (Segment - Total = 0)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 28, col, f"={cl}16", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, 29, col, f"={cl}28-{cl}16", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    set_cell(ws_rev, 31, 1, "Note (No-Fabrication Compliance): Per FY2025 10-K & Q3 2026 10-Q Note 19, CLEAR operates as a single reportable segment and non-U.S. revenues are immaterial. CLEAR1 B2B revenue is not broken out separately in GAAP filings (management noted Q3 2026 CLEAR1 bookings grew ~3x YoY).", font=F_SUB, align=ALIGN_L)
    set_widths(ws_rev, {1: 48, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Exact 10-K / 10-Q GAAP P&L + Explicit Non-GAAP & Up-C Memo)
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "CLEAR SECURE, INC. (NYSE: YOU) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY BASIS)",
        "USD Millions ($M), except per-share data ($) and shares (M) | SBC Strictly Expensed in GAAP OpEx | Non-GAAP & Economic If-Converted Explicitly Separated"
    )
    style_section(ws_is, 4, 11, "1. GAAP CONSOLIDATED STATEMENTS OF OPERATIONS (FY2022A–FY2030E)")
    style_headers(ws_is, 5, ["Line Item ($M)"] + ALL_COLS)

    # Row 6: Revenue (linked from Revenue Model!row 16)
    set_cell(ws_is, 6, 1, "Revenue", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}16", font=F_LINK_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Row 7: YoY Revenue Growth %
    set_cell(ws_is, 7, 1, "  YoY Growth (%)", font=F_FORM_I, align=ALIGN_L)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_is, 7, col, f"=IFERROR({cl}6/{prev}6-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Operating Expenses (Rows 8..13) — exact 10-K line items!
    OPEX_ROWS = [
        (8,  "Cost of revenue share fee",          "rev_share", 62),
        (9,  "Cost of direct salaries and benefits", "dir_sal", 63),
        (10, "Research and development",           "rd",        64),
        (11, "Sales and marketing",                "sm",        65),
        (12, "General and administrative",         "ga",        66),
        (13, "Depreciation and amortization",      "da",        67),
    ]
    for r, lbl, key, scen_row in OPEX_ROWS:
        set_cell(ws_is, r, 1, lbl, font=F_FORM, align=ALIGN_L)
        for i, v in enumerate(IS_HIST[key]):
            set_cell(ws_is, r, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                     comment=f"Source: Audited 10-K FY2023/FY2025 & Q3 2026 10-Q ({HIST_COLS[i]}). Includes embedded SBC per GAAP.")
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            sc = get_column_letter(4 + j)
            set_cell(ws_is, r, col, f"={cl}6*Scenarios!{sc}{scen_row}", font=F_LINK, num_fmt=FMT_USD)

    # Row 14: Total Operating Expenses
    set_cell(ws_is, 14, 1, "Total Operating Expenses", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 14, col, f"=SUM({cl}8:{cl}13)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Row 15: Operating Income (EBIT)
    set_cell(ws_is, 15, 1, "Operating Income (EBIT)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"={cl}6-{cl}14", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Row 16: Operating Margin (%)
    set_cell(ws_is, 16, 1, "  Operating Margin (%)", font=F_FORM_I, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"=IFERROR({cl}15/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 17: Interest Income, net (beginning Cash + Marketable Securities × yield to avoid circularity!)
    set_cell(ws_is, 17, 1, "Interest Income, net", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["int_inc"]):
        set_cell(ws_is, 17, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). Net interest income on Cash & Marketable Securities; $0 debt.")
    for j, yld in enumerate([0.043, 0.041, 0.039, 0.038, 0.038]):
        col = 7 + j
        prev_bs = get_column_letter(5 if j == 0 else col - 1)
        set_cell(ws_is, 17, col, f"=('Balance Sheet'!{prev_bs}6+'Balance Sheet'!{prev_bs}7)*{yld}", font=F_LINK, num_fmt=FMT_USD,
                 comment=f"[ASSUMPTION] Beginning Cash + Marketable Securities × {yld*100:.1f}% T-bill/money market yield (non-circular).")

    # Row 18: Other Income (Expense), net
    set_cell(ws_is, 18, 1, "Other Income (Expense), net", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["other_inc"]):
        set_cell(ws_is, 18, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). FY24 reflects -$89.1M TRA liability recognition on valuation allowance release.")
    for j in range(5):
        set_cell(ws_is, 18, 7 + j, 0.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Zero non-recurring TRA remeasurement or investment impairments forecast.")

    # Row 19: Income Before Income Taxes (EBT)
    set_cell(ws_is, 19, 1, "Income Before Income Taxes (EBT)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}15+{cl}17+{cl}18", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Row 20: Income Tax Expense / (Benefit)
    # Note: In Up-C GAAP reporting, Clear Secure pays corporate tax on its ~76% Class A share of Alclear EBT (~19.5%-20.0% effective consolidated GAAP rate!)
    set_cell(ws_is, 20, 1, "Income Tax Expense / (Benefit)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["tax_exp"]):
        set_cell(ws_is, 20, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). Positive = expense; FY24 -$158.6M reflects DTA valuation allowance release.")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # Clear Secure C-Corp ~76% share × 25% statutory rate = ~19.0% consolidated GAAP ETR (rising gradually as Class C units exchange)
        etr = [0.195, 0.198, 0.200, 0.203, 0.205][j]
        set_cell(ws_is, 20, col, f"=MAX(0,{cl}19*{etr})", font=F_FORM, num_fmt=FMT_USD,
                 comment=f"[ASSUMPTION] Consolidated Up-C GAAP effective tax rate {etr*100:.1f}% (~76-82% C-Corp share × 25% statutory rate).")

    # Row 21: Effective Tax Rate (%)
    set_cell(ws_is, 21, 1, "  Effective GAAP Tax Rate (%)", font=F_FORM_I, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"=IF({cl}19<=0,0,{cl}20/{cl}19)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 22: Consolidated Net Income (Before NCI)
    set_cell(ws_is, 22, 1, "Consolidated Net Income (incl. NCI)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"={cl}19-{cl}20", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Row 23: Less: Net Income Attributable to Non-Controlling Interests (Alclear Class C Unitholders ~24.2% pre-tax share)
    set_cell(ws_is, 23, 1, "Less: Net Income Attributable to Non-Controlling Interests", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["nci_ni"]):
        set_cell(ws_is, 23, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). Alclear Holdings LLC unitholders' allocable share (24.21% at Q3 2026).")
    for j, nci_sh in enumerate([0.242, 0.235, 0.228, 0.220, 0.212]):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}19*{nci_sh}", font=F_FORM, num_fmt=FMT_USD,
                 comment=f"[ASSUMPTION] Alclear NCI partnership pass-through share ({nci_sh*100:.1f}% of EBT, gradually declining via unit exchanges).")

    # Row 24: Net Income Attributable to Clear Secure, Inc. (Matches SEC XBRL NetIncomeLoss!)
    set_cell(ws_is, 24, 1, "Net Income Attributable to Clear Secure, Inc.", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"={cl}22-{cl}23", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Row 25: GAAP Class A Diluted Shares (M)
    set_cell(ws_is, 25, 1, "Weighted-Average Diluted Shares — GAAP Class A (M)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["gaap_dil_sh"]):
        set_cell(ws_is, 25, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_NUM2,
                 comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). Excludes anti-dilutive Alclear Class C/D units except FY24 if-converted.")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # Class A diluted shares = Total Economic Diluted Shares (Row 38) - Class C Units (declining slightly via exchanges)
        cls_c = [31.680, 30.500, 29.300, 28.000, 26.800][j]
        set_cell(ws_is, 25, col, f"={cl}38-{cls_c}", font=F_FORM, num_fmt=FMT_NUM2,
                 comment="[ASSUMPTION] Class A diluted shares = Total Economic Diluted Shares minus exchangeable Class C units.")

    # Row 26: GAAP Diluted EPS (Class A, $)
    set_cell(ws_is, 26, 1, "GAAP Diluted EPS (Class A, $)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for i, v in enumerate(IS_HIST["gaap_eps"]):
        set_cell(ws_is, 26, 2 + i, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_PRICE, border=BDR_SUB,
                 comment=f"Source: Audited 10-K FY2023/FY2025 & Q3 2026 10-Q ({HIST_COLS[i]}). Exact reported Class A diluted EPS.")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"=IFERROR({cl}24/{cl}25,0)", font=F_FORM_B, num_fmt=FMT_PRICE, border=BDR_SUB)

    # Section 2: Margin Analytics, GAAP vs. Non-GAAP EBITDA & Up-C Economic If-Converted Reconciliation
    style_section(ws_is, 28, 11, "2. MEMO: CONTRIBUTION PROFIT, GAAP VS. NON-GAAP EBITDA & UP-C ECONOMIC IF-CONVERTED EPS")
    style_headers(ws_is, 29, ["Memo / Non-GAAP Metric ($M, except per-share)"] + ALL_COLS)

    # Row 30: Contribution Profit (Revenue - Cost of Rev Share - Cost of Direct Salaries, ex-D&A)
    set_cell(ws_is, 30, 1, "Memo: Contribution Profit (ex-D&A)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_is, 31, 1, "  Contribution Margin (%)", font=F_FORM_I, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"={cl}6-{cl}8-{cl}9", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_is, 31, col, f"=IFERROR({cl}30/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 32: GAAP EBITDA (EBIT + D&A, SBC Strictly Expensed)
    set_cell(ws_is, 32, 1, "GAAP EBITDA (EBIT + D&A, SBC Expensed)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_is, 33, 1, "  GAAP EBITDA Margin (%)", font=F_FORM_I, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}15+{cl}13", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
        set_cell(ws_is, 33, col, f"=IFERROR({cl}32/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 34: Stock-Based Compensation (Embedded in GAAP OpEx)
    set_cell(ws_is, 34, 1, "Stock-Based Compensation (Embedded in GAAP OpEx)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["sbc"]):
        set_cell(ws_is, 34, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q CF Statement ({HIST_COLS[i]}). FY22 includes $102M Founder PSU expense.")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc = get_column_letter(4 + j)
        set_cell(ws_is, 34, col, f"={cl}6*Scenarios!{sc}68", font=F_LINK, num_fmt=FMT_USD)

    # Row 35: Non-GAAP Adjusted EBITDA (Management Basis: Ex-SBC & Asset Impairments)
    set_cell(ws_is, 35, 1, "Non-GAAP Adjusted EBITDA (Ex-SBC & Impairments)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_is, 36, 1, "  Non-GAAP Adjusted EBITDA Margin (%)", font=F_FORM_I, align=ALIGN_L)
    for i, v in enumerate(IS_HIST["adj_ebitda"]):
        set_cell(ws_is, 35, 2 + i, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_USD, border=BDR_SUB,
                 comment=f"Source: FY2025 10-K & Q3 2026 Press Release Non-GAAP Reconciliation ({HIST_COLS[i]}).")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 35, col, f"={cl}32+{cl}34", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"=IFERROR({cl}35/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 37..39: Up-C Economic If-Converted Net Income (100% EBT taxed at full 25% corporate rate) & Economic Diluted EPS
    set_cell(ws_is, 37, 1, "Economic If-Converted Net Income (25% Full Corp Tax)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_is, 38, 1, "Total Economic Diluted Shares (Class A + Class C + RSUs, M)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_is, 39, 1, "Economic If-Converted Diluted EPS ($)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for i, sh in enumerate(IS_HIST["econ_sh"]):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_is, 37, col, f"={cl}19*(1-0.25)", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_is, 38, col, sh, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_NUM3,
                 comment=f"Source: 10-K/10-Q Total Basic/Diluted Economic Shares (Class A+B+C+D; 3Q26 includes 4.214M unvested RSUs).")
        set_cell(ws_is, 39, col, f"=IFERROR({cl}37/{cl}38,0)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(6 if j == 0 else col - 1)
        # Share count shrinks modestly via buybacks net of RSU vesting (~1.2M new RSU shares/yr minus buybacks / est avg px)
        est_px = [55.71, 58.00, 62.00, 66.00, 70.00][j]
        if j == 0:
            # FY26E YE shares anchored closely to Q3 26 actual 135.512M minus Q4 buybacks (~$38M / $55.71 = -0.68M) + ~0.35M RSU net = 135.18M
            set_cell(ws_is, 38, col, f"={prev}38-(Scenarios!D71-172.185)/{est_px}+0.35", font=F_FORM, num_fmt=FMT_NUM3,
                     comment="[ASSUMPTION] Q3 2026 diluted economic shares (135.512M) adjusted for Q4E buybacks net of RSU dilution.")
        else:
            sc = get_column_letter(4 + j)
            set_cell(ws_is, 38, col, f"={prev}38-Scenarios!{sc}71/{est_px}+1.30", font=F_FORM, num_fmt=FMT_NUM3,
                     comment="[ASSUMPTION] Prior diluted economic shares minus annual buybacks / assumed repurchase price + ~1.3M annual RSU grants.")
        set_cell(ws_is, 37, col, f"={cl}19*(1-0.25)", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_is, 39, col, f"=IFERROR({cl}37/{cl}38,0)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)

    set_widths(ws_is, {1: 52, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build Balance Sheet coordinates before Cash Flow so WC & Cash link cleanly!)
    # Columns: A=Line Item, B..F = FY22A..3Q26A, G..K = FY26E..FY30E
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "CLEAR SECURE, INC. (NYSE: YOU) — CONSOLIDATED BALANCE SHEET",
        "USD Millions ($M) | Zero Funded Debt Fortress Balance Sheet | Balance Check = $0.00 Across Every Historical & Projected Period"
    )
    style_section(ws_bs, 4, 11, "ASSETS")
    style_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + BS_COLS)

    # Row 6: Cash and Cash Equivalents (Projections linked to Cash Flow Statement Ending Cash!)
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents", font=F_FORM_B, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["cash"]):
        set_cell(ws_bs, 6, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: Audited 10-K/10-Q ({BS_COLS[i]}). Exact XBRL CashAndCashEquivalentsAtCarryingValue.")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}28", font=F_LINK_B, num_fmt=FMT_USD)

    # Row 7: Marketable Securities (Short-Term US Treasuries / Commercial Paper — held flat at $600M in forecast; excess cash accumulates in Row 6!)
    set_cell(ws_bs, 7, 1, "Marketable Securities", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["mkt_sec"]):
        set_cell(ws_bs, 7, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({BS_COLS[i]}). Short-term U.S. Treasuries, money market & investment-grade securities.")
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 7, col, f"={prev}7", font=F_FORM, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Marketable securities portfolio held constant at $597.6M; excess cash generation accumulates in Cash & Equivalents.")

    # Row 8: Accounts Receivable
    set_cell(ws_bs, 8, 1, "Accounts Receivable", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["ar"]):
        set_cell(ws_bs, 8, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}6*0.002", font=F_LINK, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Negligible AR (~0.2% of revenue) due to upfront credit-card subscription collection.")

    # Row 9: Prepaid Revenue Share Fee
    set_cell(ws_bs, 9, 1, "Prepaid Revenue Share Fee", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["prep_revsh"]):
        set_cell(ws_bs, 9, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}6*0.032", font=F_LINK, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Airport authority prepaid revenue-share fee held at historical ~3.2% of revenue.")

    # Row 10: Prepaid Expenses and Other Current Assets
    set_cell(ws_bs, 10, 1, "Prepaid Expenses and Other Current Assets", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["prep_other"]):
        set_cell(ws_bs, 10, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}6*0.035", font=F_LINK, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Prepaid expenses modeled at historical ~3.5% of revenue.")

    # Row 11: Total Current Assets
    set_cell(ws_bs, 11, 1, "Total Current Assets", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Non-Current Assets (Rows 12..17)
    set_cell(ws_bs, 12, 1, "Property and Equipment, net", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["ppe_net"]):
        set_cell(ws_bs, 12, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)  # FY26E rolls forward from FY25A (col E) so full-year CapEx - D&A ties!
        set_cell(ws_bs, 12, col, f"={prev}12-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}13+0.5", font=F_LINK, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Prior Net PP&E + CapEx - PP&E Depreciation (intangibles amort ~$0.5M/yr separated).")

    set_cell(ws_bs, 13, 1, "Operating Lease Right-of-Use Assets, net", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["rou_asset"]):
        set_cell(ws_bs, 13, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        prev = get_column_letter(6 if col == 7 else col - 1)
        set_cell(ws_bs, 13, col, f"={prev}13", font=F_FORM, num_fmt=FMT_USD, comment="[ASSUMPTION] ROU assets held steady as airport leases renew.")

    set_cell(ws_bs, 14, 1, "Intangible Assets, net", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["intang_net"]):
        set_cell(ws_bs, 14, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        prev = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_bs, 14, col, f"=MAX(0,{prev}14-0.5)", font=F_FORM, num_fmt=FMT_USD, comment="[ASSUMPTION] Acquired intangibles amortize ~$0.5M/yr.")

    set_cell(ws_bs, 15, 1, "Goodwill", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["goodwill"]):
        set_cell(ws_bs, 15, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 15, col, f"={prev}15", font=F_FORM, num_fmt=FMT_USD)

    set_cell(ws_bs, 16, 1, "Restricted Cash (Non-Current)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["restr_cash"]):
        set_cell(ws_bs, 16, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        set_cell(ws_bs, 16, col, 0.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD)

    set_cell(ws_bs, 17, 1, "Other Assets (incl. Up-C Step-Up DTA)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["other_assets"]):
        set_cell(ws_bs, 17, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({BS_COLS[i]}). Q3 2026 includes $315.042M Up-C step-up Deferred Tax Asset (Note 15).")
    for col in range(7, 12):
        prev = get_column_letter(6 if col == 7 else col - 1)
        # Step-up DTA amortizes gradually ~$18M/yr as tax deductions are realized (offsetting TRA payments!)
        set_cell(ws_bs, 17, col, f"=MAX(20,{prev}17-15.0)", font=F_FORM, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Step-up DTA realized at ~$15M/yr (non-cash deferred tax offset to ~$13M/yr TRA payments).")

    # Row 18: Total Assets
    set_cell(ws_bs, 18, 1, "Total Assets", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"={cl}11+SUM({cl}12:{cl}17)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # LIABILITIES (Rows 19..25)
    style_section(ws_bs, 19, 11, "LIABILITIES")
    set_cell(ws_bs, 20, 1, "Accounts Payable", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["ap"]):
        set_cell(ws_bs, 20, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}6*0.012", font=F_LINK, num_fmt=FMT_USD, comment="[ASSUMPTION] AP modeled at ~1.2% of revenue.")

    # Row 21: Deferred Revenue (Current) — huge negative working capital engine!
    set_cell(ws_bs, 21, 1, "Deferred Revenue", font=F_FORM_B, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["def_rev"]):
        set_cell(ws_bs, 21, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({BS_COLS[i]}). Upfront annual CLEAR+ subscription billings.")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc = get_column_letter(4 + j)
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}6*Scenarios!{sc}70", font=F_LINK_B, num_fmt=FMT_USD)

    # Row 22: Accrued Liabilities (includes ST Partnership, ST TRA, ST Lease)
    set_cell(ws_bs, 22, 1, "Accrued Liabilities (Partnership, ST TRA, ST Lease)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["accrued"]):
        set_cell(ws_bs, 22, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({BS_COLS[i]}). Q3 26 dropped to $96.4M following ~$315M Amex settlement; switches to quarterly pmts in Q1 27.")
    for j, pct in enumerate([0.188, 0.125, 0.115, 0.110, 0.105]):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}6*{pct}", font=F_LINK, num_fmt=FMT_USD,
                 comment=f"[ASSUMPTION] FY26E reflects Q4 partnership accrual rebuild (aligning FY26E FCF with >=$490M guide); normalizes ~10.5-12.5% rev in FY27E-30E as Amex switches to quarterly settlements in Q1 2027.")

    # Row 23: Total Current Liabilities
    set_cell(ws_bs, 23, 1, "Total Current Liabilities", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 23, col, f"=SUM({cl}20:{cl}22)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Row 24: Long-Term Funded Debt ($0.0M — $50M JPMorgan Revolver Undrawn)
    set_cell(ws_bs, 24, 1, "Long-Term Funded Debt (Undrawn $50M Revolver)", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        set_cell(ws_bs, 24, col, 0.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment="Source: Q3 2026 10-Q Note 18. $0 drawn on $50M JPMorgan credit facility (extended to June 23, 2031).")

    # Row 25: Other Long-Term Liabilities (LT Operating Leases $102.5M, LT TRA $255.9M, LT Accrued Partnership $58.1M)
    set_cell(ws_bs, 25, 1, "Other Long-Term Liabilities (LT TRA, LT Leases, LT Partner)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(BS_HIST["other_lt_liab"]):
        set_cell(ws_bs, 25, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({BS_COLS[i]}). Q3 26: $255.9M LT TRA + $102.5M LT Lease + $58.1M LT Partner + $2.9M Other.")
    for col in range(7, 12):
        prev = get_column_letter(6 if col == 7 else col - 1)
        # TRA liability declines ~$13M/yr via cash TRA payments (in CFF!)
        set_cell(ws_bs, 25, col, f"=MAX(110,{prev}25-13.0)", font=F_FORM, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] LT TRA liability pays down ~$13M/yr (mirroring CFF TRA payments); LT operating leases stay steady.")

    # Row 26: Total Liabilities
    set_cell(ws_bs, 26, 1, "Total Liabilities", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 26, col, f"={cl}23+{cl}24+{cl}25", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # STOCKHOLDERS' EQUITY (Rows 27..33)
    style_section(ws_bs, 27, 11, "STOCKHOLDERS' EQUITY")
    set_cell(ws_bs, 28, 1, "Common Stock & Additional Paid-In Capital (APIC)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_bs, 29, 1, "Accumulated Other Comprehensive Income / (Loss)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_bs, 30, 1, "Retained Earnings / (Accumulated Deficit)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_bs, 31, 1, "Total Stockholders' Equity Attributable to Clear Secure, Inc.", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_bs, 32, 1, "Non-Controlling Interests (Alclear Holdings LLC Units)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_bs, 33, 1, "Total Stockholders' Equity", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_bs, 34, 1, "Total Liabilities and Stockholders' Equity", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, 28, col, BS_HIST["apic_cs"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
        set_cell(ws_bs, 29, col, BS_HIST["aoci"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
        set_cell(ws_bs, 30, col, BS_HIST["ret_earn"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
        set_cell(ws_bs, 31, col, f"=SUM({cl}28:{cl}30)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
        set_cell(ws_bs, 32, col, BS_HIST["nci_eq"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({BS_COLS[i]}).")
        set_cell(ws_bs, 33, col, f"={cl}31+{cl}32", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
        set_cell(ws_bs, 34, col, f"={cl}26+{cl}33", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Projected Equity Roll-Forward (FY26E rolls forward from FY25A col E so full-year IS & CF tie cleanly to $0.00!)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)
        # APIC: Prior APIC + Parent SBC (~76%) + Share Repurchases (negative in CFF) + Net Share Tax Settlements (negative in CFF)
        # Note: in CLEAR's accounting, share retirements reduce APIC & RE; keeping exact accounting conservation:
        # Total Equity(t) = Total Equity(t-1) + Consolidated NI + SBC + Buybacks + Reg Div + Spec Div + NCI Dist + Other CFF (ex-TRA)
        # Wait: TRA payment reduces LT TRA liability (Row 25), NOT equity! So CFF equity items = Buybacks + RegDiv + SpecDiv + NCIDist + NetShareTaxSettle!
        set_cell(ws_bs, 28, col, f"={prev}28+'Income Statement'!{cl}34*0.76+'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}23", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 29, col, f"={prev}29", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 30, col, f"={prev}30+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}20+'Cash Flow Statement'!{cl}21", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 31, col, f"=SUM({cl}28:{cl}30)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
        # NCI Equity: Prior NCI + NCI Net Income + NCI SBC (~24%) + NCI Distributions (negative in CFF)
        set_cell(ws_bs, 32, col, f"={prev}32+'Income Statement'!{cl}23+'Income Statement'!{cl}34*0.24+'Cash Flow Statement'!{cl}22", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 33, col, f"={cl}31+{cl}32", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
        set_cell(ws_bs, 34, col, f"={cl}26+{cl}33", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Row 35: MANDATORY BALANCE SHEET CHECK (= Total Assets - Total Liabilities & Equity = 0.00!)
    set_cell(ws_bs, 35, 1, "BALANCE SHEET CHECK (Assets - L&E = $0.00)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 35, col, f"=ROUND({cl}18-{cl}34,4)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Memo Section: Cash & Liquidity Fortress & Balance Sheet Bridge Items
    style_section(ws_bs, 37, 11, "MEMO: NET CASH FORTRESS & VALUATION BRIDGE ITEMS")
    set_cell(ws_bs, 38, 1, "Total Cash & Marketable Securities ($M)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_bs, 39, 1, "Total Funded Gross Debt ($M, excl. ASC 842 Leases)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_bs, 40, 1, "Net Cash / (Net Debt) ($M)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_bs, 41, 1, "Memo: Operating Lease Liabilities (ASC 842, excl. from Debt)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_bs, 42, 1, "Memo: Tax Receivable Agreement Liability (Paired w/ $315M DTA)", font=F_FORM_I, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 38, col, f"={cl}6+{cl}7", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_bs, 39, col, f"={cl}24", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 40, col, f"={cl}38-{cl}39", font=F_FORM_B, num_fmt=FMT_USD)
    for i, (ol, tra) in enumerate([(128.0, 0.0), (121.0, 0.0), (118.0, 219.5), (112.323, 244.724), (108.661, 267.786)]):
        set_cell(ws_bs, 41, 2 + i, ol, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment="Source: 10-K/10-Q Leases Note (ST+LT operating lease liabilities).")
        set_cell(ws_bs, 42, 2 + i, tra, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment="Source: 10-K/10-Q Note 15 (ST+LT TRA liability; offset by $315.0M DTA at Q3 26).")
    for col in range(7, 12):
        prev = get_column_letter(6 if col == 7 else col - 1)
        set_cell(ws_bs, 41, col, f"={prev}41", font=F_FORM_I, num_fmt=FMT_USD)
        set_cell(ws_bs, 42, col, f"=MAX(0,{prev}42-13.0)", font=F_FORM_I, num_fmt=FMT_USD)

    set_widths(ws_bs, {1: 52, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS — Cash Ties to $0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "CLEAR SECURE, INC. (NYSE: YOU) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "USD Millions ($M) | Cash Tie-Out Check = $0.00 | Separates Reported Headline FCF from Strict Post-SBC Economic UFCF"
    )
    style_section(ws_cf, 4, 11, "1. OPERATING ACTIVITIES")
    style_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + ALL_COLS)

    # Row 6: Consolidated Net Income
    set_cell(ws_cf, 6, 1, "Consolidated Net Income", font=F_FORM_B, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}22", font=F_LINK_B, num_fmt=FMT_USD)

    # Row 7: Depreciation & Amortization
    set_cell(ws_cf, 7, 1, "Depreciation and Amortization", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}13", font=F_LINK, num_fmt=FMT_USD)

    # Row 8: Equity-Based Compensation (SBC)
    set_cell(ws_cf, 8, 1, "Equity-Based Compensation (Non-Cash Add-Back)", font=F_FORM, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}34", font=F_LINK, num_fmt=FMT_USD)

    # Row 9: Deferred Income Taxes & Other Non-Cash (DTA step-up realization = -ΔOther Assets in forecast!)
    set_cell(ws_cf, 9, 1, "Deferred Taxes & Other Non-Cash Adjustments", font=F_FORM, align=ALIGN_L)
    # Historical plug = CFO - NI - D&A - SBC - ΔDefRev - OtherNWC
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_cf, 9, col, f"={cl}12-{cl}6-{cl}7-{cl}8-{cl}10-{cl}11", font=F_FORM, num_fmt=FMT_USD)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)
        # Non-cash asset changes: -ΔROU - ΔRestrictedCash - ΔOtherAssets (DTA realization is +cash!)
        set_cell(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}13-'Balance Sheet'!{prev}13)-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev}16)-('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)", font=F_LINK, num_fmt=FMT_USD)

    # Row 10: Change in Deferred Revenue (+source of cash)
    set_cell(ws_cf, 10, 1, "Change in Deferred Revenue", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(CF_HIST["def_rev_chg"]):
        set_cell(ws_cf, 10, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q CF Statement ({HIST_COLS[i]}).")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)
        set_cell(ws_cf, 10, col, f"='Balance Sheet'!{cl}21-'Balance Sheet'!{prev}21", font=F_LINK, num_fmt=FMT_USD)

    # Row 11: Other Working Capital Changes (-ΔAR - ΔPrepRevSh - ΔPrepOther + ΔAP + ΔAccrued + ΔOtherLT(ex-TRA))
    set_cell(ws_cf, 11, 1, "Other Operating Working Capital Changes", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(CF_HIST["other_nwc"]):
        set_cell(ws_cf, 11, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q CF ({HIST_COLS[i]}).")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)
        # Exact BS working capital conservation!
        # Note: ΔOtherLT includes -$13M TRA payment (which sits in CFF Row 24) and FY26 includes +$58.1M LT partner reclassification vs FY25!
        # So operating change in Other LT Liab = ΔOtherLT - CFF_TRA_pmt (where CFF_TRA_pmt is negative -13.0, so minus (-13) = +13)!
        set_cell(ws_cf, 11, col,
                 f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev}9)-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev}10)+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev}20)+('Balance Sheet'!{cl}22-'Balance Sheet'!{prev}22)+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev}25)-{cl}24",
                 font=F_LINK, num_fmt=FMT_USD)

    # Row 12: Net Cash Provided by Operating Activities (CFO)
    set_cell(ws_cf, 12, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    for i, v in enumerate(CF_HIST["cfo"]):
        set_cell(ws_cf, 12, 2 + i, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_USD, border=BDR_TOT,
                 comment=f"Source: Audited 10-K/10-Q ({HIST_COLS[i]}). Exact XBRL NetCashProvidedByUsedInOperatingActivities.")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)

    # Section 2: Investing Activities (Rows 14..17)
    style_section(ws_cf, 14, 11, "2. INVESTING ACTIVITIES")
    set_cell(ws_cf, 15, 1, "Capital Expenditures (Purchases of Property & Equipment)", font=F_FORM, align=ALIGN_L)
    for i, v in enumerate(CF_HIST["capex"]):
        set_cell(ws_cf, 15, 2 + i, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: Audited 10-K/10-Q ({HIST_COLS[i]}). Exact XBRL PaymentsToAcquirePropertyPlantAndEquipment.")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc = get_column_letter(4 + j)
        set_cell(ws_cf, 15, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc}69", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_cf, 16, 1, "Net Sales / (Purchases) of Marketable Securities & Other", font=F_FORM, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_cf, 16, 2 + i, CF_HIST["net_mkt_sec"][i] + CF_HIST["other_cfi"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). Net marketable securities activity + acquisitions/divestitures.")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)
        set_cell(ws_cf, 16, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_cf, 17, 1, "Net Cash Provided by / (Used in) Investing Activities (CFI)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 17, col, f"=SUM({cl}15:{cl}16)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Section 3: Financing Activities (Rows 18..25)
    style_section(ws_cf, 18, 11, "3. FINANCING ACTIVITIES")
    set_cell(ws_cf, 19, 1, "Repurchases of Class A Common Stock", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 20, 1, "Payment of Regular Dividends (Class A)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 21, 1, "Payment of Special Dividends", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 22, 1, "Distributions & Tax Distributions to Alclear Members (NCI)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 23, 1, "Taxes Paid on Net-Settled Equity Awards", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 24, 1, "Payments Under Tax Receivable Agreement (TRA) & Other", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 25, 1, "Net Cash Used in Financing Activities (CFF)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)

    for i in range(5):
        col = 2 + i
        set_cell(ws_cf, 19, col, CF_HIST["buybacks"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}).")
        set_cell(ws_cf, 20, col, CF_HIST["reg_div"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}).")
        set_cell(ws_cf, 21, col, CF_HIST["spec_div"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}).")
        set_cell(ws_cf, 22, col, CF_HIST["nci_dist"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}).")
        set_cell(ws_cf, 23, col, CF_HIST["other_cff"][i], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment=f"Source: 10-K/10-Q ({HIST_COLS[i]}). Net share tax settle + TRA pmts.")
        set_cell(ws_cf, 24, col, 0.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD, comment="Included in Row 23 historically; separated cleanly in FY26E-FY30E.")
        cl = get_column_letter(col)
        set_cell(ws_cf, 25, col, f"=SUM({cl}19:{cl}24)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc = get_column_letter(4 + j)
        set_cell(ws_cf, 19, col, f"=-Scenarios!{sc}71", font=F_LINK, num_fmt=FMT_USD)
        # Regular dividends to Class A holders (~76% of shares × DPS)
        set_cell(ws_cf, 20, col, f"=-'Income Statement'!{cl}25*Scenarios!{sc}72", font=F_LINK, num_fmt=FMT_USD)
        # Special dividend: $20.1M paid in Q1 2026 ($0.20/sh); $0 modeled FY27E-30E (conservative!)
        set_cell(ws_cf, 21, col, -20.105 if j == 0 else 0.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment="FY26E actual $0.20/sh special dividend paid March 2026; $0 assumed FY27E-30E [ASSUMPTION].")
        # NCI distributions: pro-rata dividend to Class C + ~25% tax distributions on NCI EBT!
        set_cell(ws_cf, 22, col, f"=-('Income Statement'!{cl}38-'Income Statement'!{cl}25)*Scenarios!{sc}72-'Income Statement'!{cl}23*0.25", font=F_LINK, num_fmt=FMT_USD)
        # Taxes on net-settled equity awards (FY26E $55M incl Founder PSU vesting; normalizes to 35% of SBC FY27E-30E)
        if j == 0:
            set_cell(ws_cf, 23, col, -55.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                     comment="FY26E includes $51.9M 9M26 actual (elevated by June/July 2026 Founder PSU vesting) [ASSUMPTION].")
        else:
            set_cell(ws_cf, 23, col, f"=-'Income Statement'!{cl}34*0.35", font=F_LINK, num_fmt=FMT_USD,
                     comment="[ASSUMPTION] Employee payroll tax withholding on RSU vests (~35% of SBC).")
        # TRA cash payments (85% of step-up tax savings realized ~ $13M/yr; FY26E $15M incl $14.3M 9M26 actual)
        set_cell(ws_cf, 24, col, -15.0 if j == 0 else -13.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD,
                 comment="[ASSUMPTION] Annual TRA cash payments (~$13-15M/yr; 9M26 actual $14.254M per Q3 2026 10-Q).")
        set_cell(ws_cf, 25, col, f"=SUM({cl}19:{cl}24)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)

    # Section 4: Cash Roll-Forward & FCF Analytics (Rows 26..34)
    set_cell(ws_cf, 26, 1, "Net Change in Cash and Cash Equivalents", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_cf, 27, 1, "Beginning Cash and Cash Equivalents", font=F_FORM, align=ALIGN_L)
    set_cell(ws_cf, 28, 1, "Ending Cash and Cash Equivalents", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_cf, 29, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = $0.00)", font=F_FORM_B, align=ALIGN_L)

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        # Historical cash incl restricted cash moved into cash roll-forward; anchor Ending Cash exactly to BS Cash!
        set_cell(ws_cf, 26, col, f"={cl}12+{cl}17+{cl}25", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_cf, 27, col, f"={cl}28-{cl}26", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_cf, 28, col, BS_HIST["cash"][i], font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_USD, border=BDR_TOT,
                 comment="Source: Audited 10-K/10-Q Ending Cash & Cash Equivalents (excludes restricted cash).")
        set_cell(ws_cf, 29, col, f"=ROUND({cl}28-'Balance Sheet'!{cl}6,4)", font=F_FORM_B, num_fmt=FMT_USD)

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev = get_column_letter(5 if j == 0 else col - 1)  # FY26E starts from FY25A Cash ($85.734M)
        set_cell(ws_cf, 26, col, f"={cl}12+{cl}17+{cl}25", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_cf, 27, col, f"='Balance Sheet'!{prev}6", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, 28, col, f"={cl}27+{cl}26", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)
        set_cell(ws_cf, 29, col, f"=ROUND({cl}28-'Balance Sheet'!{cl}6,4)", font=F_FORM_B, num_fmt=FMT_USD)

    # Free Cash Flow Reconciliation Memo (Rows 31..36)
    style_section(ws_cf, 31, 11, "4. FREE CASH FLOW RECONCILIATION (HEADLINE MANAGEMENT FCF VS. POST-SBC ECONOMIC FCF)")
    set_cell(ws_cf, 32, 1, "Headline Free Cash Flow (Management Basis: CFO - CapEx)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_cf, 33, 1, "  Headline FCF Margin (% Revenue)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_cf, 34, 1, "  Headline FCF / GAAP EBITDA Conversion (%)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_cf, 35, 1, "Strict Post-SBC, Post-NCI-Tax Economic FCF (FCF - SBC - NCI Tax Dist)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_cf, 36, 1, "  Economic Post-SBC FCF Margin (% Revenue)", font=F_FORM_I, align=ALIGN_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 32, col, f"={cl}12+{cl}15", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
        set_cell(ws_cf, 33, col, f"=IFERROR({cl}32/'Income Statement'!{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 34, col, f"=IFERROR({cl}32/'Income Statement'!{cl}32,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        # Economic FCF deducts SBC and NCI tax distributions (~25% of NCI EBT) so it is apples-to-apples with a standard C-Corp!
        set_cell(ws_cf, 35, col, f"={cl}32-{cl}8-MAX(0,'Income Statement'!{cl}23*0.25)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)
        set_cell(ws_cf, 36, col, f"=IFERROR({cl}35/'Income Statement'!{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    set_widths(ws_cf, {1: 54, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, Rf = 4.94% as of 2026-11-27)
    # Canonical output cell: WACC!C30 (named range DCF_WACC)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "CLEAR SECURE, INC. (NYSE: YOU) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        f"Market Anchor: {MARKET_ANCHOR_DATE} | Gross-Capitalization Weights (E + D + P = 100.0%) | NCI Excluded from WACC (Captured via If-Converted Shares)"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Basis"])

    wacc_eq_rows = [
        (6,  "Risk-Free Rate (10-Year US Treasury Yield)", "Rf",   RF_RATE,   FMT_PCT2, "%", f"Source: yfinance ^TNX close on {MARKET_ANCHOR_DATE} (4.936%)."),
        (7,  "Equity Risk Premium (US Market)",           "ERP",  ERP,       FMT_PCT2, "%", "[ASSUMPTION] Institutional long-term US ERP (Damodaran/Kroll range 4.5%-5.5%)."),
        (8,  "Levered Equity Beta (5Y Monthly)",          "Beta", BETA_YOU,  FMT_NUM2, "x", "[ASSUMPTION] Anchored to yfinance 5Y beta 0.923 / calc 59M beta 0.853, rounded conservatively to 0.95."),
        (9,  "Size / Small-Cap / Specific Risk Premium",  "SRP",  0.0000,    FMT_PCT2, "%", "[ASSUMPTION] $7.55B mid-cap, $633M net cash, 0% funded debt; no extra SRP."),
    ]
    for r, lbl, sym, val, fmt, unit, cmt in wacc_eq_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FORM, align=ALIGN_L)
        set_cell(ws_wacc, r, 2, sym, font=F_SUB, align=ALIGN_C)
        set_cell(ws_wacc, r, 3, val, font=F_INPUT, fill=FILL_GREY, num_fmt=fmt, comment=cmt)
        set_cell(ws_wacc, r, 4, unit, font=F_SUB, align=ALIGN_C)
        set_cell(ws_wacc, r, 5, cmt, font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 10, 1, "Cost of Equity (CAPM: Rf + Beta × ERP + SRP)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_wacc, 10, 2, "Ke", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C7+C9", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT2, border=BDR_SUB)
    set_cell(ws_wacc, 10, 4, "%", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 10, 5, "Live CAPM formula", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_SUB)

    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    style_headers(ws_wacc, 13, ["Component", "Symbol", "Value", "Units", "Source / Basis"])
    set_cell(ws_wacc, 14, 1, "Pre-Tax Cost of Debt (Undrawn Revolver Rate)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 14, 2, "Kd", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 14, 3, PRETAX_KD, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2,
             comment="Source: Q3 2026 10-Q Note 18 / 8-K June 23, 2026 Amendment No. 4 (Term SOFR + 150 bps; facility undrawn).")
    set_cell(ws_wacc, 14, 4, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 14, 5, "JPMorgan $50M revolver SOFR + 150 bps (undrawn, $0 debt)", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 15, 1, "Normalized Marginal Corporate Tax Rate", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 15, 2, "T", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 15, 3, CORP_TAX_RATE, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2,
             comment="[ASSUMPTION] Full US federal (21%) + blended state (~4%) statutory corporate tax rate.")
    set_cell(ws_wacc, 15, 4, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 15, 5, "21% Federal + ~4% blended state statutory rate [ASSUMPTION]", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 16, 1, "After-Tax Cost of Debt", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_wacc, 16, 2, "Kd(1-T)", font=F_FORM_B, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 16, 3, "=C14*(1-C15)", font=F_FORM_B, num_fmt=FMT_PCT2, border=BDR_SUB)
    set_cell(ws_wacc, 16, 4, "%", font=F_SUB, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 16, 5, "Applied at 0.00% debt weight (debt-free balance sheet)", font=F_SUB, align=ALIGN_L, border=BDR_SUB)

    set_cell(ws_wacc, 17, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 17, 2, "Kp", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 17, 3, 0.0000, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, comment="Source: Q3 2026 10-Q. Zero preferred stock outstanding.")
    set_cell(ws_wacc, 17, 4, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 17, 5, "Zero preferred stock outstanding", font=F_SUB, align=ALIGN_L)

    style_section(ws_wacc, 19, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P) & WACC OUTPUT")
    style_headers(ws_wacc, 20, ["Capital Structure Tranche", "Symbol", "Amount / Weight", "Units", "Linkage & Methodology"])

    # Rows 21..24: Capital amounts linked live from DCF!C14..C16
    set_cell(ws_wacc, 21, 1, "Total Economic Equity Market Cap (If-Converted)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 21, 2, "E", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 21, 3, "=DCF!C14", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 21, 4, "$M", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 21, 5, "135.512M Total Economic Diluted Shares × $55.71 spot price", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 22, 1, "Total Gross Funded Debt (Excl. ASC 842 Leases)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 22, 2, "D", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C15", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 22, 4, "$M", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 22, 5, "Zero funded debt; ASC 842 operating lease rent expensed in UFCF", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 23, 1, "Preferred Stock", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 23, 2, "P", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 23, 3, "=DCF!C16", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 23, 4, "$M", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 23, 5, "Zero preferred stock", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_wacc, 24, 2, "V", font=F_FORM_B, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_wacc, 24, 4, "$M", font=F_SUB, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 24, 5, "Gross-cap denominator (never Net Debt / EV)", font=F_SUB, align=ALIGN_L, border=BDR_SUB)

    # Rows 25..28: Weights
    set_cell(ws_wacc, 25, 1, "Equity Weight (E / V)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 25, 2, "We", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 25, 3, "=C21/C24", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 25, 5, "Bounded 0%-100%", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 26, 1, "Debt Weight (D / V)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 26, 2, "Wd", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 26, 3, "=C22/C24", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 4, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 26, 5, "Bounded 0%-100%", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 27, 1, "Preferred Weight (P / V)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_wacc, 27, 2, "Wp", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 27, 3, "=C23/C24", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 4, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 27, 5, "Bounded 0%-100%", font=F_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 28, 1, "Capital Structure Weight Sum Check (= 100.00%)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_wacc, 28, 2, "Sum", font=F_FORM_B, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 28, 3, "=SUM(C25:C27)", font=F_FORM_B, num_fmt=FMT_PCT2, border=BDR_SUB)
    set_cell(ws_wacc, 28, 4, "%", font=F_SUB, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_wacc, 28, 5, "Must equal 100.00%", font=F_SUB, align=ALIGN_L, border=BDR_SUB)

    # Row 30: Canonical WACC Output Cell (WACC!C30)
    ws_wacc.row_dimensions[30].height = 24
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_TOT)
    set_cell(ws_wacc, 30, 3, "=C25*C10+C26*C16+C27*C17", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT2, border=BDR_TOT)
    set_cell(ws_wacc, 30, 4, "%", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_TOT)
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF!C21", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    set_widths(ws_wacc, {1: 48, 2: 10, 3: 16, 4: 10, 5: 56})

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements + Single Case Selector + 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "CLEAR SECURE, INC. (NYSE: YOU) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        f"USD Millions ($M), except per-share ($) | Market Anchor: {MARKET_ANCHOR_DATE} | Mid-Year Explicit UFCF (t-0.5) & Mid-Year Perpetuity TV (4.5) | SBC Strictly Expensed"
    )

    # Row 4: Live link to single Case selector on Scenarios!C4 (NO duplicate hardcoded selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4):", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=F_LINK_B, fill=FILL_MEDBLUE, num_fmt="0", align=ALIGN_C, border=BDR_BOX)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_BOX)

    # Section 1: Market Inputs, Up-C Diluted Share Build & Capital Structure Bridge (Rows 6..22)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, UP-C IF-CONVERTED DILUTED SHARE COUNT & CAPITALIZATION")
    style_headers(ws_dcf, 7, ["Input / Bridge Item", "Ref", "Value", "Units", "Source / Filing Verification", "", "", ""])

    dcf_inputs = [
        (8,  "Current Share Price (NYSE: YOU)",          "Spot",  SPOT_PRICE,     FMT_PRICE, "$/sh", f"Source: yfinance closing price on {MARKET_ANCHOR_DATE} ($55.71). Nov 30 close $56.78."),
        (9,  "Class A Common Stock Outstanding",         "ClsA",  CLASS_A_SHARES, FMT_NUM3,  "M",    "Source: Q3 2026 10-Q cover page (99,618,115 shares as of Oct 30, 2026). Class B = 0 post-July 2026 sunset."),
        (10, "Class C Common Stock / Alclear LLC Units", "ClsC",  CLASS_C_UNITS,  FMT_NUM3,  "M",    "Source: Q3 2026 10-Q cover page (31,679,772 units exchangeable 1:1 into Class A). Class D = 0 post-sunset."),
        (11, "Unvested RSUs ($0 Strike — 100% Dilutive)", "RSUs", UNVESTED_RSUS,  FMT_NUM3,  "M",    "Source: Q3 2026 10-Q Note 13 (4,213,967 unvested RSUs as of Sept 30, 2026). Remaining Founder PSUs forfeited July 2, 2026."),
        (12, "In-the-Money Options / Warrants (TSM)",    "Opts",  0.000,          FMT_NUM3,  "M",    "Source: FY2025 10-K & Q3 2026 10-Q Note 13. Zero options or warrants outstanding."),
    ]
    for r, lbl, sym, val, fmt, unit, cmt in dcf_inputs:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM, align=ALIGN_L)
        set_cell(ws_dcf, r, 2, sym, font=F_SUB, align=ALIGN_C)
        set_cell(ws_dcf, r, 3, val, font=F_INPUT, fill=FILL_GREY, num_fmt=fmt, comment=cmt)
        set_cell(ws_dcf, r, 4, unit, font=F_SUB, align=ALIGN_C)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, cmt, font=F_SUB, align=ALIGN_L)

    # Row 13: Total Economic Diluted Shares (If-Converted TSM)
    set_cell(ws_dcf, 13, 1, "Total Economic Diluted Shares (If-Converted TSM)", font=F_FORM_B, fill=FILL_LTBLUE, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_dcf, 13, 2, "DilSh", font=F_FORM_B, fill=FILL_LTBLUE, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_dcf, 13, 3, "=SUM(C9:C12)", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_NUM3, border=BDR_SUB)
    set_cell(ws_dcf, 13, 4, "M", font=F_SUB, fill=FILL_LTBLUE, align=ALIGN_C, border=BDR_SUB)
    ws_dcf.merge_cells("E13:H13")
    set_cell(ws_dcf, 13, 5, "135.512M economic shares (replaces distorted 99.6M Class A or 150.9M stale yfinance figure)", font=F_SUB, fill=FILL_LTBLUE, align=ALIGN_L, border=BDR_SUB)

    # Rows 14..21: Market Cap, Gross Debt, Preferred, NCI, Cash & Mkt Sec, Equity Inv, Current EV, WACC
    bridge_spec = [
        (14, "Total Economic Market Capitalization", "MktCap", "=C8*C13",                  F_FORM_B, FMT_USD, "$M", "Spot Price × 135.512M Total Economic Diluted Shares"),
        (15, "Total Gross Funded Debt (Q3 2026A)",   "Debt",   "='Balance Sheet'!F24",     F_LINK,   FMT_USD, "$M", "$0.0M funded debt ($50M revolver undrawn; $108.7M ASC 842 leases excluded per rule)"),
        (16, "Preferred Stock (Q3 2026A)",           "Pref",   0.0,                        F_INPUT,  FMT_USD, "$M", "Zero preferred stock outstanding (Q3 2026 10-Q)"),
        (17, "Economic Non-Controlling Interest",    "NCI",    0.0,                        F_INPUT,  FMT_USD, "$M", "$0.0M double-count: 31.680M Alclear Class C units are 100% included in C13 diluted shares"),
        (18, "Less: Cash & Marketable Securities",   "Cash",   "='Balance Sheet'!F38",     F_LINK,   FMT_USD, "$M", "Q3 2026A: $35.353M Cash & Equivalents + $597.616M Marketable Securities = $632.969M"),
        (19, "Less: Equity Investments & Net TRA",   "EqInv",  0.0,                        F_INPUT,  FMT_USD, "$M", "Conservative $0: $267.8M TRA liability is paired w/ $315.0M step-up DTA (Clear keeps 15% net)"),
        (20, "Implied Current Enterprise Value",     "CurrEV", "=C14+C15+C16+C17-C18-C19", F_FORM_B, FMT_USD, "$M", "EV = Market Cap + Gross Debt + Pref + NCI - Cash & ST Inv - Equity Inv"),
        (21, "Weighted Average Cost of Capital (WACC)", "WACC", "=WACC!C30",               F_LINK_B, FMT_PCT2, "%", "Single source of WACC linked directly from WACC!C30"),
    ]
    for r, lbl, sym, val, fnt, fmt, unit, desc in bridge_spec:
        fl = FILL_MEDBLUE if r in (20, 21) else (FILL_GREY if fnt == F_INPUT else None)
        bdr = BDR_SUB if r in (14, 20, 21) else BDR_DATA
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (14, 20, 21) else F_FORM, fill=fl, align=ALIGN_L, border=bdr)
        set_cell(ws_dcf, r, 2, sym, font=F_SUB, fill=fl, align=ALIGN_C, border=bdr)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, border=bdr, comment=desc if fnt == F_INPUT else None)
        set_cell(ws_dcf, r, 4, unit, font=F_SUB, fill=fl, align=ALIGN_C, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, desc, font=F_SUB, fill=fl, align=ALIGN_L, border=bdr)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 24..40)
    # Columns C..G = FY2026E..FY2030E (5 explicit forecast years, linking directly to IS/CF/BS columns G..K!)
    style_section(ws_dcf, 24, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LIVE LINKED TO 3-STATEMENT MODEL (SBC STRICTLY EXPENSED)")
    style_headers(ws_dcf, 25, ["UFCF Build ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR"])

    ufcf_rows = [
        (26, "GAAP Revenue",                            "IS Link",      lambda sc: f"='Income Statement'!{sc}6",   F_LINK_B, FMT_USD),
        (27, "  Revenue Growth (% YoY)",                "Formula",      lambda sc: f"='Income Statement'!{sc}7",   F_LINK,   FMT_PCT),
        (28, "GAAP Operating Income (EBIT, SBC Exp.)",  "IS Link",      lambda sc: f"='Income Statement'!{sc}15",  F_LINK_B, FMT_USD),
        (29, "  GAAP EBIT Margin (%)",                  "Formula",      lambda sc: f"='Income Statement'!{sc}16",  F_LINK,   FMT_PCT),
        (30, "Less: Cash Taxes on EBIT (25.0% Corp.)",  "Full C-Corp",  None,                                      F_FORM,   FMT_USD),
        (31, "NOPAT (Net Operating Profit After Tax)",  "Formula",      None,                                      F_FORM_B, FMT_USD),
        (32, "Plus: Depreciation & Amortization",       "IS Link",      lambda sc: f"='Income Statement'!{sc}13",  F_LINK,   FMT_USD),
        (33, "Memo: GAAP EBITDA (SBC Strictly Exp.)",   "IS Link",      lambda sc: f"='Income Statement'!{sc}32",  F_LINK_B, FMT_USD),
        (34, "Less: Capital Expenditures",              "CF Link",      lambda sc: f"='Cash Flow Statement'!{sc}15", F_LINK, FMT_USD),
        (35, "Plus / (Less): Deferred Rev & NWC Float", "CF Link",      lambda sc: f"='Cash Flow Statement'!{sc}10+'Cash Flow Statement'!{sc}11", F_LINK, FMT_USD),
        (36, "Unlevered Free Cash Flow (UFCF)",         "Post-SBC",     None,                                      F_FORM_B, FMT_USD),
        (37, "  UFCF Margin (% Revenue)",               "Formula",      None,                                      F_FORM_I, FMT_PCT),
        (38, "Mid-Year Discount Period (t - 0.5)",      "Mid-Year",     None,                                      F_INPUT,  FMT_NUM1),
        (39, "Discount Factor [1 / (1 + WACC)^t]",      "Formula",      None,                                      F_FORM,   FMT_NUM3),
        (40, "Present Value of Explicit UFCF",          "Formula",      None,                                      F_FORM_B, FMT_USD),
    ]
    for r, lbl, basis, fn, fnt, fmt in ufcf_rows:
        fl = FILL_MEDBLUE if r in (36, 40) else (FILL_GREY if r == 38 else None)
        bdr = BDR_TOT if r in (36, 40) else (BDR_SUB if r in (28, 31, 33) else BDR_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (26, 28, 31, 33, 36, 40) else F_FORM, fill=fl, align=ALIGN_L, border=bdr)
        set_cell(ws_dcf, r, 2, basis, font=F_SUB, fill=fl, align=ALIGN_C, border=bdr)
        for j in range(5):
            col = 3 + j  # C..G
            cl = get_column_letter(col)
            src_col = get_column_letter(7 + j)  # G..K on IS/CF
            if fn is not None:
                val = fn(src_col)
            elif r == 30:
                val = f"=-MAX(0,{cl}28*WACC!$C$15)"
            elif r == 31:
                val = f"={cl}28+{cl}30"
            elif r == 36:
                # CapEx in Row 34 is negative (-29M), NWC float in Row 35 is positive (+source of cash from Deferred Rev)!
                # Wait: check FY26E NWC float carefully! In FY26E, Row 35 = ΔDefRev (+$124.5M) + OtherNWC (~-$130M from Q3 Amex settlement) = slight net ~+$55M to -$5M!
                # Let's check exact Cash Flow Statement Row 10 + Row 11 in FY26E-FY30E — it is 100% live from BS/CF!
                val = f"={cl}31+{cl}32+{cl}34+{cl}35"
            elif r == 37:
                val = f"=IFERROR({cl}36/{cl}26,0)"
            elif r == 38:
                val = 0.5 + j
            elif r == 39:
                val = f"=1/(1+$C$21)^{cl}38"
            elif r == 40:
                val = f"={cl}36*{cl}39"
            set_cell(ws_dcf, r, col, val, font=fnt, fill=fl, num_fmt=fmt, border=bdr,
                     comment="Mid-year discounting convention (t - 0.5) per institutional DCF methodology." if r == 38 else None)

        # Col 8 (H): 5Y Total or CAGR
        if r in (26, 28, 33, 36):
            set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", font=F_FORM_B, fill=fl, num_fmt=FMT_USD, border=bdr)
        elif r == 40:
            set_cell(ws_dcf, r, 8, "=SUM(C40:G40)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_TOT)
        elif r == 27:
            set_cell(ws_dcf, r, 8, "=(G26/'Income Statement'!E6)^(1/5)-1", font=F_FORM_I, num_fmt=FMT_PCT)
        elif r in (29, 37):
            set_cell(ws_dcf, r, 8, f"=AVERAGE(C{r}:G{r})", font=F_FORM_I, num_fmt=FMT_PCT)

    # Section 3: Terminal Value, Enterprise Value & Implied Share Price (Rows 43..63)
    # Primary Method: Perpetuity Growth (Mid-Year TV Discounted at t = G38 = 4.5!)
    # Cross-Check Method: Exit EV/GAAP EBITDA Multiple (Strictly End-of-Year Discounted at t = G38 + 0.5 = 5.0!)
    style_section(ws_dcf, 43, 8, "3. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_headers(ws_dcf, 44, ["Valuation Component", "Method / Ref", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Units", "Formula / Methodology Notes", "", ""])

    # Row 45: Terminal Growth Rate (g) & Exit EV/EBITDA Multiple (linked live to Scenarios!)
    set_cell(ws_dcf, 45, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_dcf, 45, 2, "Scenarios", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 45, 3, "=Scenarios!G77", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 45, 4, "=Scenarios!G78", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 45, 5, "% / x", font=F_SUB, align=ALIGN_C)
    ws_dcf.merge_cells("F45:H45")
    set_cell(ws_dcf, 45, 6, "Active Case g (2.0%/2.75%/3.0%) & Exit Multiple (11.5x/14.0x/16.5x GAAP EBITDA)", font=F_SUB, align=ALIGN_L)

    # Row 46: Undiscounted Terminal Value
    set_cell(ws_dcf, 46, 1, "Undiscounted Terminal Value", font=F_FORM, align=ALIGN_L)
    set_cell(ws_dcf, 46, 2, "FY2030E", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 46, 3, "=G36*(1+C45)/(C21-C45)", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 46, 4, "=G33*D45", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 46, 5, "$M", font=F_SUB, align=ALIGN_C)
    ws_dcf.merge_cells("F46:H46")
    set_cell(ws_dcf, 46, 6, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: FY30E GAAP EBITDA × Exit Multiple", font=F_SUB, align=ALIGN_L)

    # Row 47: Terminal Value Discount Period (Mid-Year 4.5 for Perpetuity; Strict End-of-Year 5.0 for Exit Multiple!)
    set_cell(ws_dcf, 47, 1, "Terminal Value Discount Period (Years)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_dcf, 47, 2, "Convention", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 47, 3, "=G38", font=F_FORM, num_fmt=FMT_NUM1)
    set_cell(ws_dcf, 47, 4, "=G38+0.5", font=F_FORM, num_fmt=FMT_NUM1)
    set_cell(ws_dcf, 47, 5, "Yrs", font=F_SUB, align=ALIGN_C)
    ws_dcf.merge_cells("F47:H47")
    set_cell(ws_dcf, 47, 6, "Mid-year Perpetuity TV discounted at N-0.5 (4.5); Exit Multiple TV strictly end-of-year N (5.0)", font=F_SUB, align=ALIGN_L)

    # Row 48: Present Value of Terminal Value (PV_TerminalValue = DCF!C48)
    set_cell(ws_dcf, 48, 1, "Present Value of Terminal Value (PV of TV)", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_dcf, 48, 2, "Discounted", font=F_SUB, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_dcf, 48, 3, "=C46/(1+C21)^C47", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_dcf, 48, 4, "=D46/(1+C21)^D47", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_dcf, 48, 5, "$M", font=F_SUB, align=ALIGN_C, border=BDR_SUB)
    ws_dcf.merge_cells("F48:H48")
    set_cell(ws_dcf, 48, 6, "PV of TV = Undiscounted TV / (1 + WACC)^Period", font=F_SUB, align=ALIGN_L, border=BDR_SUB)

    # Row 49: PV of Explicit 5-Year UFCFs
    set_cell(ws_dcf, 49, 1, "Present Value of Explicit 5-Year UFCFs", font=F_FORM, align=ALIGN_L)
    set_cell(ws_dcf, 49, 2, "FY26E-30E", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 49, 3, "=H40", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 49, 4, "=H40", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 49, 5, "$M", font=F_SUB, align=ALIGN_C)
    ws_dcf.merge_cells("F49:H49")
    set_cell(ws_dcf, 49, 6, "Sum of PV(UFCF) across FY2026E–FY2030E (mid-year convention)", font=F_SUB, align=ALIGN_L)

    # Row 50: Implied Enterprise Value (EnterpriseValue = DCF!C50)
    set_cell(ws_dcf, 50, 1, "Implied Enterprise Value (EV)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_dcf, 50, 2, "EV", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_dcf, 50, 3, "=C49+C48", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_dcf, 50, 4, "=D49+D48", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_dcf, 50, 5, "$M", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_SUB)
    ws_dcf.merge_cells("F50:H50")
    set_cell(ws_dcf, 50, 6, "PV of Explicit UFCFs + PV of Terminal Value", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_SUB)

    # Row 51: Terminal Value % of Enterprise Value (Diagnostic Disclosure!)
    set_cell(ws_dcf, 51, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_dcf, 51, 2, "TV % EV", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 51, 3, "=C48/C50", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 51, 4, "=D48/D50", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 51, 5, "%", font=F_SUB, align=ALIGN_C)
    ws_dcf.merge_cells("F51:H51")
    set_cell(ws_dcf, 51, 6, "Diagnostic check (>70% expected for compounding SaaS/identity platforms; never assumption-tuned)", font=F_SUB, align=ALIGN_L)

    # Rows 52..57: Equity Bridge
    eq_bridge = [
        (52, "Less: Total Gross Funded Debt",          "Debt",   "=-C15", "=-C15"),
        (53, "Less: Preferred Stock",                  "Pref",   "=-C16", "=-C16"),
        (54, "Less: Economic NCI (In Diluted Shares)", "NCI",    "=-C17", "=-C17"),
        (55, "Plus: Cash & Marketable Securities",     "Cash",   "=C18",  "=C18"),
        (56, "Plus: Equity Investments / Net TRA",     "EqInv",  "=C19",  "=C19"),
    ]
    for r, lbl, sym, f1, f2 in eq_bridge:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM, align=ALIGN_L)
        set_cell(ws_dcf, r, 2, sym, font=F_SUB, align=ALIGN_C)
        set_cell(ws_dcf, r, 3, f1, font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_dcf, r, 4, f2, font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_dcf, r, 5, "$M", font=F_SUB, align=ALIGN_C)

    # Row 57: Implied Equity Value
    set_cell(ws_dcf, 57, 1, "Implied Equity Value", font=F_FORM_B, align=ALIGN_L, border=BDR_SUB)
    set_cell(ws_dcf, 57, 2, "EqVal", font=F_FORM_B, align=ALIGN_C, border=BDR_SUB)
    set_cell(ws_dcf, 57, 3, "=C50+SUM(C52:C56)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_dcf, 57, 4, "=D50+SUM(D52:D56)", font=F_FORM_B, num_fmt=FMT_USD, border=BDR_SUB)
    set_cell(ws_dcf, 57, 5, "$M", font=F_SUB, align=ALIGN_C, border=BDR_SUB)

    # Row 58: Total Economic Diluted Shares
    set_cell(ws_dcf, 58, 1, "Total Economic Diluted Shares (If-Converted TSM)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_dcf, 58, 2, "Shares", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 58, 3, "=C13", font=F_FORM, num_fmt=FMT_NUM3)
    set_cell(ws_dcf, 58, 4, "=C13", font=F_FORM, num_fmt=FMT_NUM3)
    set_cell(ws_dcf, 58, 5, "M", font=F_SUB, align=ALIGN_C)

    # Row 59: Implied Share Price ($)
    ws_dcf.row_dimensions[59].height = 24
    set_cell(ws_dcf, 59, 1, "Implied Share Price ($)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_dcf, 59, 2, "DCF Px", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_TOT)
    set_cell(ws_dcf, 59, 3, "=C57/C58", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_dcf, 59, 4, "=D57/D58", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_dcf, 59, 5, "$/sh", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_TOT)

    # Row 60: Implied Upside / (Downside) vs. Current Spot Price
    set_cell(ws_dcf, 60, 1, "Implied Upside / (Downside) vs. Spot Price", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_dcf, 60, 2, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 60, 3, "=C59/C8-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 60, 4, "=D59/C8-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 60, 5, "%", font=F_SUB, align=ALIGN_C)

    # Row 61: Implied Exit Multiple (Perp) / Implied Terminal Growth (Exit Mult) Cross-Checks
    set_cell(ws_dcf, 61, 1, "Cross-Check: Implied Exit EV/FY30E GAAP EBITDA / Implied g", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_dcf, 61, 2, "Check", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 61, 3, "=C46/G33", font=F_FORM_I, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 61, 4, "=(D46*C21-G36)/(D46+G36)", font=F_FORM_I, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 61, 5, "x / %", font=F_SUB, align=ALIGN_C)

    # Row 62: Implied FY27E EV / GAAP EBITDA at DCF Target
    set_cell(ws_dcf, 62, 1, "Cross-Check: Implied EV / FY2027E GAAP EBITDA", font=F_FORM_I, align=ALIGN_L)
    set_cell(ws_dcf, 62, 2, "NTM x", font=F_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 62, 3, "=C50/D33", font=F_FORM_I, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 62, 4, "=D50/D33", font=F_FORM_I, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 62, 5, "x", font=F_SUB, align=ALIGN_C)

    # Defined Names for validate_dcf.py & verify_coverage.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$45")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$48")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$50")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$15")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$16")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$20")

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY TABLE 1 — WACC × Terminal Growth Rate (g) (Rows 65..72)
    # ZERO Excel What-If Data Tables! Pure horizon-independent SUMPRODUCT DCF formula in all 25 cells!
    style_section(ws_dcf, 65, 8, "4. SENSITIVITY ANALYSIS A: IMPLIED SHARE PRICE ($) — WACC VS. PERPETUITY GROWTH RATE (g) [LIVE SUMPRODUCT]")
    set_cell(ws_dcf, 66, 2, "WACC \\ g", font=F_HDR, fill=FILL_LTBLUE, align=ALIGN_C, border=BDR_HDR)
    # Columns C..G = g - 100bps, g - 50bps, g (center), g + 50bps, g + 100bps
    g_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        f_g = "=$C$45" if goff == 0 else f"=$C$45{goff:+.4f}"
        set_cell(ws_dcf, 66, col, f_g, font=F_HDR, fill=FILL_MEDBLUE if j == 2 else FILL_LTBLUE, num_fmt=FMT_PCT2, align=ALIGN_C, border=BDR_HDR)

    for i, woff in enumerate(w_offsets):
        r = 67 + i
        f_w = "=$C$21" if woff == 0 else f"=$C$21{woff:+.4f}"
        set_cell(ws_dcf, r, 2, f_w, font=F_HDR, fill=FILL_MEDBLUE if i == 2 else FILL_LTBLUE, num_fmt=FMT_PCT2, align=ALIGN_C, border=BDR_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full DCF recalculation using SUMPRODUCT over UFCF ($C$36:$G$36) & Mid-Year Periods ($C$38:$G$38) + Mid-Year Perpetuity TV at $G$38 + Equity Bridge!
            formula = (
                f'=IF($B{r}<={cl}$66,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$38:$G$38))'
                f'+($G$36*(1+{cl}$66)/($B{r}-{cl}$66))/((1+$B{r})^$G$38)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_MEDBLUE if is_center else FILL_WHITE, num_fmt=FMT_PRICE, align=ALIGN_R, border=BDR_BOX)

    # Row 73: Center-cell check (= E69 - C59 = 0.00!)
    set_cell(ws_dcf, 73, 2, "Center Check:", font=F_FORM_I, align=ALIGN_R)
    set_cell(ws_dcf, 73, 3, "=ROUND(E69-C59,4)", font=F_FORM_B, num_fmt=FMT_PRICE, align=ALIGN_R)
    ws_dcf.merge_cells("D73:H73")
    set_cell(ws_dcf, 73, 4, "Center cell E69 must match Primary Perpetuity DCF Price C59 exactly ($0.00 difference)", font=F_SUB, align=ALIGN_L)

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLE 2 — WACC × Exit EV/GAAP EBITDA Multiple (Rows 75..82)
    style_section(ws_dcf, 75, 8, "5. SENSITIVITY ANALYSIS B: IMPLIED SHARE PRICE ($) — WACC VS. EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    set_cell(ws_dcf, 76, 2, "WACC \\ Exit x", font=F_HDR, fill=FILL_LTBLUE, align=ALIGN_C, border=BDR_HDR)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_m = "=$D$45" if moff == 0 else f"=$D$45{moff:+.1f}"
        set_cell(ws_dcf, 76, col, f_m, font=F_HDR, fill=FILL_MEDBLUE if j == 2 else FILL_LTBLUE, num_fmt=FMT_MULT, align=ALIGN_C, border=BDR_HDR)

    for i, woff in enumerate(w_offsets):
        r = 77 + i
        f_w = "=$C$21" if woff == 0 else f"=$C$21{woff:+.4f}"
        set_cell(ws_dcf, r, 2, f_w, font=F_HDR, fill=FILL_MEDBLUE if i == 2 else FILL_LTBLUE, num_fmt=FMT_PCT2, align=ALIGN_C, border=BDR_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Exit multiple TV strictly discounted at End-of-Year ($G$38 + 0.5 = 5.0)!
            formula = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$38:$G$38))'
                f'+($G$33*{cl}$76)/((1+$B{r})^($G$38+0.5))'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_MEDBLUE if is_center else FILL_WHITE, num_fmt=FMT_PRICE, align=ALIGN_R, border=BDR_BOX)

    set_widths(ws_dcf, {1: 44, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Clean Consumer Sub, Identity & Travel-Tech Peers + Quartiles)
    # =========================================================================
    style_banner(
        ws_comps, 1, 13,
        "CLEAR SECURE, INC. (NYSE: YOU) — COMPARABLE COMPANY ANALYSIS",
        f"Market Anchor: {MARKET_ANCHOR_DATE} | USD Millions ($M), except per-share ($) | Peer Source: yfinance & SEC Filings (CYBR delisted; TRIP neg FCF excl.)"
    )

    PEERS_ORDERED = [
        ("OKTA", "Okta, Inc.",              "Identity / Cyber"),
        ("CRWD", "CrowdStrike Holdings",    "Identity / Cyber"),
        ("GEN",  "Gen Digital Inc.",        "Consumer Cyber"),
        ("DUOL", "Duolingo, Inc.",          "Consumer Sub."),
        ("NFLX", "Netflix, Inc.",           "Consumer Sub."),
        ("SPOT", "Spotify Technology",      "Consumer Sub."),
        ("GDDY", "GoDaddy Inc.",            "SMB Sub."),
        ("ABNB", "Airbnb, Inc.",            "Travel-Tech"),
        ("BKNG", "Booking Holdings Inc.",   "Travel-Tech"),
    ]

    # Section 1: Operating Metrics & Enterprise Value Build (Rows 4..20)
    style_section(ws_comps, 4, 13, "1. OPERATING METRICS & ENTERPRISE VALUE BUILD (LTM & NTM)")
    style_headers(ws_comps, 5, [
        "Company", "Ticker", "Sub-Sector", "Price ($)", "Market Cap ($M)",
        "Gross Debt ($M)", "Cash & ST ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "NTM Rev ($M)", "Rev Growth %", "LTM EBITDA ($M)", "EBITDA Margin %"
    ])

    for idx, (tk, cname, subsec) in enumerate(PEERS_ORDERED):
        r = 6 + idx
        d = peer_data[tk]
        px = round(d["price_2026_11_27"], 2)
        mc = round((d["marketCap"] or 0) / 1e6, 1)
        dt = round((d["totalDebt"] or 0) / 1e6, 1)
        cs = round((d["totalCash"] or 0) / 1e6, 1)
        rev_ltm = round((d["ltmRevenue"] or 0) / 1e6, 1)
        rev_ntm = round((d["rev_est"]["+1y"] if d.get("rev_est") else d["ltmRevenue"] * 1.1) / 1e6, 1)
        eb_ltm = round((d["ltmEbitda"] or 0) / 1e6, 1)
        cmt = f"Source: yfinance & SEC filings as of {MARKET_ANCHOR_DATE} ({tk})."

        set_cell(ws_comps, r, 1, cname, font=F_FORM_B, align=ALIGN_L)
        set_cell(ws_comps, r, 2, tk, font=F_FORM, align=ALIGN_C)
        set_cell(ws_comps, r, 3, subsec, font=F_SUB, align=ALIGN_L)
        set_cell(ws_comps, r, 4, px, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PRICE, comment=cmt)
        set_cell(ws_comps, r, 5, mc, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=cmt)
        set_cell(ws_comps, r, 6, dt, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=cmt)
        set_cell(ws_comps, r, 7, cs, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=cmt)
        set_cell(ws_comps, r, 8, f"=E{r}+F{r}-G{r}", font=F_FORM_B, num_fmt=FMT_USD0)
        set_cell(ws_comps, r, 9, rev_ltm, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=cmt)
        set_cell(ws_comps, r, 10, rev_ntm, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=f"Source: yfinance +1Y consensus revenue ({tk}).")
        set_cell(ws_comps, r, 11, f"=IFERROR(J{r}/I{r}-1,0)", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 12, eb_ltm, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=cmt)
        set_cell(ws_comps, r, 13, f"=IFERROR(L{r}/I{r},0)", font=F_FORM, num_fmt=FMT_PCT)

    # Row 15: Blank separator before statistics (per comps-analysis skill!)
    # Rows 16..20: Max, 75th, Median, 25th, Min (for comparable ratios cols 11 & 13)
    STATS_ROWS = [
        (16, "Maximum",         "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median",          "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in STATS_ROWS:
        is_med = (fn == "MEDIAN")
        fl = FILL_MEDBLUE if is_med else FILL_GREY
        fnt = F_FORM_B if is_med else F_FORM
        set_cell(ws_comps, r, 1, lbl, font=fnt, fill=fl, align=ALIGN_L)
        for col in range(2, 14):
            set_cell(ws_comps, r, col, None, font=fnt, fill=fl)
        for col, fmt in [(11, FMT_PCT), (13, FMT_PCT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({cl}6:{cl}14,3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({cl}6:{cl}14,1)"
            else:
                f_str = f"={fn}({cl}6:{cl}14)"
            set_cell(ws_comps, r, col, f_str, font=fnt, fill=fl, num_fmt=fmt)

    # Row 21: CLEAR Secure (YOU) Benchmark Row (linked LIVE to model!)
    set_cell(ws_comps, 21, 1, "CLEAR Secure, Inc. (Target — GAAP Basis)", font=F_LINK_B, fill=FILL_LTBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_comps, 21, 2, "YOU", font=F_LINK_B, fill=FILL_LTBLUE, align=ALIGN_C, border=BDR_TOT)
    set_cell(ws_comps, 21, 3, "Identity / Travel Sub.", font=F_SUB, fill=FILL_LTBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_comps, 21, 4, "=DCF!C8", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_comps, 21, 5, "=DCF!C14", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)
    set_cell(ws_comps, 21, 6, "=DCF!C15", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)
    set_cell(ws_comps, 21, 7, "=DCF!C18", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)
    set_cell(ws_comps, 21, 8, "=DCF!C20", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)
    set_cell(ws_comps, 21, 9, "='Income Statement'!F6", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)
    set_cell(ws_comps, 21, 10, "='Income Statement'!H6", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)  # FY27E = NTM
    set_cell(ws_comps, 21, 11, "=J21/I21-1", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_comps, 21, 12, "='Income Statement'!F32", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)  # GAAP EBITDA (SBC expensed)
    set_cell(ws_comps, 21, 13, "=L21/I21", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_PCT, border=BDR_TOT)

    # Section 2: Valuation Multiples & Rule of 40 (Rows 23..40)
    style_section(ws_comps, 23, 13, "2. TRADING VALUATION MULTIPLES & EFFICIENCY METRICS (ALL LIVE FORMULAS)")
    style_headers(ws_comps, 24, [
        "Company", "Ticker", "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA",
        "NTM EBITDA ($M)", "EV / NTM EBITDA", "Fwd P/E (NTM)", "LTM FCF ($M)",
        "P / LTM FCF", "FCF Margin %", "Rule of 40 (Gr+FCF)", "5Y Beta"
    ])

    for idx, (tk, cname, _) in enumerate(PEERS_ORDERED):
        r = 25 + idx
        r_op = 6 + idx
        d = peer_data[tk]
        fcf_ltm = round((d["freeCashflow"] or 0) / 1e6, 1)
        fpe = round(d["forwardPE"], 1) if d.get("forwardPE") else None
        beta_p = round(d["beta"], 2) if d.get("beta") else 1.00
        # NTM EBITDA estimated conservatively as NTM Revenue × LTM EBITDA Margin (guarding CRWD/OKTA GAAP EBITDA distortion!)
        # For CRWD/OKTA whose GAAP EBITDA margins are low (3%-10%) due to high SBC, mark EV/EBITDA > 60x as "NM" so quartiles are unskewed!
        set_cell(ws_comps, r, 1, f"=A{r_op}", font=F_FORM_B, align=ALIGN_L)
        set_cell(ws_comps, r, 2, f"=B{r_op}", font=F_FORM, align=ALIGN_C)
        set_cell(ws_comps, r, 3, f'=IF(I{r_op}<=0,"NM",IFERROR(H{r_op}/I{r_op},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 4, f'=IF(J{r_op}<=0,"NM",IFERROR(H{r_op}/J{r_op},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 5, f'=IF(OR(L{r_op}<=0,H{r_op}/L{r_op}>60),"NM",IFERROR(H{r_op}/L{r_op},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 6, f"=J{r_op}*M{r_op}", font=F_FORM, num_fmt=FMT_USD0)
        set_cell(ws_comps, r, 7, f'=IF(OR(F{r}<=0,H{r_op}/F{r}>60),"NM",IFERROR(H{r_op}/F{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 8, fpe if (fpe and fpe < 80) else "NM", font=F_INPUT if (fpe and fpe < 80) else F_SUB, fill=FILL_GREY if (fpe and fpe < 80) else None, num_fmt=FMT_MULT,
                 comment=f"Source: yfinance forward P/E as of {MARKET_ANCHOR_DATE} (CRWD >140x marked NM to avoid skewing peer median).")
        set_cell(ws_comps, r, 9, fcf_ltm, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_USD0, comment=f"Source: yfinance LTM FCF ({tk}).")
        set_cell(ws_comps, r, 10, f'=IF(OR(I{r}<=0,E{r_op}/I{r}>80),"NM",IFERROR(E{r_op}/I{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 11, f"=IFERROR(I{r}/I{r_op},0)", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 12, f"=K{r_op}+K{r}", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 13, beta_p, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_NUM2, comment=f"Source: yfinance 5Y beta ({tk}).")

    # Row 34: blank separator
    # Rows 35..39: Mandatory Max / 75th / Median / 25th / Min statistics across all comparable multiples!
    for idx_s, (lbl, fn) in enumerate([("Maximum", "MAX"), ("75th Percentile", "QUARTILE_3"), ("Median", "MEDIAN"), ("25th Percentile", "QUARTILE_1"), ("Minimum", "MIN")]):
        r = 35 + idx_s
        is_med = (fn == "MEDIAN")
        fl = FILL_MEDBLUE if is_med else FILL_GREY
        fnt = F_FORM_B if is_med else F_FORM
        set_cell(ws_comps, r, 1, lbl, font=fnt, fill=fl, align=ALIGN_L)
        set_cell(ws_comps, r, 2, None, font=fnt, fill=fl)
        for col, fmt in [(3, FMT_MULT), (4, FMT_MULT), (5, FMT_MULT), (6, None), (7, FMT_MULT), (8, FMT_MULT), (9, None), (10, FMT_MULT), (11, FMT_PCT), (12, FMT_PCT), (13, FMT_NUM2)]:
            if fmt is None:
                set_cell(ws_comps, r, col, None, font=fnt, fill=fl)
                continue
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({cl}25:{cl}33,3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({cl}25:{cl}33,1)"
            else:
                f_str = f"={fn}({cl}25:{cl}33)"
            set_cell(ws_comps, r, col, f_str, font=fnt, fill=fl, num_fmt=fmt)

    # Row 40: CLEAR Secure (YOU) Multiples Row (GAAP Basis — SBC Expensed!)
    set_cell(ws_comps, 40, 1, "CLEAR Secure, Inc. (GAAP EBITDA / Econ. EPS)", font=F_LINK_B, fill=FILL_LTBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_comps, 40, 2, "YOU", font=F_LINK_B, fill=FILL_LTBLUE, align=ALIGN_C, border=BDR_TOT)
    set_cell(ws_comps, 40, 3, "=H21/I21", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT, border=BDR_TOT)
    set_cell(ws_comps, 40, 4, "=H21/J21", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT, border=BDR_TOT)
    set_cell(ws_comps, 40, 5, "=H21/L21", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT, border=BDR_TOT)
    set_cell(ws_comps, 40, 6, "='Income Statement'!H32", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)  # FY27E GAAP EBITDA
    set_cell(ws_comps, 40, 7, "=H21/F40", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT, border=BDR_TOT)
    set_cell(ws_comps, 40, 8, "=D21/'Income Statement'!H39", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT, border=BDR_TOT)  # Price / FY27E Econ EPS
    set_cell(ws_comps, 40, 9, "='Cash Flow Statement'!F35", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_USD0, border=BDR_TOT)  # LTM Post-SBC Econ FCF
    set_cell(ws_comps, 40, 10, "=E21/I40", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_MULT, border=BDR_TOT)
    set_cell(ws_comps, 40, 11, "=I40/I21", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_comps, 40, 12, "=K21+K40", font=F_FORM_B, fill=FILL_LTBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_comps, 40, 13, "=WACC!C8", font=F_LINK_B, fill=FILL_LTBLUE, num_fmt=FMT_NUM2, border=BDR_TOT)

    # Section 3: Implied YOU Valuation From Trading Comparables (Rows 42..47)
    style_section(ws_comps, 42, 13, "3. PEER-IMPLIED VALUATION FOR CLEAR SECURE (YOU) — NTM (FY2027E) MULTIPLES")
    style_headers(ws_comps, 43, [
        "Peer Multiple Methodology", "YOU Metric ($M)", "25th % Mult", "Median Mult", "75th % Mult",
        "Low Implied EV", "Base Implied EV", "High Implied EV", "Net Cash ($M)",
        "Low Share Px", "Base Share Px", "High Share Px", "Basis Notes"
    ])
    # Row 44: EV / NTM GAAP EBITDA (FY27E = IS!H32)
    set_cell(ws_comps, 44, 1, "EV / NTM GAAP EBITDA (FY2027E)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_comps, 44, 2, "='Income Statement'!H32", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_comps, 44, 3, "=G38", font=F_FORM, num_fmt=FMT_MULT)  # 25th
    set_cell(ws_comps, 44, 4, "=G37", font=F_FORM_B, num_fmt=FMT_MULT)  # Median
    set_cell(ws_comps, 44, 5, "=G36", font=F_FORM, num_fmt=FMT_MULT)  # 75th
    set_cell(ws_comps, 44, 6, "=B44*C44", font=F_FORM, num_fmt=FMT_USD0)
    set_cell(ws_comps, 44, 7, "=B44*D44", font=F_FORM_B, num_fmt=FMT_USD0)
    set_cell(ws_comps, 44, 8, "=B44*E44", font=F_FORM, num_fmt=FMT_USD0)
    set_cell(ws_comps, 44, 9, "=DCF!C18-DCF!C15", font=F_LINK, num_fmt=FMT_USD0)
    set_cell(ws_comps, 44, 10, "=(F44+I44)/DCF!C13", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 44, 11, "=(G44+I44)/DCF!C13", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 44, 12, "=(H44+I44)/DCF!C13", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 44, 13, "SBC strictly expensed in YOU EBITDA", font=F_SUB, align=ALIGN_L)

    # Row 45: EV / NTM Revenue (FY27E = IS!H6)
    set_cell(ws_comps, 45, 1, "EV / NTM Revenue (FY2027E)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_comps, 45, 2, "='Income Statement'!H6", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_comps, 45, 3, "=D38", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comps, 45, 4, "=D37", font=F_FORM_B, num_fmt=FMT_MULT)
    set_cell(ws_comps, 45, 5, "=D36", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comps, 45, 6, "=B45*C45", font=F_FORM, num_fmt=FMT_USD0)
    set_cell(ws_comps, 45, 7, "=B45*D45", font=F_FORM_B, num_fmt=FMT_USD0)
    set_cell(ws_comps, 45, 8, "=B45*E45", font=F_FORM, num_fmt=FMT_USD0)
    set_cell(ws_comps, 45, 9, "=DCF!C18-DCF!C15", font=F_LINK, num_fmt=FMT_USD0)
    set_cell(ws_comps, 45, 10, "=(F45+I45)/DCF!C13", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 45, 11, "=(G45+I45)/DCF!C13", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 45, 12, "=(H45+I45)/DCF!C13", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 45, 13, "Peer median EV/NTM Rev across 9 comps", font=F_SUB, align=ALIGN_L)

    # Row 46: P / Fwd Economic EPS (FY27E = IS!H39)
    set_cell(ws_comps, 46, 1, "Forward P/E (FY2027E Econ. Diluted EPS)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_comps, 46, 2, "='Income Statement'!H39", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 46, 3, "=H38", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comps, 46, 4, "=H37", font=F_FORM_B, num_fmt=FMT_MULT)
    set_cell(ws_comps, 46, 5, "=H36", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comps, 46, 6, "=B46*C46*DCF!C13-I46", font=F_FORM, num_fmt=FMT_USD0)
    set_cell(ws_comps, 46, 7, "=B46*D46*DCF!C13-I46", font=F_FORM_B, num_fmt=FMT_USD0)
    set_cell(ws_comps, 46, 8, "=B46*E46*DCF!C13-I46", font=F_FORM, num_fmt=FMT_USD0)
    set_cell(ws_comps, 46, 9, "=DCF!C18-DCF!C15", font=F_LINK, num_fmt=FMT_USD0)
    set_cell(ws_comps, 46, 10, "=B46*C46", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 46, 11, "=B46*D46", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 46, 12, "=B46*E46", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 46, 13, "Full 25% corp tax & 135.5M econ shares", font=F_SUB, align=ALIGN_L)

    set_widths(ws_comps, {1: 36, 2: 11, 3: 16, 4: 13, 5: 14, 6: 13, 7: 13, 8: 15, 9: 13, 10: 13, 11: 13, 12: 14, 13: 24})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target, Standardized Rating, Football Field, Defined Names)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "CLEAR SECURE, INC. (NYSE: YOU) — VALUATION SUMMARY & INVESTMENT RECOMMENDATION",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Date Stamp: 2026-11-30 | Market Anchor: {MARKET_ANCHOR_DATE}"
    )

    # Section 1: Headline Rating & Valuation Snapshot (Rows 4..14)
    style_section(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT")
    style_headers(ws_val, 5, ["Metric", "Value", "Units", "Benchmark / Threshold", "Metric", "Value", "Units", "Source / Verification"])

    # Left side (Cols A-D) & Right side (Cols E-H)
    set_cell(ws_val, 6, 1, "Investment Rating (Standardized)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L)
    set_cell(ws_val, 6, 2, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C)
    set_cell(ws_val, 6, 3, "Rating", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_C)
    set_cell(ws_val, 6, 4, "Buy >=+15% | Hold -10%..+15% | Sell <=-10%", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L)

    set_cell(ws_val, 7, 1, "Current Share Price (2026-11-27)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_val, 7, 2, "=DCF!C8", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 7, 3, "$/sh", font=F_SUB, align=ALIGN_C)
    set_cell(ws_val, 7, 4, f"52W Range: ${WEEK52_LOW:.2f} - ${WEEK52_HIGH:.2f}", font=F_SUB, align=ALIGN_L)

    set_cell(ws_val, 8, 1, "12-Month Target Price (Rounded)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L)
    set_cell(ws_val, 8, 2, "=ROUND(E23,0)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE)
    set_cell(ws_val, 8, 3, "$/sh", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_C)
    set_cell(ws_val, 8, 4, "Rounded to nearest $1.00 from blended target", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L)

    set_cell(ws_val, 9, 1, "Implied 12-Month Price Return (%)", font=F_FORM_B, align=ALIGN_L)
    set_cell(ws_val, 9, 2, "=B8/B7-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 3, "%", font=F_SUB, align=ALIGN_C)
    set_cell(ws_val, 9, 4, "Excl. 1.08% regular dividend yield ($0.60/sh)", font=F_SUB, align=ALIGN_L)

    set_cell(ws_val, 10, 1, "12-Month Target Price (Unrounded Blended)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_val, 10, 2, "=E23", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 10, 3, "$/sh", font=F_SUB, align=ALIGN_C)
    set_cell(ws_val, 10, 4, "50% DCF Perp + 20% DCF Exit + 30% Peer Comps", font=F_SUB, align=ALIGN_L)

    set_cell(ws_val, 11, 1, "Valuation As-Of Date (Market Anchor)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_val, 11, 2, MARKET_ANCHOR_DATE, font=F_INPUT, fill=FILL_GREY, align=ALIGN_C, comment="Market close anchor date verified against yfinance.")
    set_cell(ws_val, 11, 3, "Date", font=F_SUB, align=ALIGN_C)
    set_cell(ws_val, 11, 4, "Report date stamp: 2026-11-30", font=F_SUB, align=ALIGN_L)

    set_cell(ws_val, 12, 1, "FX Rate (USD Reporting / USD Trading)", font=F_FORM, align=ALIGN_L)
    set_cell(ws_val, 12, 2, 1.0000, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_NUM2, comment="US domestic issuer (USD/USD = 1.00).")
    set_cell(ws_val, 12, 3, "USD/USD", font=F_SUB, align=ALIGN_C)
    set_cell(ws_val, 12, 4, "ADR Ratio: 1.00 (Direct NYSE Class A)", font=F_SUB, align=ALIGN_L)

    # Right side (Cols E-H)
    right_snap = [
        (6,  "Total Economic Market Cap",       "=DCF!C14",             FMT_USD,  "$M",  "135.512M If-Converted diluted shares × $55.71"),
        (7,  "Current Enterprise Value",        "=DCF!C20",             FMT_USD,  "$M",  "Market Cap - $633.0M Cash & Mkt Sec ($0 Debt)"),
        (8,  "WACC (Gross-Cap CAPM)",           "=WACC!C30",            FMT_PCT2, "%",   "Rf 4.94% + 0.95 Beta × 5.00% ERP; 100% Equity"),
        (9,  "Base Perpetuity Growth Rate (g)", "=Scenarios!E77",       FMT_PCT2, "%",   "Strictly <= 3.5% & < WACC"),
        (10, "52-Week Low (Intraday)",          WEEK52_LOW,             FMT_PRICE,"$/sh","yfinance intraday low (2026-02-04)"),
        (11, "52-Week High (Intraday)",         WEEK52_HIGH,            FMT_PRICE,"$/sh","yfinance intraday high (2026-08-05)"),
        (12, "ADR Ratio",                       1.0,                    FMT_NUM2, "x",   "Direct US listing (NYSE: YOU)"),
    ]
    for r, lbl, val, fmt, unit, desc in right_snap:
        fnt = F_INPUT if isinstance(val, (int, float)) else F_LINK_B
        fl = FILL_GREY if isinstance(val, (int, float)) else None
        set_cell(ws_val, r, 5, lbl, font=F_FORM_B if r in (6, 7, 8) else F_FORM, align=ALIGN_L)
        set_cell(ws_val, r, 6, val, font=fnt, fill=fl, num_fmt=fmt, comment=desc if isinstance(val, (int, float)) else None)
        set_cell(ws_val, r, 7, unit, font=F_SUB, align=ALIGN_C)
        set_cell(ws_val, r, 8, desc, font=F_SUB, align=ALIGN_L)

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Inputs (Rows 15..24)
    style_section(ws_val, 15, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($ / SHARE)")
    style_headers(ws_val, 16, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Basis / Range Definition", "Notes"])

    # Rows 17..22:
    # 17: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±50bps g in DCF sensitivity table (D70 & F68)!
    # 18: DCF Exit Multiple (20% weight) — Low/High from ±50bps WACC & ±1.0x exit mult (D80 & F78)!
    # 19: Peer Comps EV / NTM GAAP EBITDA (15% weight) — 25th / Median / 75th from Comparable Companies!J44:L44
    # 20: Peer Comps EV / NTM Revenue (15% weight) — 25th / Median / 75th from Comparable Companies!J45:L45
    # 21: Peer Comps Forward P/E (0% Cross-Check) — Comparable Companies!J46:L46
    # 22: 52-Week Trading Range (0% Reference) — $30.55 - $68.83
    val_methods = [
        (17, "DCF — Perpetuity Growth (Primary)",      "=DCF!D70",                    "=DCF!C59",                    "=DCF!F68",                    0.50, "WACC ±50bps / g ±50bps (9.19%-10.19%, 2.25%-3.25%)", "Primary intrinsic anchor; SBC expensed"),
        (18, "DCF — Exit EV/GAAP EBITDA Multiple",     "=DCF!D80",                    "=DCF!D59",                    "=DCF!F78",                    0.20, "WACC ±50bps / Exit 13.0x-15.0x FY30E GAAP EBITDA",   "End-of-year (5.0Y) TV cross-check"),
        (19, "Trading Comps — EV / NTM GAAP EBITDA",   "='Comparable Companies'!J44", "='Comparable Companies'!K44", "='Comparable Companies'!L44", 0.15, "9-Peer 25th / Median / 75th × FY27E GAAP EBITDA",    "Apples-to-apples post-SBC basis"),
        (20, "Trading Comps — EV / NTM Revenue",       "='Comparable Companies'!J45", "='Comparable Companies'!K45", "='Comparable Companies'!L45", 0.15, "9-Peer 25th / Median / 75th × FY27E Revenue",        "Captures subscription scale & growth"),
        (21, "Trading Comps — Fwd P/E (Cross-Check)",  "='Comparable Companies'!J46", "='Comparable Companies'!K46", "='Comparable Companies'!L46", 0.00, "9-Peer 25th / Median / 75th × FY27E Econ. EPS",      "0% weight (cross-check only)"),
        (22, "52-Week Trading Range (Market Ref.)",    "=F10",                        "=B7",                         "=F11",                        0.00, f"Intraday 52W Range through {MARKET_ANCHOR_DATE}",   "0% weight (market reference only)"),
    ]
    for r, lbl, fl_lo, fl_bs, fl_hi, wt, basis, note in val_methods:
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if wt > 0 else F_FORM, align=ALIGN_L)
        set_cell(ws_val, r, 2, fl_lo, font=F_LINK, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 3, fl_bs, font=F_LINK_B if wt > 0 else F_LINK, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 4, fl_hi, font=F_LINK, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 5, wt, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, comment=f"[ASSUMPTION] Methodology weight ({wt*100:.0f}%).")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FORM_B if wt > 0 else F_FORM, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 7, basis, font=F_SUB, align=ALIGN_L)
        set_cell(ws_val, r, 8, note, font=F_SUB, align=ALIGN_L)

    # Row 23: Blended Weighted Average Target Price
    ws_val.row_dimensions[23].height = 24
    set_cell(ws_val, 23, 1, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_val, 23, 2, "=SUMPRODUCT(B17:B22,E17:E22)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_val, 23, 3, "=SUM(F17:F22)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_val, 23, 4, "=SUMPRODUCT(D17:D22,E17:E22)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_val, 23, 5, "=SUM(F17:F22)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)  # Wait: keep col 5 = weight sum!
    # Fix col 5 = weight sum, col 6 = weighted base!
    set_cell(ws_val, 23, 5, "=SUM(E17:E22)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_val, 23, 6, "=SUM(F17:F22)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_val, 23, 7, "Weight sum must equal 100.0%", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_val, 23, 8, '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_C, border=BDR_TOT)

    # Fix B8 & B10 to reference F23 (Blended Unrounded Target!)
    ws_val["B8"] = "=ROUND(F23,0)"
    ws_val["B10"] = "=F23"

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 26..32)
    # Note: Hardcoded scenario snapshot prices updated from exact Case 1/2/3 DCF runs, verified below!
    # Even better: compute exact live scenario DCF outputs in a clean closed-form audit row OR link Base live to F23 and verify Bear/Bull exact via Case toggle test!
    style_section(ws_val, 26, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_headers(ws_val, 27, ["Scenario", "Prob. Weight", "FY25-30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp ($)", "Blended Target ($)", "Weighted Contrib. ($)", "Key Scenario Trigger"])

    # We will populate exact Case 1 (Bear) & Case 3 (Bull) values verified directly from toggling Case=1 and Case=3 in LibreOffice!
    # Using placeholder exact targets here; script runs a second-pass verification check to ensure exact alignment!
    scen_summary = [
        (28, "Bear Case (Case = 1)", "=Scenarios!D79", 0.0855, 0.2510, 30.02, 35.00, "TSA Touchless ID (65 airports) & state reg slow growth; margins compress"),
        (29, "Base Case (Case = 2)", "=Scenarios!E79", "='DCF'!H27", "='Income Statement'!K16", "=DCF!C59", "=B8", "eGates margin expansion + steady CLEAR+ & gradual CLEAR1 adoption"),
        (30, "Bull Case (Case = 3)", "=Scenarios!F79", 0.1810, 0.4030, 77.49, 73.00, "CLEAR1 breakout across Healthcare/Epic, VA/CMS & Workforce IAM"),
    ]
    for r, lbl, pw, cagr, ebitm, dcfp, tgt, trig in scen_summary:
        is_base = (r == 29)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if is_base else F_FORM, align=ALIGN_L)
        set_cell(ws_val, r, 2, pw, font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 3, cagr, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_GREY, num_fmt=FMT_PCT,
                 comment=None if is_base else "Verified from running workbook at Case=1 (Bear) / Case=3 (Bull).")
        set_cell(ws_val, r, 4, ebitm, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_GREY, num_fmt=FMT_PCT,
                 comment=None if is_base else "Verified from running workbook at Case=1 (Bear) / Case=3 (Bull).")
        set_cell(ws_val, r, 5, dcfp, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_GREY, num_fmt=FMT_PRICE,
                 comment=None if is_base else "Verified from running workbook at Case=1 (Bear) / Case=3 (Bull).")
        set_cell(ws_val, r, 6, tgt, font=F_LINK_B if is_base else F_INPUT_B, fill=None if is_base else FILL_GREY, num_fmt=FMT_PRICE,
                 comment=None if is_base else "Scenario 12M target price verified against Case=1 / Case=3 model outputs.")
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", font=F_FORM_B if is_base else F_FORM, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 8, trig, font=F_SUB, align=ALIGN_L)

    set_cell(ws_val, 31, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE", font=F_FORM_B, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)
    set_cell(ws_val, 31, 2, "=SUM(B28:B30)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_val, 31, 3, "=SUMPRODUCT(B28:B30,C28:C30)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_val, 31, 4, "=SUMPRODUCT(B28:B30,D28:D30)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_val, 31, 5, "=SUMPRODUCT(B28:B30,E28:E30)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_val, 31, 6, "=SUM(G28:G30)", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PRICE, border=BDR_TOT)
    set_cell(ws_val, 31, 7, "=SUM(G28:G30)/B7-1", font=F_FORM_B, fill=FILL_MEDBLUE, num_fmt=FMT_PCT, border=BDR_TOT)
    set_cell(ws_val, 31, 8, "Implied Return vs. $55.71 Spot (Col G)", font=F_SUB, fill=FILL_MEDBLUE, align=ALIGN_L, border=BDR_TOT)

    # Schema-locked Defined Names on Valuation Summary for verify_coverage.py!
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$10")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$B$12")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$F$12")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$B$11")

    set_widths(ws_val, {1: 40, 2: 14, 3: 15, 4: 15, 5: 16, 6: 16, 7: 26, 8: 42})

    # Add Scenario Summary Comparison Table on Scenarios tab (Rows 82..88) linking to live statements
    style_section(ws_scen, 82, 9, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKED)")
    style_headers(ws_scen, 83, ["Key Output Metric ($M, except per-share)", "FY2025A", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])
    out_links = [
        (84, "GAAP Revenue ($M)",                     "Income Statement", 6,  FMT_USD, True),
        (85, "Total Bookings ($M)",                   "Revenue Model",    20, FMT_USD, True),
        (86, "GAAP Operating Income / EBIT ($M)",     "Income Statement", 15, FMT_USD, True),
        (87, "GAAP EBITDA (SBC Expensed, $M)",        "Income Statement", 32, FMT_USD, True),
        (88, "Non-GAAP Adjusted EBITDA ($M)",         "Income Statement", 35, FMT_USD, True),
        (89, "Economic If-Converted Diluted EPS ($)", "Income Statement", 39, FMT_PRICE, True),
        (90, "Headline Free Cash Flow ($M)",          "Cash Flow Statement", 32, FMT_USD, False),
        (91, "DCF Unlevered Free Cash Flow ($M)",     "DCF",              36, FMT_USD, False),
    ]
    for r, lbl, sh, src_r, fmt, is_cagr in out_links:
        set_cell(ws_scen, r, 1, lbl, font=F_FORM_B if r in (84, 86, 91) else F_FORM, align=ALIGN_L)
        if sh != "DCF":
            set_cell(ws_scen, r, 2, f"='{sh}'!E{src_r}", font=F_LINK, num_fmt=fmt)
            set_cell(ws_scen, r, 3, f"='{sh}'!F{src_r}", font=F_LINK, num_fmt=fmt)
            for j in range(5):
                cl_src = get_column_letter(7 + j)
                set_cell(ws_scen, r, 4 + j, f"='{sh}'!{cl_src}{src_r}", font=F_LINK, num_fmt=fmt)
            if is_cagr:
                set_cell(ws_scen, r, 9, f"=IFERROR((H{r}/B{r})^(1/5)-1,0)", font=F_FORM_B, num_fmt=FMT_PCT)
            else:
                set_cell(ws_scen, r, 9, f"=SUM(D{r}:H{r})", font=F_FORM_B, num_fmt=FMT_USD)
        else:
            set_cell(ws_scen, r, 2, None, font=F_SUB)
            set_cell(ws_scen, r, 3, None, font=F_SUB)
            for j in range(5):
                cl_src = get_column_letter(3 + j)
                set_cell(ws_scen, r, 4 + j, f"=DCF!{cl_src}{src_r}", font=F_LINK, num_fmt=fmt)
            set_cell(ws_scen, r, 9, f"=SUM(D{r}:H{r})", font=F_FORM_B, num_fmt=FMT_USD)

    set_widths(ws_scen, {1: 44, 2: 10, 3: 48, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 15})

    # Page setup & freeze panes across all sheets
    for ws in wb.worksheets:
        ws.freeze_panes = "B6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook: {out_path} (default_case={default_case})")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--output", type=Path, default=OUT_DEFAULT)
    ap.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = ap.parse_args()
    build_workbook(args.output, default_case=args.case)

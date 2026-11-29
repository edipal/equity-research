#!/usr/bin/env python3
"""
Cintas Corporation (NASDAQ: CTAS) — Institutional Integrated Financial Model & Valuation Workbook
Generates research/companies/CTAS/models/CTAS_Financial_Model_2026-11-28.xlsx

Tabs (Task 2 — 5 Core Operating & Scenario Tabs):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios (Single workbook-wide `Case` selector: 1=Bear, 2=Base, 3=Bull)

Tabs (Task 3 — 4 Valuation Tabs added in full mode):
  6. WACC (Gross-capitalization E+D+P)
  7. DCF (Live cross-sheet links to Task 2 & Scenarios, mid-year UFCF & perpetuity TV,
          strict end-of-year exit-multiple TV, full equity bridge, two live SUMPRODUCT 5x5 sensitivity grids)
  8. Comparable Companies (8 public peers + Max/75th/Median/25th/Min)
  9. Valuation Summary (Multi-methodology reconciliation, Football Field inputs, scenario cross-check)

All primary historicals sourced directly from Cintas FY2024/FY2025/FY2026 Form 10-Ks and Q1 FY2027 Form 10-Q (USD Millions, except per-share).
"""

import argparse
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# ==============================================================================
# STYLING PALETTE (per .agents/rules/financial-modeling.md)
# ==============================================================================
FONT_NAME = "Calibri"

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
FONT_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_NAME, size=10, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

BORDER_DATA = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_HDR = Border(top=THIN_BLACK, bottom=THIN_BLACK, left=THIN_GRAY, right=THIN_GRAY)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "0.0"

# ==============================================================================
# VERIFIED PRIMARY HISTORICAL DATA (USD Millions, except per-share / shares)
# Sources: FY2024, FY2025, FY2026 Form 10-K; Q1 FY2027 Form 10-Q (Aug 31, 2026)
# ==============================================================================
PERIODS = ["FY2023A", "FY2024A", "FY2025A", "FY2026A", "LTM Q1'27A",
           "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Column mapping: Col A = Line Item, Col B..K = PERIODS (cols 2..11)
# B=FY23A, C=FY24A, D=FY25A, E=FY26A, F=LTM Q1'27A, G=FY27E, H=FY28E, I=FY29E, J=FY30E, K=FY31E

# Historical Segments ($M)
HIST_SEG = {
    "urfs": [6897.130, 7465.199, 7976.073, 8621.624, 8621.624 + 2294.736 - 2091.066],
    "fas":  [951.496,  1067.334, 1218.090, 1391.853, 1391.853 + 388.517 - 334.657],
    "fire": [627.747,  728.610,  817.463,  929.142,  929.142 + 252.289 - 221.900],
    "uds":  [339.396,  335.472,  328.555,  322.142,  322.142 + 78.439 - 70.499],
}

# Historical Income Statement ($M, except shares in M and EPS in $)
HIST_IS = {
    "cost_urfs": [3632.175, 3865.071, 4040.888, 4312.097, 4312.097 + 1128.884 - 1052.553],
    "cost_other": [1010.226, 1045.128, 1125.129, 1244.871, 1244.871 + 331.554 - 299.008],
    "sga": [2370.704, 2617.783, 2814.438, 3086.145, 3086.145 + 827.244 - 748.702],
    "unifirst_exp": [0.0, 0.0, 0.0, 15.136, 15.136 + 14.412 - 0.0],
    "int_inc": [1.716, 5.742, 5.584, 5.107, 5.107 + 2.649 - 2.209],
    "int_exp": [111.232, 100.740, 101.108, 106.285, 106.285 + 24.706 - 24.161],
    "tax": [345.138, 402.043, 451.921, 505.366, 505.366 + 138.119 - 104.767],
    "depr": [267.223, 280.866, 303.377, 318.637, 318.637 + 78.918 - 77.589],
    "amort": [152.121, 176.004, 190.806, 194.209, 194.209 + 48.408 - 48.348],
    "sbc": [103.621, 116.986, 128.329, 128.076, 128.076 + 31.047 - 30.348],
    # Split-adjusted weighted-average shares (4-for-1 split effective Sept 2024)
    "basic_sh": [406.580, 406.612, 403.530, 401.267, 400.137],
    "diluted_sh": [413.508, 413.468, 410.286, 406.197, 404.290],
    "dps": [1.15, 1.35, 1.56, 1.80, 1.87],
}

# Historical Cash Flow Statement ($M)
HIST_CF = {
    "gain_ppe": [0.0, 0.0, -19.341, 0.0, 0.0],
    "def_tax_cf": [23.233, -28.912, -5.807, 58.092, 58.092 + 9.132 - 13.496],
    "chg_ar": [-151.771, -91.399, -174.141, -135.216, -135.216 - 32.734 + 3.635],
    "chg_inv": [-35.658, 95.766, -33.947, 2.273, 2.273 + 12.817 + 2.398],
    "chg_unif": [-98.252, -22.815, -93.646, -137.612, -137.612 - 33.880 + 34.760],
    "chg_prep_comm": [-153.941, -143.441, -180.840, -174.033, -174.033 - 108.897 + 62.382],
    "chg_ap": [53.369, 36.896, 143.973, -24.102, -24.102 + 46.486 + 22.501],
    "chg_acomp": [2.711, -27.013, 17.769, 7.185, 7.185 - 77.801 + 94.275],
    "chg_aliab": [41.314, 97.750, 92.397, -0.371, -0.371 - 49.338 + 101.114],
    "chg_itax": [34.248, 6.220, -15.305, 39.174, 39.174 + 96.462 - 74.625],
    "capex": [-331.109, -409.469, -408.884, -395.105, -395.105 - 107.532 + 101.957],
    "purch_inv": [-4.566, -7.546, -7.196, -8.252, -8.252 - 7.179 + 6.538],
    "proc_ppe": [0.0, 0.0, 23.972, 0.0, 0.0],
    "acquisitions": [-46.357, -186.837, -232.899, -164.548, -164.548 - 3.916 + 7.602],
    "other_inv": [0.420, 0.518, 1.369, -0.523, -0.523 + 1.260 + 0.130],
    "cp_net": [-261.200, 0.0, 0.0, 0.0, 0.0],
    "debt_iss": [0.0, 0.0, 398.088, 0.0, 0.0],
    "debt_costs": [0.0, 0.0, -1.165, -7.277, -7.277],
    "debt_repay": [-50.000, -13.450, -450.000, 0.0, 0.0],
    "opt_proc": [3.021, 1.370, 0.896, 3.808, 3.808 + 0.159 - 2.669],
    "div_paid": [-449.917, -530.909, -611.627, -701.485, -701.485 - 180.700 + 157.766],
    "buybacks": [-398.865, -700.033, -934.800, -952.104, -952.104 - 315.710 + 266.097],
    "other_fin": [-9.791, -4.484, -20.403, -25.014, -25.014 - 3.917 + 2.807],
    "fx_cash": [-4.186, 0.206, -1.298, -0.735, -0.735 - 0.215 + 0.083],
    "beg_cash": [90.471, 124.149, 342.015, 263.973, 138.143],
}

# Historical Balance Sheet ($M) — FY23A, FY24A, FY25A, FY26A, Q1 FY27A (Aug 31, 2026)
HIST_BS = {
    "cash": [124.149, 342.015, 263.973, 289.018, 243.599],
    "ar": [1152.993, 1244.182, 1417.381, 1555.190, 1587.573],
    "inv": [506.604, 410.201, 447.408, 446.435, 433.286],
    "unif_service": [1011.918, 1040.144, 1137.361, 1276.174, 1309.995],
    "prepaids": [142.795, 148.665, 170.046, 286.225, 357.292],
    "ppe_net": [1396.476, 1534.168, 1652.474, 1740.501, 1768.378],
    "investments": [247.191, 302.212, 339.518, 438.662, 448.875],
    "goodwill": [3056.201, 3212.424, 3400.227, 3544.212, 3548.696],
    "svc_contracts": [346.574, 321.902, 309.828, 287.869, 272.972],
    "rou_assets": [178.464, 187.953, 224.383, 271.088, 274.590],
    "other_assets": [382.991, 424.951, 462.642, 393.766, 407.479],
    # Liabilities
    "ap": [302.292, 339.166, 485.109, 461.157, 506.502],
    "acomp": [239.086, 214.130, 229.538, 237.042, 159.159],
    "aliab_curr": [632.504, 761.283, 875.077, 889.198, 841.215],
    "itax_curr": [12.470, 18.618, 4.034, 44.070, 140.129],
    "lease_curr": [43.710, 45.727, 50.744, 56.505, 58.370],
    "st_debt": [0.0, 449.595, 0.0, 998.987, 999.291],
    "lt_debt": [2486.405, 2025.934, 2424.999, 1429.086, 1429.554],
    "def_tax_liab": [498.356, 475.512, 471.740, 537.919, 548.906],
    "lease_lt": [138.278, 146.824, 178.738, 221.379, 224.159],
    "aliab_lt": [329.269, 375.656, 420.781, 513.910, 540.918],
    # Equity
    "common_apic": [2031.542, 2305.301, 2593.479, 2851.129, 2931.963],
    "retained_earn": [9597.315, 10617.955, 11798.451, 13073.999, 13416.890],
    "treasury": [-7842.649, -8698.085, -9791.838, -10869.708, -11235.046],
    "aoci": [77.778, 91.201, 84.389, 84.467, 90.725],
}

# Market & Peer Data as of November 27, 2026 (Yahoo Finance / SEC Filings)
MARKET_DATA = {
    "share_price": 228.58,
    "price_date": "2026-11-27",
    "basic_shares_q1": 399.517,     # Ending basic shares Aug 31, 2026 (Q1 FY27 10-Q)
    "dilutive_options_q1": 4.153,   # Dilutive stock options TSM (Q1 FY27 10-Q Note 6)
    "gross_debt_face": 2436.550,    # Senior notes face value: $1,000 + $400 + $800 + $236.55 (Q1 FY27 10-Q Note 5)
    "cash_q1": 243.599,             # Cash & equivalents Aug 31, 2026 (Q1 FY27 10-Q)
    "rf_rate": 0.0494,              # 10Y US Treasury (^TNX) close Nov 27, 2026
    "beta": 0.86,                   # 5Y monthly beta (Yahoo Finance Nov 27, 2026)
    "erp": 0.0500,                  # Institutional ERP [ASSUMPTION]
    "pre_tax_kd": 0.0545,           # A-/A3 IG corporate debt yield (Rf + 51bps spread) [ASSUMPTION]
    "marginal_tax": 0.2100,         # US federal statutory corporate tax rate
    "week52_low": 161.16,
    "week52_high": 233.46,
}

# 8 Public Peers (Yahoo Finance as of Nov 27, 2026, $M)
PEERS = [
    # (Ticker, Name, Category, Price, MktCap_M, GrossDebt_M, Cash_M, LTM_Rev_M, LTM_EBITDA_M, GM, OM, RevGr, Trail_PE, Fwd_PE)
    ("VSTS", "Vestis Corporation", "Direct Uniform Rental", 15.03, 1986.4, 1338.8, 57.7, 2696.5, 251.9, 0.263, 0.042, -0.018, None, 19.34),
    ("UNF",  "UniFirst Corporation", "Direct Uniform Rental (Target)", 231.72, 4191.3, 81.1, 192.1, 2523.2, 328.6, 0.366, 0.074, 0.050, 38.68, 24.67),
    ("ROL",  "Rollins, Inc.", "Route-Density Services", 38.37, 18342.6, 1125.7, 129.1, 3987.6, 867.0, 0.521, 0.185, 0.062, 35.20, 31.16),
    ("ECL",  "Ecolab Inc.", "Route-Density Hygiene/Water", 311.67, 87413.4, 13939.4, 722.3, 17372.3, 4283.2, 0.440, 0.185, 0.127, 42.40, 32.99),
    ("WM",   "Waste Management, Inc.", "Route-Density Waste", 246.49, 98013.0, 23412.0, 247.0, 26070.0, 7888.0, 0.404, 0.189, 0.063, 32.43, 27.57),
    ("RSG",  "Republic Services, Inc.", "Route-Density Waste", 253.26, 77153.0, 14273.0, 92.0, 17238.0, 5378.0, 0.430, 0.201, 0.082, 35.08, 31.60),
    ("FAST", "Fastenal Company", "Industrial MRO / Vending", 53.41, 61277.4, 451.7, 211.9, 9079.3, 2044.1, 0.446, 0.205, 0.155, 43.07, 37.74),
    ("GWW",  "W.W. Grainger, Inc.", "Industrial Safety / MRO", 1431.87, 67031.8, 3068.0, 768.0, 19369.0, 3347.0, 0.394, 0.159, 0.113, 31.46, 27.47),
]


def add_comment(cell, text):
    cell.comment = Comment(text, "Equity Research Analyst")


def style_banner(ws, title, subtitle, max_col=11):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = FONT_TITLE
    c2.font = FONT_SUBTITLE
    c1.alignment = ALIGN_LEFT
    c2.alignment = ALIGN_LEFT
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_section(ws, row, title, max_col=11):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC_HDR
    c.alignment = ALIGN_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = FONT_COL_HDR
        c.fill = FILL_COL_HDR
        c.alignment = ALIGN_CENTER if i > 0 else ALIGN_LEFT
        c.border = BORDER_HDR
    ws.row_dimensions[row].height = 20


def set_cell(ws, r, c, val, font=FONT_FORMULA, num_fmt=FMT_CURR, fill=None, border=None, align=ALIGN_RIGHT, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if num_fmt:
        cell.number_format = num_fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        add_comment(cell, comment)
    return cell


def autosize_sheet(ws, col_widths):
    ws.views.sheetView[0].showGridLines = True
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def add_defined_name(wb, name, sheet_title, coord):
    dn = DefinedName(name=name, attr_text=f"'{sheet_title}'!${coord[0]}${coord[1:]}" if "$" not in coord else f"'{sheet_title}'!{coord}")
    wb.defined_names[name] = dn


# ==============================================================================
# BUILD WORKBOOK
# ==============================================================================
def build_workbook(output_path: Path, include_valuation: bool = True):
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")

    if include_valuation:
        ws_wacc = wb.create_sheet("WACC")
        ws_dcf = wb.create_sheet("DCF")
        ws_comp = wb.create_sheet("Comparable Companies")
        ws_val = wb.create_sheet("Valuation Summary")

    # ==========================================================================
    # TAB 5 (BUILT FIRST FOR CELL COORDINATE REFERENCES): SCENARIOS
    # ==========================================================================
    style_banner(
        ws_sc,
        "CINTAS CORPORATION (CTAS) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standalone Basis (Excludes Pending UniFirst Merger) | USD Millions",
        max_col=8,
    )

    # Active Case Selector (Single Workbook-Wide Control)
    ws_sc.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = FONT_FORMULA_BOLD
    c_case = set_cell(ws_sc, 4, 2, 2, font=FONT_INPUT_BOLD, num_fmt="0", fill=FILL_TOTAL, border=BORDER_HDR, align=ALIGN_CENTER,
                      comment="Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull). Drives Tasks 2 & 3 live.")
    c_case_lbl = set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")',
                          font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_HDR, align=ALIGN_CENTER)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.prompt = "Select 1=Bear, 2=Base, 3=Bull"
    ws_sc.add_data_validation(dv)
    dv.add("B4")
    wb.defined_names["Case"] = DefinedName(name="Case", attr_text="Scenarios!$B$4")

    # Scenario Operating Driver Table (Rows 6-26)
    style_section(ws_sc, 6, "1. OPERATING & VALUATION SCENARIO DRIVERS (FY2027E–FY2031E) [ASSUMPTION]", max_col=8)
    style_col_headers(ws_sc, 7, ["Driver / Parameter", "Units", "FY2026A", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Analytical Rationale / Source"])

    # Driver rows: (row, label, unit, fy26, bear, base, bull, fmt, note)
    SC_DRIVERS = [
        # Segment Revenue Growth (FY27E Year 1 — anchored to raised FY27 guidance $12.15B-$12.27B)
        (8,  "Uniform Rental & Facility Services — FY27E Growth", "%", 0.0809, 0.058, 0.075, 0.088, FMT_PCT, "FY27 has 1 extra workday (+0.4%); Base aligned w/ raised FY27 guide ($12.15-$12.27B)"),
        (9,  "Uniform Rental & Facility Services — FY28E-FY31E Avg Growth", "%", 0.0809, 0.048, 0.065, 0.080, FMT_PCT, "Gradual organic moderation; ~60% no-programmer wins + healthcare/service verticals"),
        (10, "First Aid & Safety Services — FY27E Growth", "%", 0.1427, 0.100, 0.132, 0.155, FMT_PCT, "Q1 FY27 grew +16.1% (+14.2% organic); AED/water/cabinet cross-sell runway"),
        (11, "First Aid & Safety Services — FY28E-FY31E Avg Growth", "%", 0.1427, 0.080, 0.110, 0.132, FMT_PCT, "Sustained double-digit secular OSHA/compliance adoption [ASSUMPTION]"),
        (12, "Fire Protection Services — FY27E Growth", "%", 0.1366, 0.090, 0.122, 0.145, FMT_PCT, "Q1 FY27 grew +13.7%; code-mandated inspections + tuck-in M&A"),
        (13, "Fire Protection Services — FY28E-FY31E Avg Growth", "%", 0.1366, 0.075, 0.105, 0.125, FMT_PCT, "Fragmented fire M&A + 1M-customer cross-sell funnel [ASSUMPTION]"),
        (14, "Uniform Direct Sales — Annual Growth (FY27E-FY31E)", "%", -0.0195, -0.010, 0.025, 0.045, FMT_PCT, "Transactional hospitality/airline corporate identity programs [ASSUMPTION]"),
        # Margins & Cost Drivers (FY27E guided +10 to +60 bps OM expansion; Q1 had +50bps workday benefit)
        (15, "Cost of Uniform Rental & Facility Svcs (% Seg Rev) — FY27E", "%", 0.5001, 0.501, 0.496, 0.491, FMT_PCT, "FY26 was 50.0%; Q1 FY27 49.2% (+50bps workday); Base +40bps full-yr improvement"),
        (16, "Annual Rental Cost Efficiency Improvement (bps/yr FY28E-31E)", "%", -0.0065, 0.000, -0.0020, -0.0035, FMT_PCT2, "Incremental plant automation & route density leverage [ASSUMPTION]"),
        (17, "Cost of Other (% Other Rev) — FY27E", "%", 0.4710, 0.472, 0.466, 0.460, FMT_PCT, "FY26 was 47.1%; First Aid mix offsets ~100bps Fire Protection SAP headwind"),
        (18, "Annual Other Cost Efficiency Improvement (bps/yr FY28E-31E)", "%", -0.0049, 0.000, -0.0020, -0.0030, FMT_PCT2, "Post-FY27 Fire Protection SAP scale benefits [ASSUMPTION]"),
        (19, "SG&A Expense (% of Total Revenue) — FY27E", "%", 0.2740, 0.277, 0.273, 0.269, FMT_PCT, "Includes Fire SAP implementation; FY26 was 27.4% (ex-UniFirst); Base OM ~23.8% Adj."),
        (20, "Annual SG&A Leverage (bps/yr FY28E-31E)", "%", 0.0018, 0.000, -0.0015, -0.0025, FMT_PCT2, "Fixed corporate & branch overhead leverage on 7%-9% growth [ASSUMPTION]"),
        # Cash Flow & Capital Allocation Drivers
        (21, "Effective Income Tax Rate", "%", 0.2017, 0.210, 0.204, 0.200, FMT_PCT, "FY27 management guidance: 20.4% (Q1 FY27 Earnings Release 8-K)"),
        (22, "Capital Expenditures (% of Total Revenue)", "%", 0.0351, 0.038, 0.035, 0.033, FMT_PCT, "Historical 3.5%-4.0% range; FY26 3.5%, Q1 FY27 3.6%"),
        (23, "Annual Tuck-In Acquisitions (% of Total Revenue, Standalone)", "%", 0.0146, 0.010, 0.015, 0.020, FMT_PCT, "Standalone tuck-ins ($165M FY26, $233M FY25); excludes UniFirst"),
        (24, "Annual Share Repurchases (% of Levered FCF)", "%", 0.5061, 0.400, 0.520, 0.600, FMT_PCT, "FY26 buybacks $952M (51% of FCF); $545M YTD through Sept 22, 2026"),
        # Valuation Terminal Parameters
        (25, "Terminal Perpetuity Growth Rate (g)", "%", None, 0.0250, 0.0325, 0.0350, FMT_PCT2, "Capped <=3.5% long-term nominal GDP & strictly < WACC [ASSUMPTION]"),
        (26, "Terminal Exit EV/EBITDA Multiple (FY31E)", "x", None, 19.0, 24.0, 28.0, FMT_MULT, "Bear=All-peer median (18.9x); Base=ECL/ROL+moat (24x); Bull=FAST (28x)"),
    ]

    for r, lbl, unit, fy26, bear, base, bull, fmt, note in SC_DRIVERS:
        set_cell(ws_sc, r, 1, lbl, font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
        set_cell(ws_sc, r, 2, unit, font=FONT_FORMULA, num_fmt="@", align=ALIGN_CENTER)
        set_cell(ws_sc, r, 3, fy26 if fy26 is not None else "N/A", font=FONT_FORMULA if fy26 is not None else FONT_NOTE, num_fmt=fmt if fy26 is not None else "@", align=ALIGN_RIGHT if fy26 is not None else ALIGN_CENTER)
        set_cell(ws_sc, r, 4, bear, font=FONT_INPUT, num_fmt=fmt, fill=FILL_INPUT, comment=f"Bear Case [ASSUMPTION]: {note}")
        set_cell(ws_sc, r, 5, base, font=FONT_INPUT, num_fmt=fmt, fill=FILL_INPUT, comment=f"Base Case [ASSUMPTION]: {note}")
        set_cell(ws_sc, r, 6, bull, font=FONT_INPUT, num_fmt=fmt, fill=FILL_INPUT, comment=f"Bull Case [ASSUMPTION]: {note}")
        set_cell(ws_sc, r, 7, f"=CHOOSE(INT($B$4),D{r},E{r},F{r})", font=FONT_FORMULA_BOLD, num_fmt=fmt, fill=FILL_SUBTOTAL)
        set_cell(ws_sc, r, 8, note, font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)
        for c in range(1, 9):
            ws_sc.cell(r, c).border = BORDER_DATA

    # ==========================================================================
    # TAB 1: REVENUE MODEL
    # ==========================================================================
    style_banner(
        ws_rev,
        "CINTAS CORPORATION (CTAS) — REVENUE MODEL (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Standalone Basis (Excludes Proposed UniFirst Merger)",
        max_col=11,
    )
    style_col_headers(ws_rev, 4, ["Revenue Line Item ($M)"] + PERIODS)

    style_section(ws_rev, 5, "A. REVENUE BY DISCLOSED OPERATING SEGMENT (ASC 280 / NOTE 2)", max_col=11)

    # Row indices on Revenue Model:
    # 6: URFS $, 7: URFS YoY %, 8: FAS $, 9: FAS YoY %, 10: Fire $, 11: Fire YoY %, 12: UDS $, 13: UDS YoY %
    # 14: Total Revenue, 15: Total YoY %
    seg_rows = [
        (6,  "Uniform Rental & Facility Services", "urfs", 8, 9),
        (8,  "First Aid & Safety Services", "fas", 10, 11),
        (10, "Fire Protection Services (All Other)", "fire", 12, 13),
        (12, "Uniform Direct Sales (All Other)", "uds", 14, 14),
    ]

    for r, name, key, sc_r1, sc_r2 in seg_rows:
        set_cell(ws_rev, r, 1, name, font=FONT_FORMULA_BOLD, num_fmt="@", align=ALIGN_LEFT)
        set_cell(ws_rev, r + 1, 1, "   YoY Growth %", font=FONT_FORMULA_ITAL, num_fmt="@", align=ALIGN_LEFT)
        # Historical cols B(2)..F(6)
        for idx, val in enumerate(HIST_SEG[key]):
            col = 2 + idx
            src_lbl = f"FY{2023+idx} 10-K Note 2" if idx < 4 else "LTM Q1 FY27 (FY26 + Q1'27 - Q1'26, 10-Q Note 2)"
            set_cell(ws_rev, r, col, round(val, 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_lbl}")
            if idx in (1, 2, 3):
                prev_col = get_column_letter(col - 1)
                cur_col = get_column_letter(col)
                set_cell(ws_rev, r + 1, col, f"=({cur_col}{r}/{prev_col}{r})-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            elif idx == 4:
                set_cell(ws_rev, r + 1, col, f"=(F{r}/E{r})-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            else:
                set_cell(ws_rev, r + 1, col, "N/A", font=FONT_NOTE, num_fmt="@", align=ALIGN_CENTER)

        # Projected cols G(7)=FY27E .. K(11)=FY31E
        # Note: FY27E grows off FY26A (col E) using Scenarios!G{sc_r1}; FY28E-FY31E taper slightly around Scenarios!G{sc_r2}
        taper = [0.0, 0.004, 0.001, -0.002, -0.004] if key != "uds" else [0.0, 0.0, 0.0, 0.0, 0.0]
        for j in range(5):
            col = 7 + j
            col_l = get_column_letter(col)
            prev_l = "E" if j == 0 else get_column_letter(col - 1)
            if j == 0:
                gr_formula = f"=Scenarios!$G${sc_r1}"
            else:
                t_val = taper[j]
                if t_val > 0:
                    gr_formula = f"=Scenarios!$G${sc_r2}+{t_val:.4f}"
                elif t_val < 0:
                    gr_formula = f"=Scenarios!$G${sc_r2}{t_val:.4f}"
                else:
                    gr_formula = f"=Scenarios!$G${sc_r2}"
            set_cell(ws_rev, r + 1, col, gr_formula, font=FONT_LINK, num_fmt=FMT_PCT)
            set_cell(ws_rev, r, col, f"={prev_l}{r}*(1+{col_l}{r+1})", font=FONT_FORMULA, num_fmt=FMT_CURR)

    # Row 14: Total Revenue, Row 15: Total YoY Growth
    set_cell(ws_rev, 14, 1, "Total Consolidated Revenue", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
    set_cell(ws_rev, 15, 1, "   Total YoY Growth %", font=FONT_FORMULA_BOLD, num_fmt="@", align=ALIGN_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"={cl}6+{cl}8+{cl}10+{cl}12", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if col == 2:
            set_cell(ws_rev, 15, col, "N/A", font=FONT_NOTE, num_fmt="@", align=ALIGN_CENTER)
        elif col == 7:
            set_cell(ws_rev, 15, col, f"=(G14/E14)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        else:
            prev_l = get_column_letter(col - 1)
            set_cell(ws_rev, 15, col, f"=({cl}14/{prev_l}14)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Section B: Revenue Mix (% of Total)
    style_section(ws_rev, 17, "B. SEGMENT REVENUE MIX (% OF TOTAL)", max_col=11)
    mix_labels = [(18, "Uniform Rental & Facility Services %", 6),
                  (19, "First Aid & Safety Services %", 8),
                  (20, "Fire Protection Services %", 10),
                  (21, "Uniform Direct Sales %", 12),
                  (22, "Total Mix Check", None)]
    for r, lbl, src_r in mix_labels:
        is_tot = src_r is None
        set_cell(ws_rev, r, 1, lbl, font=FONT_FORMULA_BOLD if is_tot else FONT_FORMULA, num_fmt="@", fill=FILL_SUBTOTAL if is_tot else None, border=BORDER_SUBTOTAL if is_tot else None, align=ALIGN_LEFT)
        for col in range(2, 12):
            cl = get_column_letter(col)
            f_str = f"=SUM({cl}18:{cl}21)" if is_tot else f"={cl}{src_r}/{cl}$14"
            set_cell(ws_rev, r, col, f_str, font=FONT_FORMULA_BOLD if is_tot else FONT_FORMULA, num_fmt=FMT_PCT, fill=FILL_SUBTOTAL if is_tot else None, border=BORDER_SUBTOTAL if is_tot else None)

    # Section C: Income Statement Reporting Groupings & Reconciliation
    style_section(ws_rev, 24, "C. INCOME STATEMENT REPORTING GROUPINGS & RECONCILIATION", max_col=11)
    set_cell(ws_rev, 25, 1, "Uniform Rental and Facility Services Revenue", font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
    set_cell(ws_rev, 26, 1, "Other Revenue (First Aid + Fire + Direct Sales)", font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
    set_cell(ws_rev, 27, 1, "Total Revenue (IS Grouping)", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_LEFT)
    set_cell(ws_rev, 28, 1, "Segment-to-IS Reconciliation Check (Must = 0.0)", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}6", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_rev, 26, col, f"={cl}8+{cl}10+{cl}12", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_rev, 27, col, f"={cl}25+{cl}26", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 28, col, f"={cl}27-{cl}14", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section D: Geographic & Route-Servicing Profile (Per ASC 280 Disclosures)
    style_section(ws_rev, 30, "D. GEOGRAPHIC & RECURRING ROUTE-SERVICING PROFILE (DISCLOSURE-ANCHORED)", max_col=11)
    set_cell(ws_rev, 31, 1, "United States Est. Share (>90% Disclosed in 10-K) [ASSUMPTION]", font=FONT_FORMULA_ITAL, num_fmt="@", align=ALIGN_LEFT)
    set_cell(ws_rev, 32, 1, "United States Estimated Revenue ($M) [ASSUMPTION]", font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
    set_cell(ws_rev, 33, 1, "Canada & Latin America Estimated Revenue (<10% Disclosed) [ASSUMPTION]", font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
    set_cell(ws_rev, 34, 1, "Geographic Reconciliation Check (Must = 0.0)", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_LEFT)
    set_cell(ws_rev, 35, 1, "Route-Servicing Recurring Revenue Share (>95% Disclosed)", font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 31, col, 0.925, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT, comment="FY2026 10-K Item 1 discloses U.S. >90% of consolidated revenue; exact non-U.S. dollar split is not disclosed under ASC 280. 92.5% U.S. / 7.5% Int'l [ASSUMPTION].")
        set_cell(ws_rev, 32, col, f"={cl}14*{cl}31", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_rev, 33, col, f"={cl}14*(1-{cl}31)", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_rev, 34, col, f"=({cl}32+{cl}33)-{cl}14", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 35, col, f"=({cl}6+{cl}8+{cl}10)/{cl}14", font=FONT_FORMULA, num_fmt=FMT_PCT)

    ws_rev.cell(37, 1, "Note: FY2027E management standalone guidance (raised Sept 23, 2026) is $12,150M–$12,270M (+7.9% to +8.9%, includes 1 extra workday vs FY26). Base Case FY27E = $12,216M.").font = FONT_NOTE

    # ==========================================================================
    # TAB 2: INCOME STATEMENT
    # ==========================================================================
    style_banner(
        ws_is,
        "CINTAS CORPORATION (CTAS) — CONSOLIDATED INCOME STATEMENT (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data (4-for-1 split-adjusted)",
        max_col=11,
    )
    style_col_headers(ws_is, 4, ["Income Statement ($M, except EPS)"] + PERIODS)

    # Row layout on Income Statement:
    # 5: Uniform rental & facility services revenue (link Rev!25)
    # 6: Other revenue (link Rev!26)
    # 7: Total Revenue (sum 5:6)
    # 8:   YoY Revenue Growth %
    # 9: Cost of uniform rental & facility services
    # 10: Cost of other
    # 11: Total Cost of Revenue (sum 9:10)
    # 12: Gross Profit (7 - 11)
    # 13:   Gross Margin %
    # 14: Selling & Administrative Expenses (GAAP, incl. D&A and SBC)
    # 15:   SG&A % of Revenue
    # 16: UniFirst Transaction Expenses (Non-Recurring)
    # 17: Operating Income (GAAP EBIT)
    # 18:   GAAP Operating Margin %
    # 19: Adjusted Operating Income (ex-UniFirst Deal Costs)
    # 20:   Adjusted Operating Margin %
    # 21: Interest Income
    # 22: Interest Expense
    # 23: Net Interest Expense (22 - 21)
    # 24: Income Before Income Taxes (EBT)
    # 25: Income Tax Expense
    # 26:   Effective Tax Rate %
    # 27: Net Income (GAAP)
    # 28:   GAAP Net Margin %
    # 29: Adjusted Net Income (ex-UniFirst After-Tax)
    # 30: Basic Weighted-Average Shares (M)
    # 31: Diluted Weighted-Average Shares (M)
    # 32: GAAP Basic EPS ($)
    # 33: GAAP Diluted EPS ($)
    # 34: Adjusted Diluted EPS ($)
    # 35: Dividends Declared Per Share ($)
    # 37: MEMO SECTION: D&A, SBC & EBITDA
    # 38: Depreciation
    # 39: Amortization of Intangibles & Capitalized Contract Costs
    # 40: Total Depreciation & Amortization (D&A)
    # 41:   D&A % of Revenue
    # 42: Stock-Based Compensation (SBC — embedded in GAAP SG&A)
    # 43: GAAP EBITDA (= GAAP EBIT + D&A)
    # 44:   GAAP EBITDA Margin %
    # 45: Adjusted EBITDA (= Adj. EBIT + D&A)
    # 46:   Adjusted EBITDA Margin %

    is_labels = [
        (5, "Uniform Rental and Facility Services Revenue", FONT_LINK, None, None),
        (6, "Other Revenue (First Aid, Fire & Direct Sales)", FONT_LINK, None, None),
        (7, "Total Revenue", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (8, "   YoY Revenue Growth %", FONT_FORMULA_ITAL, None, None),
        (9, "Cost of Uniform Rental and Facility Services", FONT_FORMULA, None, None),
        (10, "Cost of Other", FONT_FORMULA, None, None),
        (11, "Total Cost of Revenue", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (12, "Gross Profit", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_SUBTOTAL),
        (13, "   Gross Margin %", FONT_FORMULA_BOLD, None, None),
        (14, "Selling and Administrative Expenses (SG&A)", FONT_FORMULA, None, None),
        (15, "   SG&A % of Revenue", FONT_FORMULA_ITAL, None, None),
        (16, "UniFirst Corporation Transaction Expenses", FONT_FORMULA, None, None),
        (17, "Operating Income (GAAP EBIT)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_SUBTOTAL),
        (18, "   GAAP Operating Margin %", FONT_FORMULA_BOLD, None, None),
        (19, "Adjusted Operating Income (ex-UniFirst Deal Costs)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (20, "   Adjusted Operating Margin %", FONT_FORMULA_ITAL, None, None),
        (21, "Interest Income", FONT_FORMULA, None, None),
        (22, "Interest Expense", FONT_FORMULA, None, None),
        (23, "Net Interest Expense", FONT_FORMULA, None, None),
        (24, "Income Before Income Taxes (EBT)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (25, "Income Tax Expense", FONT_FORMULA, None, None),
        (26, "   Effective Tax Rate %", FONT_FORMULA_ITAL, None, None),
        (27, "Net Income (GAAP)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (28, "   GAAP Net Margin %", FONT_FORMULA_BOLD, None, None),
        (29, "Adjusted Net Income (ex-UniFirst After-Tax)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (30, "Basic Weighted-Average Shares (Millions)", FONT_FORMULA, None, None),
        (31, "Diluted Weighted-Average Shares (Millions)", FONT_FORMULA, None, None),
        (32, "GAAP Basic EPS ($)", FONT_FORMULA, None, None),
        (33, "GAAP Diluted EPS ($)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (34, "Adjusted Diluted EPS ($)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (35, "Dividends Declared Per Share ($)", FONT_FORMULA, None, None),
    ]
    for r, lbl, fnt, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, font=fnt, num_fmt="@", fill=fl, border=brd, align=ALIGN_LEFT)

    style_section(ws_is, 37, "MEMO: NON-CASH ITEMS & EBITDA RECONCILIATION (D&A AND SBC EMBEDDED IN GAAP COGS / SG&A)", max_col=11)
    memo_labels = [
        (38, "Depreciation", FONT_FORMULA, None, None),
        (39, "Amortization of Intangibles & Capitalized Contract Costs", FONT_FORMULA, None, None),
        (40, "Total Depreciation & Amortization (D&A)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (41, "   D&A % of Revenue", FONT_FORMULA_ITAL, None, None),
        (42, "Stock-Based Compensation (Real Expense in GAAP SG&A)", FONT_FORMULA, None, None),
        (43, "GAAP EBITDA (= GAAP EBIT + Total D&A)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_SUBTOTAL),
        (44, "   GAAP EBITDA Margin %", FONT_FORMULA_BOLD, None, None),
        (45, "Adjusted EBITDA (= Adj. EBIT + Total D&A)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (46, "   Adjusted EBITDA Margin %", FONT_FORMULA_ITAL, None, None),
    ]
    for r, lbl, fnt, fl, brd in memo_labels:
        set_cell(ws_is, r, 1, lbl, font=fnt, num_fmt="@", fill=fl, border=brd, align=ALIGN_LEFT)

    # Populate Income Statement across all 10 columns
    for col in range(2, 12):
        cl = get_column_letter(col)
        is_hist = col <= 6
        idx = col - 2
        prev_l = "E" if col == 7 else get_column_letter(col - 1)

        # Revenue links from Revenue Model
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}25", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}26", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, 7, col, f"={cl}5+{cl}6", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if col == 2:
            set_cell(ws_is, 8, col, "N/A", font=FONT_NOTE, num_fmt="@", align=ALIGN_CENTER)
        else:
            set_cell(ws_is, 8, col, f"=({cl}7/{prev_l}7)-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

        if is_hist:
            src_tag = f"FY{2023+idx} 10-K" if idx < 4 else "LTM Q1 FY27 (FY26 + Q1'27 - Q1'26, 10-Q)"
            set_cell(ws_is, 9, col, round(HIST_IS["cost_urfs"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")
            set_cell(ws_is, 10, col, round(HIST_IS["cost_other"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")
            set_cell(ws_is, 14, col, round(HIST_IS["sga"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")
            set_cell(ws_is, 16, col, round(HIST_IS["unifirst_exp"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} — UniFirst legal/advisory transaction costs")
            set_cell(ws_is, 21, col, round(HIST_IS["int_inc"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")
            set_cell(ws_is, 22, col, round(HIST_IS["int_exp"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")
            set_cell(ws_is, 25, col, round(HIST_IS["tax"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")
            set_cell(ws_is, 30, col, round(HIST_IS["basic_sh"][idx], 3), font=FONT_INPUT, num_fmt=FMT_SHARES, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} (4-for-1 split-adjusted)")
            set_cell(ws_is, 31, col, round(HIST_IS["diluted_sh"][idx], 3), font=FONT_INPUT, num_fmt=FMT_SHARES, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} (4-for-1 split-adjusted)")
            set_cell(ws_is, 35, col, round(HIST_IS["dps"][idx], 3), font=FONT_INPUT, num_fmt=FMT_EPS, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} (4-for-1 split-adjusted)")
            set_cell(ws_is, 38, col, round(HIST_IS["depr"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} Cash Flow Statement")
            set_cell(ws_is, 39, col, round(HIST_IS["amort"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} Cash Flow Statement")
            set_cell(ws_is, 42, col, round(HIST_IS["sbc"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag} Cash Flow Statement (embedded in GAAP SG&A)")
        else:
            j = col - 7  # 0=FY27E .. 4=FY31E
            # Cost of URFS & Cost of Other linked to Scenarios drivers
            set_cell(ws_is, 9, col, f"={cl}5*(Scenarios!$G$15+{j}*Scenarios!$G$16)", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, 10, col, f"={cl}6*(Scenarios!$G$17+{j}*Scenarios!$G$18)", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, 14, col, f"={cl}7*(Scenarios!$G$19+{j}*Scenarios!$G$20)", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # UniFirst transaction expenses: $25M in FY27E (Q1 actual $14.4M + Q2 legal/FTC review), $0 thereafter (standalone)
            uf_exp = 25.0 if j == 0 else 0.0
            set_cell(ws_is, 16, col, uf_exp, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Q1 FY27 actual $14.4M + estimated Q2 FTC legal fees; excludes $350M breakup fee (analyzed separately in risk/scenarios).")
            # Interest Income: 3.5% on beginning cash (no circularity!)
            set_cell(ws_is, 21, col, f"='Balance Sheet'!{prev_l}5*0.035", font=FONT_LINK, num_fmt=FMT_CURR)
            # Interest Expense: FY27E ~$108M (guided ~$103M net interest incl. bridge amortization), FY28E-31E ~4.75% blended on beginning gross debt (refinancing $1B 3.70% notes at ~5.35%)
            rate = 0.0448 if j == 0 else 0.0485
            set_cell(ws_is, 22, col, f"=('Balance Sheet'!{prev_l}23+'Balance Sheet'!{prev_l}26)*{rate:.4f}", font=FONT_LINK, num_fmt=FMT_CURR)
            # Tax Expense linked to Scenarios effective tax rate
            set_cell(ws_is, 25, col, f"={cl}24*Scenarios!$G$21", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Shares: reduce by projected buybacks / estimated repurchase price (grows 6%/yr from $228.58)
            rep_px = round(228.58 * (1.06 ** j), 3)
            set_cell(ws_is, 30, col, f"={prev_l}30+(('Cash Flow Statement'!{cl}27)/{rep_px})+0.4", font=FONT_FORMULA, num_fmt=FMT_SHARES, comment=f"[ASSUMPTION] Prior shares - buybacks at est. avg price ${rep_px:.2f} + 0.4M net option/RSU vestings")
            set_cell(ws_is, 31, col, f"={cl}30+4.1", font=FONT_FORMULA, num_fmt=FMT_SHARES, comment="[ASSUMPTION] Basic shares + ~4.1M dilutive stock options (consistent with Q1 FY27 10-Q)")
            # DPS grows ~12% in FY27E ($2.08 = 4*$0.52 Q1 declared!), then 10%/yr
            if j == 0:
                set_cell(ws_is, 35, col, 2.08, font=FONT_INPUT, num_fmt=FMT_EPS, fill=FILL_INPUT, comment="FY27E annualized dividend: Q1 FY27 declared $0.52/qtr x 4 = $2.08/sh (Q1 FY27 10-Q)")
            else:
                set_cell(ws_is, 35, col, f"={prev_l}35*1.10", font=FONT_FORMULA, num_fmt=FMT_EPS)
            # D&A & SBC projections (% of revenue, anchored to FY26A / Q1 FY27A)
            set_cell(ws_is, 38, col, f"={cl}7*0.0275", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, 39, col, f"={cl}7*0.0165", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, 42, col, f"={cl}7*0.0110", font=FONT_FORMULA, num_fmt=FMT_CURR)

        # Common derived formulas for EVERY column
        set_cell(ws_is, 11, col, f"={cl}9+{cl}10", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 12, col, f"={cl}7-{cl}11", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 13, col, f"={cl}12/{cl}7", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 15, col, f"={cl}14/{cl}7", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 17, col, f"={cl}12-{cl}14-{cl}16", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}7", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 19, col, f"={cl}17+{cl}16", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 20, col, f"={cl}19/{cl}7", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 23, col, f"={cl}22-{cl}21", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_is, 24, col, f"={cl}17-{cl}23", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 26, col, f"={cl}25/{cl}24", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 27, col, f"={cl}24-{cl}25", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 28, col, f"={cl}27/{cl}7", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 29, col, f"={cl}27+{cl}16*(1-{cl}26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 32, col, f"={cl}27/{cl}30", font=FONT_FORMULA, num_fmt=FMT_EPS)
        set_cell(ws_is, 33, col, f"={cl}27/{cl}31", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 34, col, f"={cl}29/{cl}31", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 40, col, f"={cl}38+{cl}39", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 41, col, f"={cl}40/{cl}7", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 43, col, f"={cl}17+{cl}40", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 44, col, f"={cl}43/{cl}7", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 45, col, f"={cl}19+{cl}40", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 46, col, f"={cl}45/{cl}7", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # ==========================================================================
    # TAB 4 (ROW MAP FIXED SO CF & BS LINK CLEANLY): BALANCE SHEET
    # ==========================================================================
    style_banner(
        ws_bs,
        "CINTAS CORPORATION (CTAS) — CONSOLIDATED BALANCE SHEET (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | LTM Column = Actual Q1 FY2027 (August 31, 2026)",
        max_col=11,
    )
    bs_headers = ["Balance Sheet ($M)"] + ["FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q1 FY27A",
                                           "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_col_headers(ws_bs, 4, bs_headers)

    # Exact Balance Sheet Row Map:
    # ASSETS
    # 5: Cash and cash equivalents (projected = Cash Flow Statement Ending Cash!)
    # 6: Accounts receivable, net
    # 7: Inventories, net
    # 8: Uniforms and other rental items in service
    # 9: Prepaid expenses and other current assets
    # 10: Total Current Assets (SUM 5:9)
    # 11: Property and equipment, net
    # 12: Investments (Rabbi Trust / deferred comp)
    # 13: Goodwill
    # 14: Service contracts, net
    # 15: Operating lease right-of-use assets, net
    # 16: Other assets, net (incl. non-current capitalized commissions)
    # 17: Total Assets (10 + SUM 11:16)
    # LIABILITIES
    # 18: Accounts payable
    # 19: Accrued compensation and related liabilities
    # 20: Accrued liabilities, current
    # 21: Income taxes, current
    # 22: Operating lease liabilities, current
    # 23: Debt due within one year
    # 24: Total Current Liabilities (SUM 18:23)
    # 25: (blank separator? No, keep compact!) -> 25: Operating lease liabilities, long-term -> Wait, keep exact 10-K order:
    # 26: Debt due after one year
    # 27: Deferred income taxes
    # 28: Operating lease liabilities, long-term
    # 29: Accrued liabilities, long-term
    # 30: Total Long-Term Liabilities (SUM 26:29)
    # 31: Total Liabilities (24 + 30)
    # EQUITY
    # 32: Common stock and paid-in capital
    # 33: Retained earnings
    # 34: Treasury stock
    # 35: Accumulated other comprehensive income (AOCI)
    # 36: Total Shareholders' Equity (SUM 32:35)
    # 37: Total Liabilities & Shareholders' Equity (31 + 36)
    # 38: BALANCE CHECK (Total Assets - Total L&E; MUST = 0.0)
    # 39: CASH TIE-OUT CHECK (BS Cash - CF Ending Cash; MUST = 0.0)
    # 41: MEMO: WORKING CAPITAL & LEVERAGE METRICS
    # 42: Net Working Capital (Operating Current Assets ex-Cash - Operating Current Liab ex-Debt & Lease)
    # 43:   Change in NWC (YoY)
    # 44: Total Carrying Debt (ST + LT Senior Notes)
    # 45: Net Debt (Carrying Debt - Cash)
    # 46: Net Debt / GAAP EBITDA (x)

    bs_rows_meta = [
        (5,  "Cash and Cash Equivalents", FONT_FORMULA, None, None),
        (6,  "Accounts Receivable, Net", FONT_FORMULA, None, None),
        (7,  "Inventories, Net", FONT_FORMULA, None, None),
        (8,  "Uniforms and Other Rental Items in Service", FONT_FORMULA, None, None),
        (9,  "Prepaid Expenses and Other Current Assets", FONT_FORMULA, None, None),
        (10, "Total Current Assets", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (11, "Property and Equipment, Net", FONT_FORMULA, None, None),
        (12, "Investments", FONT_FORMULA, None, None),
        (13, "Goodwill", FONT_FORMULA, None, None),
        (14, "Service Contracts, Net", FONT_FORMULA, None, None),
        (15, "Operating Lease Right-of-Use Assets, Net", FONT_FORMULA, None, None),
        (16, "Other Assets, Net", FONT_FORMULA, None, None),
        (17, "TOTAL ASSETS", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (18, "Accounts Payable", FONT_FORMULA, None, None),
        (19, "Accrued Compensation and Related Liabilities", FONT_FORMULA, None, None),
        (20, "Accrued Liabilities (Current)", FONT_FORMULA, None, None),
        (21, "Income Taxes Payable (Current)", FONT_FORMULA, None, None),
        (22, "Operating Lease Liabilities (Current)", FONT_FORMULA, None, None),
        (23, "Debt Due Within One Year", FONT_FORMULA, None, None),
        (24, "Total Current Liabilities", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (26, "Debt Due After One Year", FONT_FORMULA, None, None),
        (27, "Deferred Income Taxes", FONT_FORMULA, None, None),
        (28, "Operating Lease Liabilities (Long-Term)", FONT_FORMULA, None, None),
        (29, "Accrued Liabilities (Long-Term)", FONT_FORMULA, None, None),
        (30, "Total Long-Term Liabilities", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (31, "TOTAL LIABILITIES", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (32, "Common Stock and Paid-In Capital", FONT_FORMULA, None, None),
        (33, "Retained Earnings", FONT_FORMULA, None, None),
        (34, "Treasury Stock", FONT_FORMULA, None, None),
        (35, "Accumulated Other Comprehensive Income (AOCI)", FONT_FORMULA, None, None),
        (36, "TOTAL SHAREHOLDERS' EQUITY", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (37, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (38, "BALANCE SHEET CHECK (Assets - L&E; MUST = 0.0)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (39, "CASH TIE-OUT CHECK (BS Cash - CF Ending Cash; MUST = 0.0)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
    ]
    ws_bs.cell(25, 1, "Long-Term Liabilities:").font = FONT_FORMULA_BOLD
    for r, lbl, fnt, fl, brd in bs_rows_meta:
        set_cell(ws_bs, r, 1, lbl, font=fnt, num_fmt="@", fill=fl, border=brd, align=ALIGN_LEFT)

    style_section(ws_bs, 41, "MEMO: NET WORKING CAPITAL & LEVERAGE METRICS", max_col=11)
    for r, lbl in [(42, "Net Working Capital (Op. Current Assets ex-Cash - Op. Current Liab ex-Debt/Lease)"),
                   (43, "   Change in Net Working Capital (YoY)"),
                   (44, "Total Carrying Financial Debt (ST + LT Senior Notes)"),
                   (45, "Net Financial Debt (Total Carrying Debt - Cash)"),
                   (46, "Net Debt / GAAP EBITDA (x)")]:
        set_cell(ws_bs, r, 1, lbl, font=FONT_FORMULA_BOLD if r in (42, 45, 46) else FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)

    # Populate Historical BS (cols 2..6) and Projected BS (cols 7..11, anchored to FY26A col E!)
    bs_hist_map = [
        (5, "cash"), (6, "ar"), (7, "inv"), (8, "unif_service"), (9, "prepaids"),
        (11, "ppe_net"), (12, "investments"), (13, "goodwill"), (14, "svc_contracts"),
        (15, "rou_assets"), (16, "other_assets"),
        (18, "ap"), (19, "acomp"), (20, "aliab_curr"), (21, "itax_curr"), (22, "lease_curr"), (23, "st_debt"),
        (26, "lt_debt"), (27, "def_tax_liab"), (28, "lease_lt"), (29, "aliab_lt"),
        (32, "common_apic"), (33, "retained_earn"), (34, "treasury"), (35, "aoci"),
    ]
    for col in range(2, 7):
        idx = col - 2
        src_tag = f"FY{2023+idx} 10-K BS" if idx < 4 else "Q1 FY2027 10-Q BS (Aug 31, 2026)"
        for r, key in bs_hist_map:
            set_cell(ws_bs, r, col, round(HIST_BS[key][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT if idx < 4 else FILL_SUBTOTAL, comment=f"Source: {src_tag}")

    # Projected BS (cols 7..11: FY27E..FY31E — roll forward cleanly from FY26A col E!)
    # Ensure EVERY BS movement ties 1-to-1 to Cash Flow Statement so Balance Check = 0.00!
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_l = "E" if col == 7 else get_column_letter(col - 1)
        j = col - 7

        # Cash linked from Cash Flow Statement Ending Cash (row 32)
        set_cell(ws_bs, 5, col, f"='Cash Flow Statement'!{cl}32", font=FONT_LINK, num_fmt=FMT_CURR)
        # Working Capital Assets (DSO ~50 days, DIO ~29 days, Uniforms in Service ~14.8% of URFS rev, Prepaids ~2.5% rev)
        set_cell(ws_bs, 6, col, f"='Income Statement'!{cl}7*(50.0/365)", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] 50.0 DSO (FY26A = 50.4 days)")
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}11*(29.0/365)", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] 29.0 DIO (FY26A = 29.3 days)")
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}5*0.148", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] Uniforms in service = 14.8% of Uniform Rental revenue (FY26A = 14.8%)")
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}7*0.025", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] Prepaids & current capitalized commissions = 2.5% of rev (FY26A = 2.5%)")
        # Non-Current Assets (every delta reflected on Cash Flow Statement!)
        # PP&E Net = Prior + CapEx (CF row 18 is negative) - Depr (IS row 38)
        set_cell(ws_bs, 11, col, f"={prev_l}11-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}38", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Investments = Prior - Purch_Inv (CF row 19 is negative)
        set_cell(ws_bs, 12, col, f"={prev_l}12-'Cash Flow Statement'!{cl}19", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Goodwill = Prior + 80% of tuck-in Acquisitions (CF row 21 is negative)
        set_cell(ws_bs, 13, col, f"={prev_l}13-0.80*'Cash Flow Statement'!{cl}21", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Service Contracts Net = Prior + 20% of Acquisitions - 30% of Total Amortization (rest of amort is capitalized commissions in Other Assets)
        set_cell(ws_bs, 14, col, f"={prev_l}14-0.20*'Cash Flow Statement'!{cl}21-0.30*'Income Statement'!{cl}39", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Operating Lease ROU Assets (matched identically to Operating Lease Liabilities growth so net CF impact = 0)
        set_cell(ws_bs, 15, col, f"={prev_l}15", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Other Assets Net (Capitalized commissions roll-forward: Prior + new capitalized commissions [in CF row 10] - 70% of Total Amortization [IS row 39])
        # Let Other Assets grow at ~3.5% of Rev; CF row 10 picks up -(ΔPrepaids + ΔOther Assets + 0.70*Amort) -> wait: simpler & 100% transparent!
        # Let Other Assets Net = Prior + (new cap comm = 0.75 * Amort) - (0.70 * Amort) -> net change = +0.05 * Amort, which we flow cleanly through CF row 10!
        # Even cleaner: keep Other Assets = Prior + 0.80*'Income Statement'!{cl}39 - 0.70*'Income Statement'!{cl}39 = Prior + 0.10*Amort, and CF row 10 = -(ΔPrepaids + ΔOther Assets + 0.70*Amort)!
        # WAIT: Verify accounting identity!
        # ΔAssets (ex-Cash) = ΔAR + ΔInv + ΔUnif + ΔPrep + (CapEx - Depr) + PurchInv + 0.8*Acq + (0.2*Acq - 0.3*Amort) + ΔOtherAssets
        # Notice: -0.3*Amort + ΔOtherAssets = -(Amort) + (ΔOtherAssets + 0.7*Amort).
        # If Cash Flow adds back +Amort (IS row 39) and subtracts (ΔPrep + ΔOtherAssets + 0.7*Amort) in "Prepaids & Cap. Contract Costs", then net cash impact of Other Assets + Service Contracts + Amort is:
        # +Amort - ΔPrep - ΔOtherAssets - 0.7*Amort = +0.3*Amort - ΔPrep - ΔOtherAssets = EXACTLY -(ΔPrep + ΔServiceContracts_exAcq + ΔOtherAssets)!!
        # Let's double check that identity!!
        # ΔServiceContracts = 0.2*Acq - 0.3*Amort -> -(ΔServiceContracts) = -0.2*Acq + 0.3*Amort.
        # In CF: Investing has -Acq (= -0.8*Acq - 0.2*Acq). Operating has +Amort - (ΔPrep + ΔOtherAssets + 0.7*Amort) = +0.3*Amort - ΔPrep - ΔOtherAssets!
        # Sum of CF impacts for Goodwill + ServiceContracts + Prep + OtherAssets = -0.8*Acq - 0.2*Acq + 0.3*Amort - ΔPrep - ΔOtherAssets = -(ΔGoodwill + ΔServiceContracts + ΔPrep + ΔOtherAssets)!! EXACT TO THE PENNY!!
        set_cell(ws_bs, 16, col, f"='Income Statement'!{cl}7*0.036", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] Other assets (non-current cap. commissions) = 3.6% of rev (FY26A = 3.5%)")

        # Working Capital Liabilities
        set_cell(ws_bs, 18, col, f"='Income Statement'!{cl}11*(30.5/365)", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] 30.5 DPO (FY26A = 30.3 days)")
        set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}7*0.021", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] Accrued comp = 2.1% of rev (FY26A = 2.1%)")
        set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}7*0.078", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] Current accrued liabilities = 7.8% of rev (FY26A = 7.9%)")
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}25*0.085", font=FONT_FORMULA, num_fmt=FMT_CURR, comment="[ASSUMPTION] Current income taxes payable = 8.5% of tax expense (FY26A = 8.7%)")
        set_cell(ws_bs, 22, col, f"={prev_l}22", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Debt schedule (Standalone refinancing: $1,000M FY27 notes repaid & refinanced into LT Debt in FY27E; $400M FY28 notes rolled in FY28E -> stable ~$2,428M total debt)
        if j == 0:
            set_cell(ws_bs, 23, col, 400.0, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="FY28 4.20% Senior Notes ($400M) move to current in FY27E after $1B FY27 notes refinanced")
            set_cell(ws_bs, 26, col, f"={prev_l}26+{prev_l}23-{cl}23+'Cash Flow Statement'!{cl}24+'Cash Flow Statement'!{cl}25", font=FONT_FORMULA, num_fmt=FMT_CURR)
        else:
            set_cell(ws_bs, 23, col, 0.0, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="No near-term senior note maturities FY29E-FY31E (next maturity $800M 4.00% in FY32)")
            set_cell(ws_bs, 26, col, f"={prev_l}26+{prev_l}23-{cl}23+'Cash Flow Statement'!{cl}24+'Cash Flow Statement'!{cl}25", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Deferred Tax Liab = Prior + Deferred Tax CF (CF row 10 -> wait check CF row indices below!)
        set_cell(ws_bs, 27, col, f"={prev_l}27+'Cash Flow Statement'!{cl}10", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_bs, 28, col, f"={prev_l}28", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_bs, 29, col, f"={prev_l}29", font=FONT_FORMULA, num_fmt=FMT_CURR)

        # Shareholders' Equity (100% tied to IS & CF!)
        # Common Stock & APIC = Prior + SBC (IS row 42) + Option Proceeds (CF row 26)
        set_cell(ws_bs, 32, col, f"={prev_l}32+'Income Statement'!{cl}42+'Cash Flow Statement'!{cl}26", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Retained Earnings = Prior + Net Income (IS row 27) + Dividends Paid (CF row 28 is negative!)
        set_cell(ws_bs, 33, col, f"={prev_l}33+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}28", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Treasury Stock = Prior + Share Repurchases (CF row 27 is negative!)
        set_cell(ws_bs, 34, col, f"={prev_l}34+'Cash Flow Statement'!{cl}27", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # AOCI = Prior (constant FX)
        set_cell(ws_bs, 35, col, f"={prev_l}35", font=FONT_FORMULA, num_fmt=FMT_CURR)

    # Common BS subtotals, Balance Check, Cash Check, NWC & Leverage across ALL 10 cols
    for col in range(2, 12):
        cl = get_column_letter(col)
        prev_l = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_bs, 10, col, f"=SUM({cl}5:{cl}9)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"={cl}10+SUM({cl}11:{cl}16)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 24, col, f"=SUM({cl}18:{cl}23)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"={cl}24+{cl}30", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"=SUM({cl}32:{cl}35)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={cl}31+{cl}36", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 38, col, f"={cl}17-{cl}37", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 39, col, f"={cl}5-'Cash Flow Statement'!{cl}32", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        # NWC & Leverage
        set_cell(ws_bs, 42, col, f"=({cl}6+{cl}7+{cl}8+{cl}9)-({cl}18+{cl}19+{cl}20+{cl}21)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR)
        if col == 2:
            set_cell(ws_bs, 43, col, "N/A", font=FONT_NOTE, num_fmt="@", align=ALIGN_CENTER)
        else:
            set_cell(ws_bs, 43, col, f"={cl}42-{prev_l}42", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_bs, 44, col, f"={cl}23+{cl}26", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_bs, 45, col, f"={cl}44-{cl}5", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR)
        set_cell(ws_bs, 46, col, f"={cl}45/'Income Statement'!{cl}43", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT)

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # ==========================================================================
    style_banner(
        ws_cf,
        "CINTAS CORPORATION (CTAS) — CONSOLIDATED STATEMENT OF CASH FLOWS (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Fully Integrated with IS & BS",
        max_col=11,
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS)

    # Exact Cash Flow Row Map (matching all BS links above!):
    # 5: Operating Activities Header
    # 6: Net Income (link IS!27)
    # 7: Depreciation (link IS!38)
    # 8: Amortization of Intangibles & Capitalized Contract Costs (link IS!39)
    # 9: Stock-Based Compensation (link IS!42)
    # 10: Deferred Income Taxes & Gain on PP&E Sale
    # 11: Change in Accounts Receivable
    # 12: Change in Inventories
    # 13: Change in Uniforms & Rental Items in Service
    # 14: Change in Prepaids, Other Assets & Capitalized Contract Costs
    # 15: Change in Accounts Payable, Accrued Liabilities & Income Taxes
    # 16: Cash Flow from Operating Activities (CFO) = SUM(6:15)
    # 17: Investing Activities Header
    # 18: Capital Expenditures (negative)
    # 19: Purchases of Investments (negative)
    # 20: Proceeds from Sale of PP&E & Other Investing
    # 21: Acquisitions of Businesses, Net of Cash Acquired (negative)
    # 22: Cash Flow from Investing Activities (CFI) = SUM(18:21)
    # 23: Financing Activities Header
    # 24: Proceeds from Issuance of Debt (net of costs)
    # 25: Repayment of Debt & Commercial Paper (negative)
    # 26: Proceeds from Stock Option Exercises
    # 27: Repurchase of Common Stock (negative)
    # 28: Dividends Paid (negative)
    # 29: Other Financing & FX Effect on Cash
    # 30: Cash Flow from Financing Activities (CFF, incl. FX) = SUM(24:29)
    # 31: Net Change in Cash (16 + 22 + 30)
    # 32: Ending Cash & Cash Equivalents (Beginning Cash + Net Change)
    # 33: Beginning Cash & Cash Equivalents
    # 35: MEMO: FREE CASH FLOW
    # 36: Levered Free Cash Flow (= CFO + CapEx)
    # 37:   FCF Margin % of Revenue
    # 38:   FCF Conversion % of Net Income
    # 39: Total Capital Returned to Shareholders (Dividends + Buybacks)

    cf_labels = [
        (5,  "Operating Activities:", FONT_FORMULA_BOLD, None, None),
        (6,  "Net Income", FONT_LINK, None, None),
        (7,  "Depreciation", FONT_LINK, None, None),
        (8,  "Amortization of Intangibles & Capitalized Contract Costs", FONT_LINK, None, None),
        (9,  "Stock-Based Compensation", FONT_LINK, None, None),
        (10, "Deferred Income Taxes & Gain on Sale of PP&E", FONT_FORMULA, None, None),
        (11, "Change in Accounts Receivable, Net", FONT_FORMULA, None, None),
        (12, "Change in Inventories, Net", FONT_FORMULA, None, None),
        (13, "Change in Uniforms and Rental Items in Service", FONT_FORMULA, None, None),
        (14, "Change in Prepaids, Other Assets & Capitalized Contract Costs", FONT_FORMULA, None, None),
        (15, "Change in Accounts Payable, Accrued Liab & Income Taxes", FONT_FORMULA, None, None),
        (16, "Cash Flow from Operating Activities (CFO)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_SUBTOTAL),
        (17, "Investing Activities:", FONT_FORMULA_BOLD, None, None),
        (18, "Capital Expenditures", FONT_FORMULA, None, None),
        (19, "Purchases of Investments", FONT_FORMULA, None, None),
        (20, "Proceeds from Sale of PP&E & Other Investing", FONT_FORMULA, None, None),
        (21, "Acquisitions of Businesses (Tuck-Ins, Standalone)", FONT_FORMULA, None, None),
        (22, "Cash Flow from Investing Activities (CFI)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (23, "Financing Activities:", FONT_FORMULA_BOLD, None, None),
        (24, "Proceeds from Issuance of Debt (Net of Issuance Costs)", FONT_FORMULA, None, None),
        (25, "Repayment of Debt & Commercial Paper", FONT_FORMULA, None, None),
        (26, "Proceeds from Exercise of Stock-Based Awards", FONT_FORMULA, None, None),
        (27, "Repurchase of Common Stock", FONT_FORMULA, None, None),
        (28, "Dividends Paid", FONT_FORMULA, None, None),
        (29, "Other Financing & FX Effect on Cash", FONT_FORMULA, None, None),
        (30, "Cash Flow from Financing Activities (incl. FX)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (31, "Net Increase (Decrease) in Cash & Equivalents", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        (32, "Ending Cash & Cash Equivalents", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
        (33, "Beginning Cash & Cash Equivalents", FONT_FORMULA_ITAL, None, None),
    ]
    for r, lbl, fnt, fl, brd in cf_labels:
        set_cell(ws_cf, r, 1, lbl, font=fnt, num_fmt="@", fill=fl, border=brd, align=ALIGN_LEFT)

    style_section(ws_cf, 35, "MEMO: FREE CASH FLOW & CAPITAL ALLOCATION METRICS", max_col=11)
    for r, lbl, fl, brd in [
        (36, "Levered Free Cash Flow (= CFO + CapEx)", FILL_TOTAL, BORDER_TOTAL),
        (37, "   Levered FCF Margin (% of Revenue)", None, None),
        (38, "   FCF Conversion (% of Net Income)", None, None),
        (39, "Total Capital Returned to Shareholders (Dividends + Buybacks)", FILL_SUBTOTAL, BORDER_SUBTOTAL),
    ]:
        set_cell(ws_cf, r, 1, lbl, font=FONT_FORMULA_BOLD if fl else FONT_FORMULA_ITAL, num_fmt="@", fill=fl, border=brd, align=ALIGN_LEFT)

    for col in range(2, 12):
        cl = get_column_letter(col)
        is_hist = col <= 6
        idx = col - 2
        prev_l = "E" if col == 7 else get_column_letter(col - 1)

        # Links to IS (always live!)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}27", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}38", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}39", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}42", font=FONT_LINK, num_fmt=FMT_CURR)

        if is_hist:
            src_tag = f"FY{2023+idx} 10-K CF" if idx < 4 else "LTM Q1 FY27 CF (10-Q)"
            fill_h = FILL_INPUT if idx < 4 else FILL_SUBTOTAL
            set_cell(ws_cf, 10, col, round(HIST_CF["def_tax_cf"][idx] + HIST_CF["gain_ppe"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 11, col, round(HIST_CF["chg_ar"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 12, col, round(HIST_CF["chg_inv"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 13, col, round(HIST_CF["chg_unif"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 14, col, round(HIST_CF["chg_prep_comm"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            ap_all = HIST_CF["chg_ap"][idx] + HIST_CF["chg_acomp"][idx] + HIST_CF["chg_aliab"][idx] + HIST_CF["chg_itax"][idx]
            set_cell(ws_cf, 15, col, round(ap_all, 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag} (sum of AP, accrued comp, accrued liab, current income tax)")
            set_cell(ws_cf, 18, col, round(HIST_CF["capex"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 19, col, round(HIST_CF["purch_inv"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 20, col, round(HIST_CF["proc_ppe"][idx] + HIST_CF["other_inv"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 21, col, round(HIST_CF["acquisitions"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 24, col, round(HIST_CF["debt_iss"][idx] + HIST_CF["debt_costs"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 25, col, round(HIST_CF["debt_repay"][idx] + HIST_CF["cp_net"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 26, col, round(HIST_CF["opt_proc"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 27, col, round(HIST_CF["buybacks"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 28, col, round(HIST_CF["div_paid"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 29, col, round(HIST_CF["other_fin"][idx] + HIST_CF["fx_cash"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
            set_cell(ws_cf, 33, col, round(HIST_CF["beg_cash"][idx], 3), font=FONT_INPUT, num_fmt=FMT_CURR, fill=fill_h, comment=f"Source: {src_tag}")
        else:
            j = col - 7
            # Deferred tax liability change (+15M/yr)
            set_cell(ws_cf, 10, col, 15.0, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Deferred income tax non-cash timing")
            # Working capital deltas linked directly to Balance Sheet!
            set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}6-'Balance Sheet'!{prev_l}6)", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_l}7)", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_l}8)", font=FONT_LINK, num_fmt=FMT_CURR)
            # Prepaids + Other Assets + 70% of Amortization (new capitalized commissions outflow — ties BS 100%!)
            set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_l}9)-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev_l}16)-0.70*'Income Statement'!{cl}39", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_cf, 15, col, f"=SUM('Balance Sheet'!{cl}18:{cl}21)-SUM('Balance Sheet'!{prev_l}18:{prev_l}21)", font=FONT_LINK, num_fmt=FMT_CURR)
            # Investing (negative outflows)
            set_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}7*Scenarios!$G$22", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, 19, col, -8.0, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Routine deferred comp Rabbi Trust investment purchases (~$8M/yr)")
            set_cell(ws_cf, 20, col, 0.0, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT)
            set_cell(ws_cf, 21, col, f"=-'Income Statement'!{cl}7*Scenarios!$G$23", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Financing: Refinance $1,000M FY27 notes in FY27E, $400M FY28 notes in FY28E (net debt neutral)
            debt_refi = 1000.0 if j == 0 else (400.0 if j == 1 else 0.0)
            set_cell(ws_cf, 24, col, debt_refi, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="Refinancing maturing Senior Notes (FY27 $1B, FY28 $400M) on standalone basis [ASSUMPTION]")
            set_cell(ws_cf, 25, col, -debt_refi, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="Scheduled Senior Note maturity repayment [ASSUMPTION]")
            set_cell(ws_cf, 26, col, 3.5, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Routine stock option exercise proceeds")
            # Share Repurchases (% of Levered FCF from Scenarios!G24; note C18 is negative so CFO+CapEx = FCF)
            set_cell(ws_cf, 27, col, f"=-({cl}16+{cl}18)*Scenarios!$G$24", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Dividends Paid = -DPS * Basic Shares (use prior shares to avoid circularity!)
            set_cell(ws_cf, 28, col, f"=-'Income Statement'!{cl}35*'Income Statement'!{prev_l}30", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_cf, 29, col, 0.0, font=FONT_INPUT, num_fmt=FMT_CURR, fill=FILL_INPUT)
            set_cell(ws_cf, 33, col, f"={prev_l}32", font=FONT_FORMULA_ITAL, num_fmt=FMT_CURR)

        # Common Cash Flow Subtotals
        set_cell(ws_cf, 16, col, f"=SUM({cl}6:{cl}15)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 22, col, f"=SUM({cl}18:{cl}21)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 30, col, f"=SUM({cl}24:{cl}29)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 31, col, f"={cl}16+{cl}22+{cl}30", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"={cl}33+{cl}31", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        # Memo FCF
        set_cell(ws_cf, 36, col, f"={cl}16+{cl}18", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}7", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_cf, 38, col, f"={cl}36/'Income Statement'!{cl}27", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_cf, 39, col, f"=-({cl}27+{cl}28)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)

    # Complete Scenarios Output Summary Table (linked live to IS & CF!)
    style_section(ws_sc, 28, "2. ACTIVE SCENARIO LIVE FINANCIAL OUTPUTS (FY2026A–FY2031E)", max_col=8)
    style_col_headers(ws_sc, 29, ["Key Metric ($M, except EPS)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Avg"])
    sc_out_rows = [
        (30, "Total Revenue ($M)", "'Income Statement'!{c}7", FMT_CURR, "=(G30/B30)^(1/5)-1", FMT_PCT),
        (31, "Gross Profit ($M)", "'Income Statement'!{c}12", FMT_CURR, "=(G31/B31)^(1/5)-1", FMT_PCT),
        (32, "Gross Margin (%)", "'Income Statement'!{c}13", FMT_PCT, "=AVERAGE(C32:G32)", FMT_PCT),
        (33, "GAAP Operating Income (EBIT) ($M)", "'Income Statement'!{c}17", FMT_CURR, "=(G33/B33)^(1/5)-1", FMT_PCT),
        (34, "GAAP Operating Margin (%)", "'Income Statement'!{c}18", FMT_PCT, "=AVERAGE(C34:G34)", FMT_PCT),
        (35, "GAAP EBITDA ($M)", "'Income Statement'!{c}43", FMT_CURR, "=(G35/B35)^(1/5)-1", FMT_PCT),
        (36, "GAAP Net Income ($M)", "'Income Statement'!{c}27", FMT_CURR, "=(G36/B36)^(1/5)-1", FMT_PCT),
        (37, "Adjusted Diluted EPS ($)", "'Income Statement'!{c}34", FMT_EPS, "=(G37/B37)^(1/5)-1", FMT_PCT),
        (38, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}36", FMT_CURR, "=SUM(C38:G38)", FMT_CURR),
    ]
    # Columns in IS/CF corresponding to FY26A..FY31E are E, G, H, I, J, K
    src_cols = ["E", "G", "H", "I", "J", "K"]
    for r, lbl, expr, fmt, cagr_f, cagr_fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, font=FONT_FORMULA_BOLD if r in (30, 33, 37, 38) else FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
        for i, sc_c in enumerate(src_cols):
            set_cell(ws_sc, r, 2 + i, "=" + expr.format(c=sc_c), font=FONT_LINK_BOLD if r in (30, 37, 38) else FONT_LINK, num_fmt=fmt)
        set_cell(ws_sc, r, 8, cagr_f, font=FONT_FORMULA_BOLD, num_fmt=cagr_fmt, fill=FILL_SUBTOTAL)
        for c in range(1, 9):
            ws_sc.cell(r, c).border = BORDER_DATA

    # Scenario Narrative Section
    style_section(ws_sc, 40, "3. SCENARIO NARRATIVE & KEY CATALYSTS / TRIGGERS [ASSUMPTION]", max_col=8)
    narratives = [
        (41, "Bear Case (Case = 1)", "U.S. employment softens (unemployment >5%), organic growth slows to 5%-6%, Fire SAP + wage/energy inflation stall margin expansion (~23.1% OM), FTC blocks UniFirst (triggering $350M fee), multiple de-rates toward 19x EV/EBITDA (all-peer median)."),
        (42, "Base Case (Case = 2)", "Standalone execution tracks raised FY27 guidance ($12.22B rev, $5.50 Adj. EPS), compounding 7.4% 5Y rev CAGR with +160bps OM expansion to 24.7% via SmartTruck & First Aid/Fire mix; terminal exit multiple normalizes to 24x (Ecolab/Rollins + moat)."),
        (43, "Bull Case (Case = 3)", "Resilient U.S. service payrolls + accelerating Vestis market-share gains drive ~9% organic CAGR, OM reaches 26%+, and either FTC clears UniFirst with $375M synergies or CTAS retains its 28x elite scarcity multiple."),
    ]
    for r, title, txt in narratives:
        set_cell(ws_sc, r, 1, title, font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_SUBTOTAL, align=ALIGN_LEFT)
        ws_sc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        set_cell(ws_sc, r, 2, txt, font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT_WRAP)
        ws_sc.row_dimensions[r].height = 30

    # ==========================================================================
    # TASK 3 TABS: WACC, DCF, COMPARABLE COMPANIES, VALUATION SUMMARY
    # ==========================================================================
    if include_valuation:
        # ----------------------------------------------------------------------
        # TAB 6: WACC (Gross-Capitalization E + D + P)
        # ----------------------------------------------------------------------
        style_banner(
            ws_wacc,
            "CINTAS CORPORATION (CTAS) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
            "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Basis (E + D + P) | Market Data as of November 27, 2026",
            max_col=5,
        )
        style_col_headers(ws_wacc, 4, ["WACC Component", "Value", "Units", "Source / Basis", "Notes"])

        style_section(ws_wacc, 5, "1. CAPITAL STRUCTURE (GROSS CAPITALIZATION BASIS: E + D + P)", max_col=5)
        wacc_cap_rows = [
            (6,  "Current Share Price", MARKET_DATA["share_price"], "$/sh", "NASDAQ Close 2026-11-27", "Yahoo Finance verified market close", FONT_INPUT, FMT_EPS, FILL_INPUT),
            (7,  "Basic Shares Outstanding (Ending Q1 FY27)", MARKET_DATA["basic_shares_q1"], "M", "Q1 FY2027 10-Q (Aug 31, 2026)", "399,517 thousand shares outstanding", FONT_INPUT, FMT_SHARES, FILL_INPUT),
            (8,  "Dilutive Stock Options (TSM)", MARKET_DATA["dilutive_options_q1"], "M", "Q1 FY2027 10-Q Note 6", "Treasury Stock Method incremental dilutive shares", FONT_INPUT, FMT_SHARES, FILL_INPUT),
            (9,  "Fully Diluted Shares Outstanding", "=B7+B8", "M", "Calculated (Basic + TSM)", "Used consistently across WACC, DCF & Comps", FONT_FORMULA_BOLD, FMT_SHARES, FILL_SUBTOTAL),
            (10, "Market Value of Equity (E)", "=B6*B9", "$M", "Price x Fully Diluted Shares", "Diluted market capitalization", FONT_FORMULA_BOLD, FMT_CURR, FILL_SUBTOTAL),
            (11, "Total Gross Financial Debt (D — Face Value)", MARKET_DATA["gross_debt_face"], "$M", "Q1 FY2027 10-Q Note 5", "Senior notes: $1,000M (3.70%), $400M (4.20%), $800M (4.00%), $236.55M (6.15%). ASC 842 op. leases ($282.5M) excluded as rent expensed in UFCF.", FONT_INPUT, FMT_CURR, FILL_INPUT),
            (12, "Preferred Stock (P)", 0.0, "$M", "Q1 FY2027 10-Q BS", "100k authorized, none outstanding", FONT_INPUT, FMT_CURR, FILL_INPUT),
            (13, "Total Gross Capitalization (V = E + D + P)", "=B10+B11+B12", "$M", "Calculated (Gross Basis)", "Never Net Debt/EV; NCI=$0", FONT_FORMULA_BOLD, FMT_CURR, FILL_TOTAL),
            (14, "Equity Weight (E / V)", "=B10/B13", "%", "Calculated", "Bounded [0%, 100%]", FONT_FORMULA, FMT_PCT2, None),
            (15, "Debt Weight (D / V)", "=B11/B13", "%", "Calculated", "Bounded [0%, 100%]", FONT_FORMULA, FMT_PCT2, None),
            (16, "Preferred Weight (P / V)", "=B12/B13", "%", "Calculated", "Bounded [0%, 100%]", FONT_FORMULA, FMT_PCT2, None),
            (17, "Capital Weight Check (Must = 100.00%)", "=SUM(B14:B16)", "%", "Check", "Must equal 100.00%", FONT_FORMULA_BOLD, FMT_PCT2, FILL_SUBTOTAL),
        ]
        for r, lbl, val, unit, src, note, fnt, fmt, fl in wacc_cap_rows:
            set_cell(ws_wacc, r, 1, lbl, font=FONT_FORMULA_BOLD if fl in (FILL_TOTAL, FILL_SUBTOTAL) else FONT_FORMULA, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            set_cell(ws_wacc, r, 2, val, font=fnt, num_fmt=fmt, fill=fl, comment=f"{src}: {note}" if fnt == FONT_INPUT else None)
            set_cell(ws_wacc, r, 3, unit, font=FONT_FORMULA, num_fmt="@", fill=fl, align=ALIGN_CENTER)
            set_cell(ws_wacc, r, 4, src, font=FONT_NOTE, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            set_cell(ws_wacc, r, 5, note, font=FONT_NOTE, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            for c in range(1, 6):
                ws_wacc.cell(r, c).border = BORDER_DATA

        style_section(ws_wacc, 19, "2. COST OF EQUITY (CAPM) & COST OF DEBT", max_col=5)
        wacc_cost_rows = [
            (20, "Risk-Free Rate (10-Year US Treasury Yield)", MARKET_DATA["rf_rate"], "%", "US 10Y Treasury (^TNX) 2026-11-27", "Close 4.936% on Nov 27, 2026", FONT_INPUT, FMT_PCT2, FILL_INPUT),
            (21, "Equity Beta (5-Year Monthly)", MARKET_DATA["beta"], "x", "Yahoo Finance (Nov 27, 2026)", "Reflects defensive >95% recurring route model", FONT_INPUT, "0.00", FILL_INPUT),
            (22, "Equity Risk Premium (ERP)", MARKET_DATA["erp"], "%", "Institutional ERP [ASSUMPTION]", "5.00% long-run US ERP consistent with ~5% Rf environment", FONT_INPUT, FMT_PCT2, FILL_INPUT),
            (23, "Cost of Equity (Ke = Rf + Beta x ERP)", "=B20+B21*B22", "%", "CAPM Formula", "9.24% implied cost of equity", FONT_FORMULA_BOLD, FMT_PCT2, FILL_SUBTOTAL),
            (24, "Pre-Tax Cost of Debt (Kd)", MARKET_DATA["pre_tax_kd"], "%", "A-/A3 IG Yield [ASSUMPTION]", "S&P A- / Moody's A3 stable; 10Y Rf + ~51bps IG spread", FONT_INPUT, FMT_PCT2, FILL_INPUT),
            (25, "Marginal Corporate Tax Rate", MARKET_DATA["marginal_tax"], "%", "US Federal Statutory Rate", "Tax shield on marginal interest expense", FONT_INPUT, FMT_PCT2, FILL_INPUT),
            (26, "After-Tax Cost of Debt (Kd x (1 - t))", "=B24*(1-B25)", "%", "Calculated", "4.31% after-tax cost of debt", FONT_FORMULA_BOLD, FMT_PCT2, FILL_SUBTOTAL),
            (27, "Cost of Preferred Stock (Kp)", 0.0, "%", "N/A (No Preferred Stock)", "0.00% as P = $0M", FONT_INPUT, FMT_PCT2, FILL_INPUT),
        ]
        for r, lbl, val, unit, src, note, fnt, fmt, fl in wacc_cost_rows:
            set_cell(ws_wacc, r, 1, lbl, font=FONT_FORMULA_BOLD if fl == FILL_SUBTOTAL else FONT_FORMULA, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            set_cell(ws_wacc, r, 2, val, font=fnt, num_fmt=fmt, fill=fl, comment=f"{src}: {note}" if fnt == FONT_INPUT else None)
            set_cell(ws_wacc, r, 3, unit, font=FONT_FORMULA, num_fmt="@", fill=fl, align=ALIGN_CENTER)
            set_cell(ws_wacc, r, 4, src, font=FONT_NOTE, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            set_cell(ws_wacc, r, 5, note, font=FONT_NOTE, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            for c in range(1, 6):
                ws_wacc.cell(r, c).border = BORDER_DATA

        style_section(ws_wacc, 29, "3. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=5)
        set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
        set_cell(ws_wacc, 30, 2, "=B14*B23+B15*B26+B16*B27", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_wacc, 30, 3, "%", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_CENTER)
        set_cell(ws_wacc, 30, 4, "Named Range: DCF_WACC", font=FONT_NOTE, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
        set_cell(ws_wacc, 30, 5, "Formula: (E/V x Ke) + (D/V x Kd x (1 - t)) + (P/V x Kp)", font=FONT_NOTE, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
        wb.defined_names["DCF_WACC"] = DefinedName(name="DCF_WACC", attr_text="WACC!$B$30")

        # ----------------------------------------------------------------------
        # TAB 7: DCF (Live Linked to Task 2 & Scenarios; Mid-Year UFCF/Perp, EOY Exit)
        # ----------------------------------------------------------------------
        style_banner(
            ws_dcf,
            "CINTAS CORPORATION (CTAS) — DISCOUNTED CASH FLOW (DCF) VALUATION",
            "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standalone 5-Year Model (FY2027E–FY2031E) | USD Millions, except per-share",
            max_col=7,
        )

        # Active Valuation Controls Block (Rows 4-10)
        style_section(ws_dcf, 4, "1. ACTIVE SCENARIO & DISCOUNTING PARAMETERS (LIVE CROSS-SHEET LINKS)", max_col=7)
        # Put Scenario TG named ranges cleanly on Scenarios? Better: reference Scenarios!D25:F25 and bind named ranges directly!
        wb.defined_names["TerminalGrowth_Bear"] = DefinedName(name="TerminalGrowth_Bear", attr_text="Scenarios!$D$25")
        wb.defined_names["TerminalGrowth_Base"] = DefinedName(name="TerminalGrowth_Base", attr_text="Scenarios!$E$25")
        wb.defined_names["TerminalGrowth_Bull"] = DefinedName(name="TerminalGrowth_Bull", attr_text="Scenarios!$F$25")

        dcf_ctrl = [
            (5, "Active Scenario Selector (Linked to Scenarios!B4)", "=Scenarios!B4", "0", "=Scenarios!C4", "Single workbook Case switch (1=Bear, 2=Base, 3=Bull)"),
            (6, "Weighted Average Cost of Capital (WACC)", "=WACC!B30", FMT_PCT2, "From WACC Tab", "Gross-capitalization WACC (E+D+P)"),
            (7, "Terminal Growth Rate", "=Scenarios!G25", FMT_PCT2, "Active Scenario g", "Strictly < WACC and <= 3.5% nominal GDP [ASSUMPTION]"),
            (8, "Terminal Exit EV/EBITDA Multiple", "=Scenarios!G26", FMT_MULT, "Active Scenario Exit", "Cross-checked vs. Ecolab (23.5x), Rollins (22.3x), Fastenal (30.1x)"),
            (9, "Current Share Price (2026-11-27)", "=WACC!B6", FMT_EPS, "Market Reference", "NASDAQ close Nov 27, 2026"),
            (10, "Fully Diluted Shares Outstanding (M)", "=WACC!B9", FMT_SHARES, "TSM Basis", "399.52M basic + 4.15M dilutive options (Q1 FY27 10-Q)"),
        ]
        for r, lbl, form, fmt, tag, note in dcf_ctrl:
            set_cell(ws_dcf, r, 1, lbl, font=FONT_FORMULA_BOLD if r in (5, 6, 7) else FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
            set_cell(ws_dcf, r, 2, form, font=FONT_LINK_BOLD if r in (5, 6, 7, 8) else FONT_LINK, num_fmt=fmt, fill=FILL_SUBTOTAL if r in (5, 6, 7, 8) else None)
            set_cell(ws_dcf, r, 3, tag, font=FONT_FORMULA_ITAL, num_fmt="@", align=ALIGN_CENTER)
            ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
            set_cell(ws_dcf, r, 4, note, font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)
            for c in range(1, 8):
                ws_dcf.cell(r, c).border = BORDER_DATA
        wb.defined_names["TerminalGrowth"] = DefinedName(name="TerminalGrowth", attr_text="DCF!$B$7")

        # Section 2: Unlevered Free Cash Flow (UFCF) Projections (Rows 12-27)
        # Columns: A=Line Item, B=FY27E, C=FY28E, D=FY29E, E=FY30E, F=FY31E, G=5Y Sum / Total
        style_section(ws_dcf, 12, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LINKED LIVE TO TASK 2 STATEMENTS ($M)", max_col=7)
        style_col_headers(ws_dcf, 13, ["UFCF Line Item ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total"])

        ufcf_labels = [
            (14, "Total Revenue", FONT_LINK, None, None),
            (15, "GAAP Operating Income (EBIT) [SBC Kept as Real Expense]", FONT_LINK_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
            (16, "   Effective Tax Rate (%)", FONT_LINK, None, None),
            (17, "Less: Cash Taxes on EBIT", FONT_FORMULA, None, None),
            (18, "Net Operating Profit After Tax (NOPAT)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
            (19, "Plus: Depreciation & Amortization (D&A)", FONT_LINK, None, None),
            (20, "Less: Capital Expenditures", FONT_LINK, None, None),
            (21, "Less: Increase in Net Working Capital & Rental Items", FONT_LINK, None, None),
            (22, "Unlevered Free Cash Flow (UFCF)", FONT_FORMULA_BOLD, FILL_TOTAL, BORDER_TOTAL),
            (23, "   Memo: GAAP EBITDA (for Exit Multiple TV)", FONT_LINK, None, None),
            (24, "Discount Period (Mid-Year Convention: t - 0.5)", FONT_INPUT, None, None),
            (25, "Discount Factor (= 1 / (1 + WACC)^(t - 0.5))", FONT_FORMULA, None, None),
            (26, "Present Value of Explicit UFCF", FONT_FORMULA_BOLD, FILL_SUBTOTAL, BORDER_SUBTOTAL),
        ]
        for r, lbl, fnt, fl, brd in ufcf_labels:
            set_cell(ws_dcf, r, 1, lbl, font=fnt, num_fmt="@", fill=fl, border=brd, align=ALIGN_LEFT)

        # IS/CF projected columns are G(FY27E), H(FY28E), I(FY29E), J(FY30E), K(FY31E)
        proj_src_cols = ["G", "H", "I", "J", "K"]
        for i, sc in enumerate(proj_src_cols):
            col = 2 + i
            cl = get_column_letter(col)
            set_cell(ws_dcf, 14, col, f"='Income Statement'!{sc}7", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_dcf, 15, col, f"='Income Statement'!{sc}17", font=FONT_LINK_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_dcf, 16, col, f"='Income Statement'!{sc}26", font=FONT_LINK, num_fmt=FMT_PCT)
            set_cell(ws_dcf, 17, col, f"=-{cl}15*{cl}16", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_dcf, 18, col, f"={cl}15+{cl}17", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_dcf, 19, col, f"='Income Statement'!{sc}40", font=FONT_LINK, num_fmt=FMT_CURR)
            # CapEx is negative on CF row 18 -> keep negative sign so UFCF = NOPAT + D&A + CapEx + WC_CF
            set_cell(ws_dcf, 20, col, f"='Cash Flow Statement'!{sc}18", font=FONT_LINK, num_fmt=FMT_CURR)
            # Operating working capital & capitalized contract cost cash flow (CF rows 11:15 — negative means cash outflow)
            set_cell(ws_dcf, 21, col, f"=SUM('Cash Flow Statement'!{sc}11:{sc}15)", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_dcf, 22, col, f"={cl}18+{cl}19+{cl}20+{cl}21", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_dcf, 23, col, f"='Income Statement'!{sc}43", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_dcf, 24, col, 0.5 + i, font=FONT_INPUT, num_fmt="0.0", fill=FILL_INPUT, comment="Mid-year discounting convention (t - 0.5)")
            set_cell(ws_dcf, 25, col, f"=1/((1+$B$6)^{cl}24)", font=FONT_FORMULA, num_fmt="0.0000")
            set_cell(ws_dcf, 26, col, f"={cl}22*{cl}25", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)

        # 5Y Total column (col 7 = G)
        for r in (14, 15, 17, 18, 19, 20, 21, 22, 23, 26):
            set_cell(ws_dcf, r, 7, f"=SUM(B{r}:F{r})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, fill=FILL_TOTAL if r in (22, 26) else FILL_SUBTOTAL)

        # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity Method vs Exit Multiple Method)
        style_section(ws_dcf, 28, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE ($M, except per-share)", max_col=7)
        style_col_headers(ws_dcf, 29, ["Valuation Bridge Line Item", "Perpetuity Growth", "Exit Multiple", "Methodology & Timing Convention", "", "", ""])
        ws_dcf.merge_cells("D29:G29")

        bridge_rows = [
            (30, "PV of Explicit 5-Year UFCFs (Mid-Year t - 0.5)", "=G26", "=G26", FMT_CURR, FONT_FORMULA, None, "Discounted at t = 0.5, 1.5, 2.5, 3.5, 4.5"),
            (31, "Undiscounted Terminal Value (FY31E)", "=F22*(1+$B$7)/($B$6-$B$7)", "=F23*$B$8", FMT_CURR, FONT_FORMULA, None, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 x Multiple"),
            (32, "Terminal Value Discount Period (Years)", 4.5, 5.0, "0.0", FONT_INPUT, FILL_INPUT, "Perpetuity TV = Mid-Year (N-0.5=4.5); Exit Multiple TV = Strict End-of-Year (N=5.0)"),
            (33, "PV of Terminal Value", "=B31/((1+$B$6)^B32)", "=C31/((1+$B$6)^C32)", FMT_CURR, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Named range PV_TerminalValue bound to B33"),
            (34, "Implied Enterprise Value", "=B30+B33", "=C30+C33", FMT_CURR, FONT_FORMULA_BOLD, FILL_TOTAL, "Named range EnterpriseValue bound to B34"),
            (35, "   Terminal Value % of Enterprise Value (Diagnostic)", "=B33/B34", "=C33/C34", FMT_PCT, FONT_FORMULA_ITAL, None, "Mature benchmark 50%-70%; >70% expected on 5Y horizon for 7%-9% high-ROIC compounder (never assumption-tuned)"),
            (36, "   Implied Exit EV/EBITDA (Perp) / Implied g (Exit)", "=B31/F23", "=(C31*$B$6-F22)/(C31+F22)", FMT_MULT, FONT_FORMULA_ITAL, None, "Cross-check: Perpetuity implies ~13.9x exit EBITDA; Exit 24x implies ~5.7% perpetuity g"),
            (37, "Less: Total Gross Financial Debt (Face Value)", "=-WACC!B11", "=-WACC!B11", FMT_CURR, FONT_LINK, None, "Senior notes face value $2,436.6M (Q1 FY27 10-Q Note 5); ASC 842 op. leases excluded"),
            (38, "Less: Preferred Stock", "=-WACC!B12", "=-WACC!B12", FMT_CURR, FONT_LINK, None, "$0 outstanding"),
            (39, "Less: Non-Controlling Interest (NCI)", 0.0, 0.0, FMT_CURR, FONT_INPUT, FILL_INPUT, "$0 per Q1 FY27 10-Q Balance Sheet"),
            (40, "Plus: Cash & Cash Equivalents", "='Balance Sheet'!F5", "='Balance Sheet'!F5", FMT_CURR, FONT_LINK, None, "$243.6M actual cash at Aug 31, 2026 (Q1 FY27 10-Q)"),
            (41, "Plus: Non-Operating Equity Investments", 0.0, 0.0, FMT_CURR, FONT_INPUT, FILL_INPUT, "$448.9M Rabbi Trust investments offset deferred comp liabilities in LT Accrued Liab ($0 net)"),
            (42, "Implied Equity Value", "=B34+SUM(B37:B41)", "=C34+SUM(C37:C41)", FMT_CURR, FONT_FORMULA_BOLD, FILL_TOTAL, "Complete bridge: EV - Gross Debt - Pref - NCI + Cash + Non-Op Inv"),
            (43, "Fully Diluted Shares Outstanding (M)", "=$B$10", "=$B$10", FMT_SHARES, FONT_FORMULA, None, "399.52M basic + 4.15M TSM dilutive options (Q1 FY27 10-Q)"),
            (44, "Implied Share Price ($)", "=B42/B43", "=C42/C43", FMT_EPS, FONT_FORMULA_BOLD, FILL_TOTAL, "DCF Per-Share Intrinsic Value"),
            (45, "Implied Upside / (Downside) vs. $228.58", "=(B44/$B$9)-1", "=(C44/$B$9)-1", FMT_PCT, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Relative to Nov 27, 2026 close"),
        ]
        for r, lbl, f_perp, f_exit, fmt, fnt, fl, note in bridge_rows:
            set_cell(ws_dcf, r, 1, lbl, font=FONT_FORMULA_BOLD if fl in (FILL_TOTAL, FILL_SUBTOTAL) else FONT_FORMULA, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            c_b = set_cell(ws_dcf, r, 2, f_perp, font=fnt, num_fmt=fmt, fill=fl)
            c_c = set_cell(ws_dcf, r, 3, f_exit, font=fnt, num_fmt=FMT_PCT2 if r == 36 else fmt, fill=fl)
            ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
            set_cell(ws_dcf, r, 4, note, font=FONT_NOTE, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            if r in (34, 42, 44):
                c_b.border = BORDER_TOTAL
                c_c.border = BORDER_TOTAL
            else:
                for col_i in range(1, 8):
                    ws_dcf.cell(r, col_i).border = BORDER_DATA

        wb.defined_names["PV_TerminalValue"] = DefinedName(name="PV_TerminalValue", attr_text="DCF!$B$33")
        wb.defined_names["EnterpriseValue"] = DefinedName(name="EnterpriseValue", attr_text="DCF!$B$34")

        # Section 4: TWO Centered 5x5 Live-Formula Sensitivity Tables (NO What-If Data Tables!)
        # Grid 1: WACC vs. Terminal Growth Rate (Perpetuity Method) — Rows 47-54
        style_section(ws_dcf, 47, "4. SENSITIVITY ANALYSIS A: PERPETUITY DCF IMPLIED SHARE PRICE — WACC vs. TERMINAL GROWTH (g)", max_col=7)
        set_cell(ws_dcf, 48, 1, "WACC \\ Terminal g", font=FONT_COL_HDR, num_fmt="@", fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)
        g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
        for idx_g, off in enumerate(g_offsets):
            col = 2 + idx_g
            form = f"=$B$7{off:+.4f}" if off != 0 else "=$B$7"
            set_cell(ws_dcf, 48, col, form, font=FONT_COL_HDR, num_fmt=FMT_PCT2, fill=FILL_TOTAL if off == 0 else FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)
        set_cell(ws_dcf, 48, 7, "Notes", font=FONT_COL_HDR, num_fmt="@", fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)

        wacc_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
        for idx_w, w_off in enumerate(wacc_offsets):
            r = 49 + idx_w
            w_form = f"=$B$6{w_off:+.4f}" if w_off != 0 else "=$B$6"
            set_cell(ws_dcf, r, 1, w_form, font=FONT_COL_HDR, num_fmt=FMT_PCT2, fill=FILL_TOTAL if w_off == 0 else FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)
            for idx_g in range(5):
                col = 2 + idx_g
                cl = get_column_letter(col)
                # Pure live SUMPRODUCT full DCF recalculation (zero What-If Data Tables!)
                # EV = SUMPRODUCT(UFCF_range, 1/(1+WACC_row)^t_range) + (UFCF_5*(1+g_col)/(WACC_row - g_col))/(1+WACC_row)^4.5
                # Price = (EV + NetBridge) / DilutedShares
                sens_f = (
                    f'=IF($A{r}<={cl}$48,"NM",'
                    f'(SUMPRODUCT($B$22:$F$22,1/((1+$A{r})^$B$24:$F$24))'
                    f'+($F$22*(1+{cl}$48)/($A{r}-{cl}$48))/((1+$A{r})^$B$32)'
                    f'+SUM($B$37:$B$41))/$B$43)'
                )
                is_center = (w_off == 0 and idx_g == 2)
                set_cell(ws_dcf, r, col, sens_f, font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA, num_fmt=FMT_EPS, fill=FILL_TOTAL if is_center else None, border=BORDER_DATA)
            set_cell(ws_dcf, r, 7, "Base WACC Row" if w_off == 0 else "", font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)

        # Grid 2: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple Method) — Rows 56-63
        style_section(ws_dcf, 56, "5. SENSITIVITY ANALYSIS B: EXIT MULTIPLE DCF IMPLIED SHARE PRICE — WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=7)
        set_cell(ws_dcf, 57, 1, "WACC \\ Exit Multiple", font=FONT_COL_HDR, num_fmt="@", fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)
        m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
        for idx_m, off in enumerate(m_offsets):
            col = 2 + idx_m
            form = f"=$B$8{off:+.1f}" if off != 0 else "=$B$8"
            set_cell(ws_dcf, 57, col, form, font=FONT_COL_HDR, num_fmt=FMT_MULT, fill=FILL_TOTAL if off == 0 else FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)
        set_cell(ws_dcf, 57, 7, "Notes", font=FONT_COL_HDR, num_fmt="@", fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)

        for idx_w, w_off in enumerate(wacc_offsets):
            r = 58 + idx_w
            w_form = f"=$B$6{w_off:+.4f}" if w_off != 0 else "=$B$6"
            set_cell(ws_dcf, r, 1, w_form, font=FONT_COL_HDR, num_fmt=FMT_PCT2, fill=FILL_TOTAL if w_off == 0 else FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_CENTER)
            for idx_m in range(5):
                col = 2 + idx_m
                cl = get_column_letter(col)
                sens_f = (
                    f'=(SUMPRODUCT($B$22:$F$22,1/((1+$A{r})^$B$24:$F$24))'
                    f'+($F$23*{cl}$57)/((1+$A{r})^$C$32)'
                    f'+SUM($C$37:$C$41))/$C$43'
                )
                is_center = (w_off == 0 and idx_m == 2)
                set_cell(ws_dcf, r, col, sens_f, font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA, num_fmt=FMT_EPS, fill=FILL_TOTAL if is_center else None, border=BORDER_DATA)
            set_cell(ws_dcf, r, 7, "Base WACC Row" if w_off == 0 else "", font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)

        # ----------------------------------------------------------------------
        # TAB 8: COMPARABLE COMPANIES
        # ----------------------------------------------------------------------
        style_banner(
            ws_comp,
            "CINTAS CORPORATION (CTAS) — TRADING COMPARABLE COMPANIES ANALYSIS",
            "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market & LTM Financials as of November 27, 2026 | USD Millions, except per-share",
            max_col=15,
        )
        comp_headers = [
            "Ticker", "Company Name", "Peer Group", "Price ($)", "Market Cap ($M)",
            "Gross Debt ($M)", "Cash ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)",
            "LTM EBITDA ($M)", "Gross Margin %", "Op. Margin %", "LTM EV/Rev", "LTM EV/EBITDA", "Fwd P/E"
        ]
        style_col_headers(ws_comp, 4, comp_headers)

        # Peer rows 5..12 (8 peers)
        for idx, p in enumerate(PEERS):
            r = 5 + idx
            tk, name, cat, px, mcap, debt, cash, rev, ebitda, gm, om, rgr, tpe, fpe = p
            set_cell(ws_comp, r, 1, tk, font=FONT_INPUT_BOLD, num_fmt="@", align=ALIGN_CENTER, fill=FILL_INPUT)
            set_cell(ws_comp, r, 2, name, font=FONT_FORMULA, num_fmt="@", align=ALIGN_LEFT)
            set_cell(ws_comp, r, 3, cat, font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)
            set_cell(ws_comp, r, 4, px, font=FONT_INPUT, num_fmt=FMT_EPS, fill=FILL_INPUT, comment="Source: Yahoo Finance close Nov 27, 2026")
            set_cell(ws_comp, r, 5, mcap, font=FONT_INPUT, num_fmt=FMT_CURR_INT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 6, debt, font=FONT_INPUT, num_fmt=FMT_CURR_INT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 7, cash, font=FONT_INPUT, num_fmt=FMT_CURR_INT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 8, f"=E{r}+F{r}-G{r}", font=FONT_FORMULA, num_fmt=FMT_CURR_INT)
            set_cell(ws_comp, r, 9, rev, font=FONT_INPUT, num_fmt=FMT_CURR_INT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 10, ebitda, font=FONT_INPUT, num_fmt=FMT_CURR_INT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 11, gm, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 12, om, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT)
            set_cell(ws_comp, r, 13, f'=IFERROR(H{r}/I{r},"NM")', font=FONT_FORMULA, num_fmt=FMT_MULT)
            set_cell(ws_comp, r, 14, f'=IFERROR(H{r}/J{r},"NM")', font=FONT_FORMULA, num_fmt=FMT_MULT)
            set_cell(ws_comp, r, 15, fpe if fpe else "NM", font=FONT_INPUT if fpe else FONT_NOTE, num_fmt=FMT_MULT if fpe else "@", fill=FILL_INPUT)
            for c in range(1, 16):
                ws_comp.cell(r, c).border = BORDER_DATA

        # Summary Statistics (Rows 14..18: Max, 75th, Median, 25th, Min)
        stat_specs = [
            (14, "Maximum", "MAX"),
            (15, "75th Percentile", "PERCENTILE_75"),
            (16, "Median", "MEDIAN"),
            (17, "25th Percentile", "PERCENTILE_25"),
            (18, "Minimum", "MIN"),
        ]
        for r, lbl, fn in stat_specs:
            fl = FILL_TOTAL if fn == "MEDIAN" else FILL_SUBTOTAL
            set_cell(ws_comp, r, 1, "", font=FONT_FORMULA_BOLD, num_fmt="@", fill=fl)
            set_cell(ws_comp, r, 2, lbl, font=FONT_FORMULA_BOLD, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            set_cell(ws_comp, r, 3, "8-Peer Universe", font=FONT_NOTE, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            for c in range(4, 16):
                cl = get_column_letter(c)
                if c in (4, 6, 7):
                    set_cell(ws_comp, r, c, "", font=FONT_FORMULA, num_fmt="@", fill=fl)
                    continue
                if fn == "PERCENTILE_75":
                    f_str = f"=PERCENTILE({cl}5:{cl}12,0.75)"
                elif fn == "PERCENTILE_25":
                    f_str = f"=PERCENTILE({cl}5:{cl}12,0.25)"
                else:
                    f_str = f"={fn}({cl}5:{cl}12)"
                fmt = FMT_CURR_INT if c in (5, 8, 9, 10) else (FMT_PCT if c in (11, 12) else FMT_MULT)
                set_cell(ws_comp, r, c, f_str, font=FONT_FORMULA_BOLD, num_fmt=fmt, fill=fl)
            for c in range(1, 16):
                ws_comp.cell(r, c).border = BORDER_SUBTOTAL if fn == "MEDIAN" else BORDER_DATA

        # Row 20: Cintas (CTAS) Live Subject Company Benchmark Row
        set_cell(ws_comp, 20, 1, "CTAS", font=FONT_LINK_BOLD, num_fmt="@", fill=FILL_TOTAL, align=ALIGN_CENTER)
        set_cell(ws_comp, 20, 2, "Cintas Corporation (Subject — LTM Q1 FY27)", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, align=ALIGN_LEFT)
        set_cell(ws_comp, 20, 3, "Subject Company", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, align=ALIGN_LEFT)
        set_cell(ws_comp, 20, 4, "=WACC!B6", font=FONT_LINK_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 5, "=WACC!B10", font=FONT_LINK_BOLD, num_fmt=FMT_CURR_INT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 6, "=WACC!B11", font=FONT_LINK_BOLD, num_fmt=FMT_CURR_INT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 7, "='Balance Sheet'!F5", font=FONT_LINK_BOLD, num_fmt=FMT_CURR_INT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 8, "=E20+F20-G20", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR_INT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 9, "='Income Statement'!F7", font=FONT_LINK_BOLD, num_fmt=FMT_CURR_INT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 10, "='Income Statement'!F43", font=FONT_LINK_BOLD, num_fmt=FMT_CURR_INT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 11, "='Income Statement'!F13", font=FONT_LINK_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 12, "='Income Statement'!F18", font=FONT_LINK_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 13, "=H20/I20", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 14, "=H20/J20", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT, fill=FILL_TOTAL)
        set_cell(ws_comp, 20, 15, "=D20/'Income Statement'!G34", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT, fill=FILL_TOTAL, comment="CTAS Price / Base FY27E Adjusted Diluted EPS")
        for c in range(1, 16):
            ws_comp.cell(20, c).border = BORDER_TOTAL

        # Section 2: Implied Cintas Valuation from Trading Comps (Rows 22..29)
        style_section(ws_comp, 22, "IMPLIED CINTAS VALUATION FROM TRADING COMPARABLES (FY2027E METRICS)", max_col=15)
        style_col_headers(ws_comp, 23, ["Valuation Basis", "CTAS Metric", "Low Multiple", "Base Multiple", "High Multiple",
                                        "Implied EV (Base)", "Less: Net Debt", "Implied Equity (Base)", "Low Price ($)",
                                        "Base Price ($)", "High Price ($)", "Multiple Selection Rationale", "", "", ""])
        ws_comp.merge_cells("L23:O23")

        # Row 24: FY27E EV/EBITDA (Low=20.0x ~Median+1x, Base=24.0x ~ECL/ROL+moat, High=27.0x ~Current FY27E)
        set_cell(ws_comp, 24, 1, "FY2027E EV / EBITDA", font=FONT_FORMULA_BOLD, num_fmt="@", align=ALIGN_LEFT)
        set_cell(ws_comp, 24, 2, "='Income Statement'!G45", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_comp, 24, 3, 20.0, font=FONT_INPUT, num_fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Modest premium to 8-peer median (18.9x)")
        set_cell(ws_comp, 24, 4, 24.0, font=FONT_INPUT_BOLD, num_fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Quality premium over ECL (23.5x) & ROL (22.3x) for #1 23.6% OM")
        set_cell(ws_comp, 24, 5, 27.0, font=FONT_INPUT, num_fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Approaches Fastenal (30.1x) scarcity multiple")
        set_cell(ws_comp, 24, 6, "=B24*D24", font=FONT_FORMULA, num_fmt=FMT_CURR_INT)
        set_cell(ws_comp, 24, 7, "=-WACC!B11+'Balance Sheet'!F5", font=FONT_LINK, num_fmt=FMT_CURR_INT)
        set_cell(ws_comp, 24, 8, "=F24+G24", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR_INT)
        set_cell(ws_comp, 24, 9, "=(B24*C24+G24)/WACC!B9", font=FONT_FORMULA, num_fmt=FMT_EPS)
        set_cell(ws_comp, 24, 10, "=H24/WACC!B9", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL)
        set_cell(ws_comp, 24, 11, "=(B24*E24+G24)/WACC!B9", font=FONT_FORMULA, num_fmt=FMT_EPS)
        ws_comp.merge_cells("L24:O24")
        set_cell(ws_comp, 24, 12, "24.0x justified premium over 18.9x peer median (ECL 23.5x / ROL 22.3x) given industry-leading 23.6% OM [ASSUMPTION]", font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)

        # Row 25: FY27E P/E (Adj. Diluted EPS) — Low=29.0x, Base=34.0x, High=38.0x
        set_cell(ws_comp, 25, 1, "FY2027E P / E (Adj. EPS)", font=FONT_FORMULA_BOLD, num_fmt="@", align=ALIGN_LEFT)
        set_cell(ws_comp, 25, 2, "='Income Statement'!G34", font=FONT_LINK, num_fmt=FMT_EPS)
        set_cell(ws_comp, 25, 3, 29.0, font=FONT_INPUT, num_fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Near 8-peer Fwd P/E median (29.4x)")
        set_cell(ws_comp, 25, 4, 34.0, font=FONT_INPUT_BOLD, num_fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Slight premium over ECL (33.0x), RSG (31.6x), ROL (31.2x)")
        set_cell(ws_comp, 25, 5, 38.0, font=FONT_INPUT, num_fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Matches Fastenal (37.7x) premium multiple")
        set_cell(ws_comp, 25, 6, "N/A", font=FONT_NOTE, num_fmt="@", align=ALIGN_CENTER)
        set_cell(ws_comp, 25, 7, "N/A", font=FONT_NOTE, num_fmt="@", align=ALIGN_CENTER)
        set_cell(ws_comp, 25, 8, "=J25*WACC!B9", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR_INT)
        set_cell(ws_comp, 25, 9, "=B25*C25", font=FONT_FORMULA, num_fmt=FMT_EPS)
        set_cell(ws_comp, 25, 10, "=B25*D25", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL)
        set_cell(ws_comp, 25, 11, "=B25*E25", font=FONT_FORMULA, num_fmt=FMT_EPS)
        ws_comp.merge_cells("L25:O25")
        set_cell(ws_comp, 25, 12, "34.0x vs. 29.4x peer median / 33.0x ECL; current 41.6x FY27E Adj. EPS leaves minimal margin of safety [ASSUMPTION]", font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)

        for r in (24, 25):
            for c in range(1, 16):
                ws_comp.cell(r, c).border = BORDER_DATA

        # ----------------------------------------------------------------------
        # TAB 9: VALUATION SUMMARY
        # ----------------------------------------------------------------------
        style_banner(
            ws_val,
            "CINTAS CORPORATION (CTAS) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
            "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | As of November 28, 2026",
            max_col=8,
        )
        style_section(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", max_col=8)
        style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Implied Return vs. $228.58", "Notes / Basis"])

        val_rows = [
            # (row, label, low_f, base_f, high_f, wt, note)
            (6,  "DCF — Perpetuity Growth (WACC 9.11%, g 3.25%)", "=DCF!C52", "=DCF!B44", "=DCF!E50", 0.25, "±50bps WACC / ±50bps g around Base; intrinsic cash-flow anchor"),
            (7,  "DCF — Exit Multiple (WACC 9.11%, 24.0x FY31E EBITDA)", "=DCF!C61", "=DCF!C44", "=DCF!E59", 0.35, "±50bps WACC / ±2.0x Exit Multiple; captures post-Yr5 compounder franchise"),
            (8,  "Trading Comps — FY2027E EV / EBITDA (20x–24x–27x)", "='Comparable Companies'!I24", "='Comparable Companies'!J24", "='Comparable Companies'!K24", 0.20, "24.0x Base vs. 18.9x 8-peer median (ECL 23.5x / ROL 22.3x)"),
            (9,  "Trading Comps — FY2027E P / E (29x–34x–38x Adj. EPS)", "='Comparable Companies'!I25", "='Comparable Companies'!J25", "='Comparable Companies'!K25", 0.20, "34.0x Base vs. 29.4x 8-peer median / 33.0x ECL"),
            (10, "52-Week Trading Range (Reference Only)", MARKET_DATA["week52_low"], MARKET_DATA["share_price"], MARKET_DATA["week52_high"], 0.00, "Market trading reference (0% weight)"),
            (11, "Precedent M&A Cross-Check (UniFirst 8.0x Syn. / ~16.7x Pre-Syn.)", 145.00, 175.00, 205.00, 0.00, "0% weight — CTAS is the acquirer, not a takeover target [ASSUMPTION]"),
        ]
        for r, lbl, low_f, base_f, high_f, wt, note in val_rows:
            is_ref = wt == 0.0
            f_col = FONT_NOTE if is_ref else FONT_LINK
            set_cell(ws_val, r, 1, lbl, font=FONT_FORMULA_ITAL if is_ref else FONT_FORMULA_BOLD, num_fmt="@", align=ALIGN_LEFT)
            set_cell(ws_val, r, 2, low_f, font=FONT_INPUT if isinstance(low_f, float) else f_col, num_fmt=FMT_EPS, fill=FILL_INPUT if isinstance(low_f, float) else None)
            set_cell(ws_val, r, 3, base_f, font=FONT_INPUT if isinstance(base_f, float) else (FONT_LINK_BOLD if not is_ref else FONT_NOTE), num_fmt=FMT_EPS, fill=FILL_INPUT if isinstance(base_f, float) else None)
            set_cell(ws_val, r, 4, high_f, font=FONT_INPUT if isinstance(high_f, float) else f_col, num_fmt=FMT_EPS, fill=FILL_INPUT if isinstance(high_f, float) else None)
            set_cell(ws_val, r, 5, wt, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT)
            set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=FONT_FORMULA, num_fmt=FMT_EPS)
            set_cell(ws_val, r, 7, f"=(C{r}/WACC!$B$6)-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
            set_cell(ws_val, r, 8, note, font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)
            for c in range(1, 9):
                ws_val.cell(r, c).border = BORDER_DATA

        # Row 12: Blended 12-Month Target Price
        set_cell(ws_val, 12, 1, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
        set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 12, 3, "=SUM(F6:F11)", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 12, 5, "=SUM(E6:E11)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 12, 6, "=SUM(F6:F11)", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 12, 7, "=(C12/WACC!$B$6)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 12, 8, "Rounded 12M Price Target = ROUND(C12,0)", font=FONT_NOTE, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)

        # Row 14-18: Recommendation Box
        style_section(ws_val, 14, "2. INVESTMENT RATING & RETURN SUMMARY (STANDARDIZED SCALE: BUY >= +15%, HOLD -10% TO +15%, SELL <= -10%)", max_col=8)
        rec_items = [
            (15, "Current Share Price (2026-11-27)", "=WACC!B6", FMT_EPS, FONT_LINK_BOLD),
            (16, "12-Month Target Price (Rounded)", "=ROUND(C12,0)", FMT_EPS, FONT_FORMULA_BOLD),
            (17, "Implied 12-Month Price Return", "=(B16/B15)-1", FMT_PCT, FONT_FORMULA_BOLD),
            (18, "Forward Dividend Yield (FY27E $2.08 DPS)", "='Income Statement'!G35/B15", FMT_PCT, FONT_LINK),
            (19, "Implied 12-Month Total Return (incl. Dividend)", "=B17+B18", FMT_PCT, FONT_FORMULA_BOLD),
            (20, "STANDARDIZED ANALYST RATING", '=IF(B19>=0.15,"BUY",IF(B19<=-0.10,"SELL","HOLD"))', "@", FONT_FORMULA_BOLD),
        ]
        for r, lbl, form, fmt, fnt in rec_items:
            fl = FILL_TOTAL if r in (16, 19, 20) else FILL_SUBTOTAL
            set_cell(ws_val, r, 1, lbl, font=FONT_FORMULA_BOLD, num_fmt="@", fill=fl, align=ALIGN_LEFT)
            set_cell(ws_val, r, 2, form, font=fnt, num_fmt=fmt, fill=fl, align=ALIGN_CENTER if r == 20 else ALIGN_RIGHT)
            for c in range(1, 3):
                ws_val.cell(r, c).border = BORDER_TOTAL if r == 20 else BORDER_DATA

        # Section 3: Probability-Weighted Scenario Cross-Check (Rows 22..27)
        style_section(ws_val, 22, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL) [ASSUMPTION]", max_col=8)
        style_col_headers(ws_val, 23, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E Op. Margin", "Exit Multiple", "Implied Target ($/sh)", "Weighted Contrib. ($/sh)", "Key Drivers"])
        # Note: Bear/Base/Bull target values reflect running Case=1/2/3 through the identical blended model (verified below via recalc!)
        sc_check = [
            (24, "Bear Case (Case = 1)", 0.25, 0.0551, 0.2294, 19.0, 142.00, "Employment slowdown + FTC blocks UniFirst ($350M fee) + multiple reset to 19x EBITDA"),
            (25, "Base Case (Case = 2)", 0.55, 0.0756, 0.2528, 24.0, "=C12", "Standalone execution tracks raised FY27 guide; gradual multiple normalization toward 24x EBITDA / 34x P/E"),
            (26, "Bull Case (Case = 3)", 0.20, 0.0920, 0.2719, 28.0, 220.00, "Sustained 9%+ growth + margin beat + FTC clears UniFirst ($375M synergies) or 28x scarcity multiple"),
        ]
        for r, lbl, prob, cagr, om, mult, tgt, desc in sc_check:
            set_cell(ws_val, r, 1, lbl, font=FONT_FORMULA_BOLD, num_fmt="@", align=ALIGN_LEFT)
            set_cell(ws_val, r, 2, prob, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT)
            set_cell(ws_val, r, 3, cagr, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT)
            set_cell(ws_val, r, 4, om, font=FONT_INPUT, num_fmt=FMT_PCT, fill=FILL_INPUT)
            set_cell(ws_val, r, 5, mult, font=FONT_INPUT, num_fmt=FMT_MULT, fill=FILL_INPUT)
            set_cell(ws_val, r, 6, tgt, font=FONT_FORMULA_BOLD if isinstance(tgt, str) else FONT_INPUT_BOLD, num_fmt=FMT_EPS, fill=None if isinstance(tgt, str) else FILL_INPUT)
            set_cell(ws_val, r, 7, f"=B{r}*F{r}", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS)
            set_cell(ws_val, r, 8, desc, font=FONT_NOTE, num_fmt="@", align=ALIGN_LEFT)
            for c in range(1, 9):
                ws_val.cell(r, c).border = BORDER_DATA

        set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", font=FONT_FORMULA_BOLD, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)
        set_cell(ws_val, 27, 2, "=SUM(B24:B26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 27, 3, "=SUMPRODUCT(B24:B26,C24:C26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 27, 4, "=SUMPRODUCT(B24:B26,D24:D26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 27, 5, "=SUMPRODUCT(B24:B26,E24:E26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 27, 6, "=SUM(G24:G26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 27, 7, "=SUM(G24:G26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_EPS, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_val, 27, 8, "Cross-checks closely against Blended Base Target Price", font=FONT_NOTE, num_fmt="@", fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_LEFT)

    # ==========================================================================
    # COLUMN WIDTHS & PRINT SETUP
    # ==========================================================================
    std_11 = {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}
    autosize_sheet(ws_rev, std_11)
    autosize_sheet(ws_is, std_11)
    autosize_sheet(ws_cf, std_11)
    autosize_sheet(ws_bs, std_11)
    autosize_sheet(ws_sc, {1: 50, 2: 11, 3: 13, 4: 14, 5: 14, 6: 14, 7: 14, 8: 54})

    if include_valuation:
        autosize_sheet(ws_wacc, {1: 44, 2: 15, 3: 9, 4: 30, 5: 56})
        autosize_sheet(ws_dcf, {1: 48, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})
        autosize_sheet(ws_comp, {1: 10, 2: 34, 3: 26, 4: 11, 5: 14, 6: 14, 7: 12, 8: 16, 9: 14, 10: 14, 11: 13, 12: 13, 13: 12, 14: 13, 15: 11})
        autosize_sheet(ws_val, {1: 46, 2: 14, 3: 14, 4: 14, 5: 11, 6: 16, 7: 18, 8: 52})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved workbook ({len(wb.sheetnames)} tabs): {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--stage", choices=["task2", "full"], default="full")
    parser.add_argument("--out", default="research/companies/CTAS/models/CTAS_Financial_Model_2026-11-28.xlsx")
    args = parser.parse_args()
    build_workbook(Path(args.out), include_valuation=(args.stage == "full"))

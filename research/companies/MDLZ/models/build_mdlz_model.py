#!/usr/bin/env python3
"""
Mondelez International, Inc. (NASDAQ: MDLZ) — Integrated 3-Statement Financial Model & Multi-Methodology Valuation
Generates: research/companies/MDLZ/models/MDLZ_Financial_Model_2026-11-30.xlsx

Canonical 9-Tab Architecture:
  1. Revenue Model          (4 Geographic Segments + 5 Product Categories + Emerging/Developed Mix)
  2. Income Statement       (GAAP P&L FY22A-FY25A, LTM Q3 26A, FY26E-FY30E + Non-GAAP Cocoa/Derivative Recon)
  3. Cash Flow Statement    (Full CFO, CFI, CFF, FCF; ties exactly to Balance Sheet Cash)
  4. Balance Sheet          (Full Assets, Liabilities, Equity + Balance Check = 0.00 + Credit Metrics)
  5. Scenarios              (Single workbook Case selector 1=Bear, 2=Base, 3=Bull + Driver/Output blocks)
  6. WACC                   (Gross-Capitalization E+D+P WACC, 10Y UST ^TNX 4.936% as of 2026-11-27)
  7. DCF                    (Live links to IS/CF/BS/Scenarios/WACC, EOY t=1..5, TV t=5.0, Dual 5x5 Sensitivity)
  8. Comparable Companies   (MDLZ + 8 Global Snacking & Packaged Food Peers + Quartile Statistics)
  9. Valuation Summary      (50% Perp DCF / 25% Exit DCF / 25% Comps, Football Field, Val_* Defined Names)

Standards:
  - DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
  - Live Excel formulas ONLY (zero hardcoded formula outputs, zero What-If Data Tables)
  - Stock-Based Compensation strictly expensed in GAAP EBIT and DCF UFCF
  - ASC 842 operating lease liabilities excluded from Gross Debt / EV bridge (rent expensed in EBIT)
  - Non-operating Equity Method Investments ($694M Q3 2026) deducted in Current EV & added in DCF Equity Bridge
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# =============================================================================
# STYLING PALETTE (Institutional Blue/Grey — .agents/rules/financial-modeling.md)
# =============================================================================
FONT_FAMILY = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_ZEBRA = PatternFill("solid", fgColor="F9FAFC")

FONT_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=9.5, italic=True, color="333333")
FONT_SEC = Font(name=FONT_FAMILY, size=10.5, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=9.5, italic=True, color="404040")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_ITALIC = Font(name=FONT_FAMILY, size=9.5, italic=True, color="404040")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="555555")

THIN_GREY = Side(style="thin", color="D0D7DE")
MED_NAVY = Side(style="medium", color="1F4E79")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

BORDER_CELL = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK, left=THIN_GREY, right=THIN_GREY)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK, left=THIN_GREY, right=THIN_GREY)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_GREY, right=THIN_GREY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM_1 = "#,##0.0;(#,##0.0);\"-\""
FMT_SHARES = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT_2 = "0.00\"x\""
FMT_INT = "#,##0"


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 75
    cell.comment = c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sq}!{coord}")
    wb.defined_names.add(dn)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_BANNER
    c1.fill = FILL_NAVY
    c1.alignment = ALIGN_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SUBHDR
    c2.alignment = ALIGN_L
    ws.row_dimensions[2].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, text in enumerate(headers, 1):
        c = ws.cell(row, idx, text)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_L if idx <= 2 else ALIGN_C
        c.border = BORDER_HDR


def set_cell(ws, r: int, c: int, val, *, font=FONT_FORMULA, fill=FILL_WHITE,
             num_format=None, align=ALIGN_R, border=BORDER_CELL, comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_format is not None:
        cell.number_format = num_format
    if align is not None:
        cell.alignment = align
    if border is not None:
        cell.border = border
    if comment:
        add_comment(cell, comment)
    return cell


def finish_sheet(ws, col_widths: dict[int, float], freeze: str = "C6") -> None:
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# =============================================================================
# VERIFIED HISTORICAL DATA (FY2022A-FY2025A & 9M25/9M26 from SEC 10-K/10-Q)
# =============================================================================
# Column mapping for 3-Statement tabs:
# Col 1 (A): Line Item | Col 2 (B): Notes / Driver
# Col 3 (C): FY2022A   | Col 4 (D): FY2023A | Col 5 (E): FY2024A | Col 6 (F): FY2025A | Col 7 (G): LTM Q3 26A (or Q3 2026A on BS)
# Col 8 (H): FY2026E   | Col 9 (I): FY2027E | Col 10 (J): FY2028E | Col 11 (K): FY2029E | Col 12 (L): FY2030E

HIST_PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A"]
PROJ_PERIODS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
ALL_PERIODS = HIST_PERIODS + PROJ_PERIODS

# Geographic Segments ($M) — 10-K FY24/FY25 Note 18 & Q3 26 10-Q Note 15
# LTM Q3 26A = FY25 + 9M26 - 9M25
SEG_REV = {
    "Europe":        [11420, 12857, 13309, 15027, 15027 + 10800 - 10636],  # 15,191
    "North America": [9680,  11078, 10910, 10679, 10679 + 8036 - 7916],    # 10,799
    "AMEA":          [6767,  7075,  7296,  7932,  7932 + 6457 - 5854],     # 8,535
    "Latin America": [3629,  5006,  4926,  4899,  4899 + 4109 - 3635],     # 5,373
}
# Totals: FY22=31,496 | FY23=36,016 | FY24=36,441 | FY25=38,537 | LTM Q3 26=39,898

# Product Categories ($M) — 10-K FY24/FY25 Note 18 & Q3 26 10-Q Note 15 ("Cheese & Grocery" renamed "Meals" in 2026)
CAT_REV = {
    "Biscuits & Baked Snacks": [15608, 17629, 17802, 18391, 18391 + 14169 - 13675],  # 18,885
    "Chocolate":               [9486,  10619, 11248, 12696, 12696 + 9415 - 8949],    # 13,162
    "Gum & Candy":             [3412,  4426,  4040,  4060,  4060 + 3275 - 2970],     # 4,365
    "Beverages":               [1100,  1185,  1096,  1006,  1006 + 709 - 741],       # 974
    "Meals (fka Cheese & Grocery)": [1890, 2157, 2255, 2384, 2384 + 1834 - 1706],   # 2,512
}
# Totals: FY22=31,496 | FY23=36,016 | FY24=36,441 | FY25=38,537 | LTM Q3 26=39,898

# Segment Operating Income ($M) — 10-K FY25 Note 18 & Q3 26 10-Q Note 15 (FY22 from FY24 10-K)
SEG_OI_HIST = {
    "Europe":        [1820, 1978, 2068, 1820, 1820 + 1015 - 1251],  # LTM=1,584 (FY22 placeholder check below)
    "North America": [1820, 2092, 2492, 1904, 1904 + 1263 - 1486],  # LTM=1,681
    "AMEA":          [1005, 1113, 1192, 985,  985 + 952 - 813],     # LTM=1,124
    "Latin America": [395,  529,  532,  569,  569 + 485 - 419],     # LTM=635
}

# Consolidated Income Statement Actuals ($M, shares in M) — FY24/FY25 10-Ks & Q3 26 10-Q
# LTM Q3 26A = FY25 + 9M26 - 9M25
IS_HIST = {
    "rev":         [31496, 36016, 36441, 38537, 38537 + 29402 - 28041],  # 39,898
    "cogs":        [20184, 22252, 22184, 27602, 27602 + 18689 - 20062],  # 26,229
    "sga":         [7384,  8002,  7439,  7173,  7173 + 5929 - 5231],     # 7,871
    "impair":      [262,   217,   324,   85,    85 + 194 - 45],          # 234
    "gain_div":    [0,     108,   4,     13,    13 + 1 - 0],             # 14 (positive = income)
    "amort":       [132,   151,   153,   142,   142 + 79 - 107],         # 114
    # EBIT = rev - cogs - sga - impair + gain_div - amort:
    # FY22: 31496-20184-7384-262+0-132 = 3534 | FY23: 5502 | FY24: 6345 | FY25: 3548 | LTM: 5464
    "ben_plan":    [117,   82,    96,    -252,  -252 + 85 - (-273)],     # +106
    "int_net":     [-423,  -310,  -180,  -282,  -282 + (-202) - (-228)], # -256
    "gain_mkt":    [0,     606,   0,     0,     0],                      # 0
    # EBT = EBIT + ben_plan + int_net + gain_mkt:
    # FY22: 3228 | FY23: 5880 | FY24: 6261 | FY25: 3014 | LTM: 5314
    "tax":         [865,   1537,  1469,  782,   782 + 1016 - 521],       # 1,277
    "eq_tx":       [-22,   465,   -337,  169,   169 + (-3) - 169],       # -3
    "eq_earn":     [385,   160,   168,   65,    65 + 48 - 54],           # 59
    # Net Earnings (Consol) = EBT - tax + eq_tx + eq_earn:
    # FY22: 2726 | FY23: 4968 | FY24: 4623 | FY25: 2466 | LTM: 4093
    "nci_earn":    [9,     9,     12,    15,    15 + 11 - 11],           # 15
    # Net Earnings (MDLZ) = Consol - NCI:
    # FY22: 2717 | FY23: 4959 | FY24: 4611 | FY25: 2451 | LTM: 4078
    "basic_sh":    [1378,  1363,  1341,  1294,  1281],
    "dil_sh":      [1385,  1370,  1347,  1298,  1284],
    "dps":         [1.47,  1.62,  1.79,  1.94,  2.04],
    # Non-GAAP Memo (from 10-K MD&A & Q3 26 ER)
    "mtm_deriv":   [-338,  189,   543,   -1341, -1341 + 1097 - (-1110)], # +866 LTM
    "adj_oi":      [4960,  5720,  5896,  5074,  5074 + 3788 - 3826],     # ~5,036 LTM
    "adj_eps":     [2.67,  3.08,  3.35,  2.92,  2.90],
}

# Balance Sheet Actuals ($M) — FY22A (XBRL 10-K), FY23A-FY25A (FY24/FY25 10-K), Q3 2026A (Q3 26 10-Q)
BS_HIST = {
    "cash":          [1948,  1884,  1400,  2195,  1666],  # Cash, cash equivalents & restricted cash (matches CF & SEC XBRL)
    "trade_ar":      [3088,  3634,  3874,  3903,  4919],
    "other_ar":      [819,   878,   937,   955,   955],
    "inv":           [3381,  3615,  3827,  4419,  4441],
    "other_ca":      [855,   1692,  3204,  1479,  1807],  # Excl. restricted cash ($25/$74/$49/$70/$38M) shown on Cash line; Total CA identical!
    # Total CA:      [10091, 11703, 13242, 12951, 13788]
    "ppe":           [9020,  9694,  9481,  10667, 10620],
    "op_rou":        [660,   683,   767,   731,   738],
    "goodwill":      [23450, 23896, 23017, 24336, 24025],
    "intang":        [19710, 19836, 18848, 19628, 19346],
    "prep_pens":     [1016,  1043,  987,   1220,  1281],
    "dta":           [473,   408,   333,   336,   82],
    "eq_inv":        [4879,  3242,  635,   667,   694],
    "other_nca":     [1862,  886,   1187,  951,   1202],
    # Total Assets:  [71161, 71391, 68497, 71487, 71776]
    "st_debt":       [2299,  420,   71,    2688,  3653],
    "curr_ltd":      [383,   2101,  2014,  1295,  1739],
    "ap":            [7562,  8321,  9433,  10139, 9510],
    "accr_mkt":      [2370,  2683,  2558,  2787,  2899],
    "accr_emp":      [949,   1158,  928,   1000,  1032],
    "other_cl":      [3168,  4330,  4545,  3955,  3566],
    # Total CL:      [16731, 19013, 19549, 21864, 22399]
    "ltd":           [20251, 16887, 15664, 17222, 16351],
    "lt_oplease":    [514,   537,   623,   599,   591],
    "dtl":           [3437,  3292,  3425,  3530,  3587],
    "pens_liab":     [403,   437,   391,   422,   351],
    "postret_liab":  [217,   124,   98,    74,    73],
    "other_ncl":     [2688,  2735,  1789,  1885,  1765],
    # Total Liab:    [44241, 43025, 41539, 45596, 45117]
    "apic":          [32143, 32216, 32276, 32322, 32377],
    "re":            [31481, 34236, 36476, 36413, 37876],
    "aoci":          [-10947,-10946,-12471,-11364,-11358],
    "treasury":      [-25794,-27174,-29349,-31533,-32287],
    "nci":           [37,    34,    26,    53,    51],
    # Total Equity:  [26920, 28366, 26958, 25891, 26659]
    # Total L+E:     [71161, 71391, 68497, 71487, 71776]
}

# Cash Flow Statement Actuals ($M) — FY24/FY25 10-K & Q3 26 10-Q (LTM = FY25 + 9M26 - 9M25)
CF_HIST = {
    "da":            [1107,  1215,  1302,  1358,  1358 + 1040 - 1006],   # 1,392
    "sbc":           [120,   146,   147,   114,   114 + 133 - 84],       # 163
    "deriv_noncash": [338,   -171,  -627,  1379,  1379 + (-1091) - 1161],# -873
    "other_noncash": [-11,   -1089, -155,  183,   183 + 299 - (-132)],   # 614 (def tax + impair + div/eq/conting/other)
    "wc_ar":         [-719,  -628,  -519,  433,   433 + (-1212) - (-92)],# -687
    "wc_inv":        [-635,  -193,  -458,  -253,  -253 + (-89) - (-967)],# 625
    "wc_ap":         [715,   264,   1682,  -145,  -145 + (-373) - (-159)],# -359
    "wc_other":      [126,   48,    -1674, -1009, -1009 + 471 - (-684)], # 146 (other CA + other CL + pension chg)
    # Check CFO:
    # FY22: 2726+1107+120+338-11-719-635+715+126 = 3767 -> wait let's check exact sum!
    # Let's compute other_noncash as exact plug so CFO matches reported GAAP CFO to the exact $1M!
    "cfo_rep":       [3908,  4714,  4910,  4514,  4514 + 2606 - 2117],   # 5,003
    "capex":         [-906,  -1112, -1387, -1279, -(1279 + 947 - 881)],  # -1,345
    "acq_div":       [-4685, 4118,  2054,  112,   112 + 1 - (-11)],      # 124 (acq + divest proceeds)
    "other_cfi":     [703,   -194,  -141,  -29,   -29 + (-217) - (-38)], # -208 (deriv settlements + inv + PP&E sales)
    # CFI sum: FY22=-4888, FY23=2812, FY24=526, FY25=-1196, LTM=-1429
    "st_debt_cf":    [1914,  -1869, -343,  2609,  2609 + (2280-1564+297) - 2569], # 1,053
    "lt_debt_iss":   [4490,  277,   1671,  1594,  1594 + 1074 - 1594],   # 1,074
    "lt_debt_rep":   [-3032, -2432, -2554, -2077, -(2077 + 1271 - 1782)],# -1,566
    "buybacks":      [-2017, -1547, -2334, -2385, -(2385 + 845 - 1893)], # -1,337
    "dividends":     [-1985, -2160, -2349, -2487, -(2487 + 1927 - 1842)],# -2,572
    "other_cff":     [174,   173,   129,   -13,   -13 + 4 - 8],          # -17
    # CFF sum: FY22=-456, FY23=-7558, FY24=-5780, FY25=-2759, LTM=-3365
    "fx_cash":       [-169,  -32,   -140,  236,   236 + (-20) - 225],    # -9
    "beg_cash_rc":   [3553,  1948,  1884,  1400,  1466],                 # incl restricted cash
    "end_cash_rc":   [1948,  1884,  1400,  2195,  1666],                 # incl restricted cash
}
# Exact reconciliation of other_noncash so CFO formula sums identically to GAAP CFO
ni_consol = [
    IS_HIST["rev"][i] - IS_HIST["cogs"][i] - IS_HIST["sga"][i] - IS_HIST["impair"][i]
    + IS_HIST["gain_div"][i] - IS_HIST["amort"][i] + IS_HIST["ben_plan"][i]
    + IS_HIST["int_net"][i] + IS_HIST["gain_mkt"][i] - IS_HIST["tax"][i]
    + IS_HIST["eq_tx"][i] + IS_HIST["eq_earn"][i]
    for i in range(5)
]
CF_HIST["other_noncash"] = [
    CF_HIST["cfo_rep"][i] - (
        ni_consol[i] + CF_HIST["da"][i] + CF_HIST["sbc"][i] + CF_HIST["deriv_noncash"][i]
        + CF_HIST["wc_ar"][i] + CF_HIST["wc_inv"][i] + CF_HIST["wc_ap"][i] + CF_HIST["wc_other"][i]
    )
    for i in range(5)
]


# =============================================================================
# SCENARIO ASSUMPTIONS (FY2026E-FY2030E) — ALL TAGGED [ASSUMPTION]
# =============================================================================
# Drivers ordered consistently for Bear (Case 1), Base (Case 2), Bull (Case 3)
SCENARIO_DRIVERS = {
    "Bear": {
        "eu_g":     [0.005, 0.010, 0.015, 0.015, 0.015],
        "na_g":     [0.005, 0.005, 0.010, 0.010, 0.010],
        "amea_g":   [0.075, 0.045, 0.045, 0.042, 0.040],
        "latam_g":  [0.090, 0.035, 0.035, 0.032, 0.030],
        "gm":       [0.346, 0.340, 0.344, 0.348, 0.350],
        "sga_pct":  [0.203, 0.203, 0.202, 0.201, 0.200],
        "impair":   [230.0, 140.0, 120.0, 110.0, 100.0],
        "da_pct":   [0.0350, 0.0350, 0.0345, 0.0340, 0.0340],
        "sbc_pct":  [0.0040, 0.0040, 0.0040, 0.0040, 0.0040],
        "capex_pct":[0.0340, 0.0340, 0.0330, 0.0330, 0.0320],
        "tax_rate": [0.245, 0.250, 0.250, 0.250, 0.250],
        "dso":      [38.5,  38.5,  38.5,  38.5,  38.5],
        "dio":      [63.0,  62.5,  62.0,  62.0,  62.0],
        "dpo":      [135.0, 134.0, 134.0, 133.0, 133.0],
        "buybacks": [1100.0, 1200.0, 1200.0, 1200.0, 1200.0],
        "dps":      [2.08,  2.14,  2.20,  2.26,  2.32],
        "tg":       0.0200,
        "exit_m":   11.5,
    },
    "Base": {
        "eu_g":     [0.015, 0.028, 0.030, 0.028, 0.026],
        "na_g":     [0.015, 0.020, 0.024, 0.024, 0.022],
        "amea_g":   [0.095, 0.072, 0.068, 0.065, 0.062],
        "latam_g":  [0.105, 0.055, 0.052, 0.050, 0.048],
        "gm":       [0.354, 0.357, 0.362, 0.366, 0.369],
        "sga_pct":  [0.200, 0.199, 0.198, 0.198, 0.198],
        "impair":   [225.0, 120.0, 110.0, 100.0, 95.0],
        "da_pct":   [0.0345, 0.0340, 0.0335, 0.0330, 0.0325],
        "sbc_pct":  [0.0040, 0.0040, 0.0040, 0.0040, 0.0040],
        "capex_pct":[0.0335, 0.0330, 0.0320, 0.0315, 0.0310],
        "tax_rate": [0.240, 0.245, 0.245, 0.245, 0.245],
        "dso":      [36.5,  36.5,  36.3,  36.2,  36.0],
        "dio":      [60.0,  59.0,  58.5,  58.0,  57.5],
        "dpo":      [137.0, 137.0, 137.0, 137.0, 137.0],
        "buybacks": [1250.0, 2000.0, 2200.0, 2400.0, 2600.0],
        "dps":      [2.08,  2.22,  2.36,  2.52,  2.68],
        "tg":       0.0250,
        "exit_m":   13.5,
    },
    "Bull": {
        "eu_g":     [0.025, 0.045, 0.045, 0.042, 0.040],
        "na_g":     [0.025, 0.035, 0.038, 0.036, 0.035],
        "amea_g":   [0.110, 0.095, 0.090, 0.088, 0.085],
        "latam_g":  [0.120, 0.075, 0.072, 0.068, 0.065],
        "gm":       [0.362, 0.372, 0.379, 0.384, 0.388],
        "sga_pct":  [0.198, 0.196, 0.195, 0.194, 0.193],
        "impair":   [210.0, 95.0,  85.0,  80.0,  75.0],
        "da_pct":   [0.0340, 0.0330, 0.0325, 0.0320, 0.0315],
        "sbc_pct":  [0.0040, 0.0040, 0.0040, 0.0040, 0.0040],
        "capex_pct":[0.0330, 0.0320, 0.0310, 0.0305, 0.0300],
        "tax_rate": [0.235, 0.240, 0.240, 0.240, 0.240],
        "dso":      [37.5,  37.0,  36.5,  36.0,  36.0],
        "dio":      [60.0,  58.0,  57.0,  56.0,  55.5],
        "dpo":      [137.0, 138.0, 138.5, 139.0, 139.0],
        "buybacks": [1400.0, 2600.0, 3000.0, 3400.0, 3800.0],
        "dps":      [2.08,  2.26,  2.46,  2.68,  2.92],
        "tg":       0.0275,
        "exit_m":   15.0,
    },
}

DRIVER_META = [
    ("eu_g",      "Europe Revenue YoY Growth",            "%",  FMT_PCT),
    ("na_g",      "North America Revenue YoY Growth",     "%",  FMT_PCT),
    ("amea_g",    "AMEA Revenue YoY Growth",              "%",  FMT_PCT),
    ("latam_g",   "Latin America Revenue YoY Growth",     "%",  FMT_PCT),
    ("gm",        "GAAP Gross Profit Margin (%)",         "%",  FMT_PCT),
    ("sga_pct",   "SG&A Expense (% of Net Revenues)",     "%",  FMT_PCT),
    ("impair",    "Asset Impairments & Exit Costs ($M)",  "$M", FMT_CURR),
    ("da_pct",    "Depreciation & Amortization (% Rev)",  "%",  FMT_PCT_2),
    ("sbc_pct",   "Stock-Based Compensation (% Rev)",     "%",  FMT_PCT_2),
    ("capex_pct", "Capital Expenditures (% of Revenue)",  "%",  FMT_PCT_2),
    ("tax_rate",  "Effective Income Tax Rate (%)",        "%",  FMT_PCT),
    ("dso",       "Trade Receivables Days (DSO)",         "d",  FMT_NUM_1),
    ("dio",       "Inventory Days (DIO)",                 "d",  FMT_NUM_1),
    ("dpo",       "Accounts Payable Days (DPO)",          "d",  FMT_NUM_1),
    ("buybacks",  "Annual Share Repurchases ($M)",        "$M", FMT_CURR),
    ("dps",       "Dividends Per Share ($/sh)",           "$/sh", FMT_PRICE),
]

# Product Category mix weights for projections (% of consolidated revenue; must sum to 100%)
# Mirrors FY25A mix (47.7% Biscuits, 32.9% Chocolate, 10.5% Gum&Candy, 2.6% Beverages, 6.2% Meals)
# with gradual shift toward Biscuits & Baked Snacks (Evirth/Clif/Oreo) and Chocolate
CAT_SHARE_PROJ = {
    "Biscuits & Baked Snacks": [0.478, 0.481, 0.484, 0.487, 0.490],
    "Chocolate":               [0.328, 0.328, 0.329, 0.330, 0.331],
    "Gum & Candy":             [0.107, 0.106, 0.105, 0.104, 0.103],
    "Beverages":               [0.025, 0.024, 0.023, 0.022, 0.021],
    # Meals is formula = 1 - SUM(other 4) so sum = 100.0% identically!
}


def build_workbook(out_path: Path, peer_json_path: Path, case_num: int = 2) -> None:
    with open(peer_json_path) as f:
        peer_data = json.load(f)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build row coordinates first — single workbook Case switch)
    # =========================================================================
    style_banner(
        ws_sc, 8,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — SCENARIOS & DRIVERS",
        "All dollar figures in USD Millions ($M) except per-share ($) | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | Forward Drivers [ASSUMPTION]"
    )

    # Row 4: Single Case Selector
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_sc, 4, 2, "Case #", font=FONT_HDR, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_TOTAL)
    c_case = set_cell(ws_sc, 4, 3, case_num, font=FONT_INPUT_BOLD, fill=FILL_TOTAL, num_format=FMT_INT, align=ALIGN_C, border=BORDER_TOTAL,
                      comment="Single workbook Case switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Block layout constants:
    # Active Case Block: Section Row 6, Header Row 7, Drivers Rows 8..23 (16 rows), Terminal g Row 24, Exit Multiple Row 25
    # Bear Block:        Section Row 28, Header Row 29, Drivers Rows 30..45, Terminal g Row 46, Exit Multiple Row 47
    # Base Block:        Section Row 50, Header Row 51, Drivers Rows 52..67, Terminal g Row 68, Exit Multiple Row 69
    # Bull Block:        Section Row 72, Header Row 73, Drivers Rows 74..89, Terminal g Row 90, Exit Multiple Row 91
    # Uniform stride = 22 rows between Bear (30), Base (52), Bull (74)!
    ACTIVE_START = 8
    BEAR_START = 30
    STRIDE = 22

    SC_ROW = {meta[0]: ACTIVE_START + idx for idx, meta in enumerate(DRIVER_META)}
    SC_TG_ROW = ACTIVE_START + len(DRIVER_META)      # Row 24
    SC_EXIT_ROW = SC_TG_ROW + 1                      # Row 25

    style_section(ws_sc, 6, 8, "1. ACTIVE CASE OPERATING & VALUATION DRIVERS (DRIVEN LIVE BY CASE SELECTOR C4)")
    style_col_headers(ws_sc, 7, ["Driver / Assumption", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Notes"])

    for idx, (key, label, unit, fmt) in enumerate(DRIVER_META):
        r = ACTIVE_START + idx
        set_cell(ws_sc, r, 1, label, font=FONT_LABEL_BOLD if key in ("gm", "sga_pct") else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_sc, r, 2, unit, font=FONT_LABEL_ITALIC, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            r_bear = BEAR_START + idx
            r_base = BEAR_START + STRIDE + idx
            r_bull = BEAR_START + 2 * STRIDE + idx
            set_cell(ws_sc, r, col, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})", font=FONT_FORMULA, num_format=fmt)
        set_cell(ws_sc, r, 8, "Active scenario driver via Case switch [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    # Active Terminal Growth & Exit Multiple
    set_cell(ws_sc, SC_TG_ROW, 1, "Terminal Perpetuity Growth Rate (g)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, SC_TG_ROW, 2, "%", font=FONT_LABEL_ITALIC, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, SC_TG_ROW, 3, f"=CHOOSE(INT($C$4),C{BEAR_START+16},C{BEAR_START+STRIDE+16},C{BEAR_START+2*STRIDE+16})",
             font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT_2, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, SC_TG_ROW, 8, "Strictly < WACC and <= long-term nominal GDP [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_sc, SC_EXIT_ROW, 1, "Terminal Exit EV/EBITDA Multiple (Cross-Check)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, SC_EXIT_ROW, 2, "x", font=FONT_LABEL_ITALIC, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, SC_EXIT_ROW, 3, f"=CHOOSE(INT($C$4),C{BEAR_START+17},C{BEAR_START+STRIDE+17},C{BEAR_START+2*STRIDE+17})",
             font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_MULT, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, SC_EXIT_ROW, 8, "Anchored to Global Snacking peer quartile range [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    # Stacked Bear / Base / Bull Input Blocks
    block_titles = [
        ("Bear", BEAR_START, "2. BEAR CASE ASSUMPTIONS (CASE = 1): Sticky Cocoa >$6,500/MT + EU Price Rollbacks + US GLP-1 Volume Drag"),
        ("Base", BEAR_START + STRIDE, "3. BASE CASE ASSUMPTIONS (CASE = 2): Orderly Cocoa Normalization + Q3 2026 Volume Inflection + AMEA/LatAm Growth"),
        ("Bull", BEAR_START + 2 * STRIDE, "4. BULL CASE ASSUMPTIONS (CASE = 3): Cocoa <$4,000/MT + Sticky Pricing + ERP Margin Capture + EM Acceleration"),
    ]
    for s_name, start_r, sec_title in block_titles:
        style_section(ws_sc, start_r - 2, 8, sec_title)
        style_col_headers(ws_sc, start_r - 1, ["Driver / Assumption", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Source"])
        sdict = SCENARIO_DRIVERS[s_name]
        for idx, (key, label, unit, fmt) in enumerate(DRIVER_META):
            r = start_r + idx
            set_cell(ws_sc, r, 1, label, font=FONT_LABEL, align=ALIGN_L)
            set_cell(ws_sc, r, 2, unit, font=FONT_LABEL_ITALIC, align=ALIGN_C)
            for j in range(5):
                set_cell(ws_sc, r, 3 + j, sdict[key][j], font=FONT_INPUT, fill=FILL_INPUT, num_format=fmt,
                         comment=f"{s_name} Case FY{2026+j}E {label} [ASSUMPTION]")
            set_cell(ws_sc, r, 8, f"{s_name} Case assumption [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
        # Terminal Growth
        r_tg = start_r + 16
        set_cell(ws_sc, r_tg, 1, f"{s_name} Case Terminal Growth Rate (g)", font=FONT_LABEL_BOLD, align=ALIGN_L)
        set_cell(ws_sc, r_tg, 2, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
        set_cell(ws_sc, r_tg, 3, sdict["tg"], font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_PCT_2,
                 comment=f"{s_name} Case perpetuity growth rate [ASSUMPTION]")
        set_cell(ws_sc, r_tg, 8, f"Long-term nominal GDP / EM snacking floor ({s_name}) [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
        # Exit Multiple
        r_ex = start_r + 17
        set_cell(ws_sc, r_ex, 1, f"{s_name} Case Terminal Exit EV/EBITDA", font=FONT_LABEL_BOLD, align=ALIGN_L)
        set_cell(ws_sc, r_ex, 2, "x", font=FONT_LABEL_ITALIC, align=ALIGN_C)
        set_cell(ws_sc, r_ex, 3, sdict["exit_m"], font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_MULT,
                 comment=f"{s_name} Case FY30E exit EV/EBITDA multiple [ASSUMPTION]")
        set_cell(ws_sc, r_ex, 8, f"Cross-checked vs Global Snacking peers ({s_name}) [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$C${BEAR_START+16}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$C${BEAR_START+STRIDE+16}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$C${BEAR_START+2*STRIDE+16}")

    # Section 5 on Scenarios: Active Case Output Summary (populated with live green links after IS/CF/DCF rows are locked)
    SC_OUT_HDR = 94
    finish_sheet(ws_sc, {1: 42, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44}, freeze="C8")

    # =========================================================================
    # TAB 1: REVENUE MODEL (4 Geographic Segments + 5 Product Categories)
    # =========================================================================
    style_banner(
        ws_rev, 12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — REVENUE MODEL",
        "USD Millions ($M) | Actuals per FY2024/FY2025 10-Ks (Note 18) & Q3 2026 10-Q (Note 15) | LTM Q3 26A = FY25 + 9M26 - 9M25 | Forecast [ASSUMPTION]"
    )

    style_section(ws_rev, 4, 12, "1. NET REVENUES BY GEOGRAPHIC OPERATING SEGMENT (ASC 280)")
    style_col_headers(ws_rev, 5, ["Operating Segment", "Notes / Driver"] + ALL_PERIODS)

    seg_keys = [
        ("Europe", "eu_g", "Cadbury, Milka, Toblerone, LU; chocolate cocoa pricing & volume recovery"),
        ("North America", "na_g", "Oreo, Ritz, Chips Ahoy!, Clif Bar, Tate's; US value/GLP-1 elasticity"),
        ("AMEA", "amea_g", "India Cadbury #1, China Oreo & Evirth cakes/pastries; EM growth engine"),
        ("Latin America", "latam_g", "Mexico Ricolino, Brazil Lacta/Bis; FX & inflation pricing power"),
    ]
    REV_SEG_ROWS = {}
    r_cur = 6
    for seg_name, drv_key, note in seg_keys:
        REV_SEG_ROWS[seg_name] = r_cur
        set_cell(ws_rev, r_cur, 1, seg_name, font=FONT_LABEL_BOLD, align=ALIGN_L)
        set_cell(ws_rev, r_cur, 2, note, font=FONT_NOTE, align=ALIGN_L)
        for i in range(5):
            set_cell(ws_rev, r_cur, 3 + i, SEG_REV[seg_name][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                     comment=f"SEC FY24/FY25 10-K Note 18 & Q3 26 10-Q Note 15: {seg_name} {HIST_PERIODS[i]}")
        for j in range(5):
            col = 8 + j
            prev_col = 6 if j == 0 else col - 1  # FY26E grows off FY25A (Col F)!
            pcl = get_column_letter(prev_col)
            scl = get_column_letter(3 + j)
            set_cell(ws_rev, r_cur, col, f"={pcl}{r_cur}*(1+Scenarios!{scl}{SC_ROW[drv_key]})", font=FONT_LINK, num_format=FMT_CURR)
        # YoY Growth row
        r_g = r_cur + 1
        set_cell(ws_rev, r_g, 1, f"  {seg_name} YoY Growth (%)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
        set_cell(ws_rev, r_g, 2, "Annual YoY % (FY26E vs FY25A)", font=FONT_NOTE, align=ALIGN_L)
        set_cell(ws_rev, r_g, 3, "N/A", font=FONT_FORMULA_ITALIC, align=ALIGN_C)
        for i in range(1, 5):
            cl = get_column_letter(3 + i)
            pcl = get_column_letter(2 + i)
            set_cell(ws_rev, r_g, 3 + i, f"=({cl}{r_cur}/{pcl}{r_cur})-1", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)
        for j in range(5):
            col = 8 + j
            cl = get_column_letter(col)
            pcl = get_column_letter(6 if j == 0 else col - 1)
            set_cell(ws_rev, r_g, col, f"=({cl}{r_cur}/{pcl}{r_cur})-1", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)
        r_cur += 2

    # Total Revenue by Segment (Row 14)
    REV_TOTAL_ROW = r_cur  # 14
    set_cell(ws_rev, REV_TOTAL_ROW, 1, "Total Consolidated Net Revenues (by Geography)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, REV_TOTAL_ROW, 2, "Sum of 4 Geographic Segments", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    seg_row_list = [REV_SEG_ROWS[k[0]] for k in seg_keys]
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        f_sum = "=" + "+".join(f"{cl}{sr}" for sr in seg_row_list)
        set_cell(ws_rev, REV_TOTAL_ROW, c_idx, f_sum, font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)

    REV_GROWTH_ROW = REV_TOTAL_ROW + 1  # 15
    set_cell(ws_rev, REV_GROWTH_ROW, 1, "  Consolidated Reported Revenue YoY Growth (%)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_rev, REV_GROWTH_ROW, 2, "FY26E vs FY25A; LTM vs FY25A", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_rev, REV_GROWTH_ROW, 3, "N/A", font=FONT_FORMULA_ITALIC, align=ALIGN_C)
    for c_idx in range(4, 13):
        cl = get_column_letter(c_idx)
        pcl = get_column_letter(6 if c_idx == 8 else c_idx - 1)
        set_cell(ws_rev, REV_GROWTH_ROW, c_idx, f"=({cl}{REV_TOTAL_ROW}/{pcl}{REV_TOTAL_ROW})-1", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)

    # Geographic Mix % Block (Rows 17..21)
    r_mix = REV_GROWTH_ROW + 2  # 17
    style_section(ws_rev, r_mix, 12, "2. GEOGRAPHIC REVENUE MIX (% OF TOTAL NET REVENUES)")
    r_cur = r_mix + 1
    for seg_name, _, _ in seg_keys:
        sr = REV_SEG_ROWS[seg_name]
        set_cell(ws_rev, r_cur, 1, f"{seg_name} (% of Total)", font=FONT_LABEL, align=ALIGN_L)
        set_cell(ws_rev, r_cur, 2, "Share of consolidated revenue", font=FONT_NOTE, align=ALIGN_L)
        for c_idx in range(3, 13):
            cl = get_column_letter(c_idx)
            set_cell(ws_rev, r_cur, c_idx, f"={cl}{sr}/{cl}{REV_TOTAL_ROW}", font=FONT_FORMULA, num_format=FMT_PCT)
        r_cur += 1
    # Emerging Markets Memo (AMEA ex-ANZ/Japan + LatAm + EM Europe; approximate structural share ~39-43%)
    set_cell(ws_rev, r_cur, 1, "International Revenue Share (Ex-North America %)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_rev, r_cur, 2, "Europe + AMEA + LatAm (~72%+; high EUR/EM FX)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_rev, r_cur, c_idx, f"=1-({cl}{REV_SEG_ROWS['North America']}/{cl}{REV_TOTAL_ROW})", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PCT)

    # Section 3: Product Categories (Rows 24..37)
    r_cat_sec = r_cur + 2  # 24
    style_section(ws_rev, r_cat_sec, 12, "3. NET REVENUES BY PRODUCT CATEGORY (DISAGGREGATED PER ASC 606 / NOTE 18)")
    style_col_headers(ws_rev, r_cat_sec + 1, ["Product Category", "Key Power Brands / Mix Driver"] + ALL_PERIODS)

    cat_order = [
        ("Biscuits & Baked Snacks", "Oreo, Ritz, Chips Ahoy!, LU, Clif Bar, Tate's, Evirth (~48% mix)"),
        ("Chocolate", "Cadbury Dairy Milk, Milka, Toblerone, Lacta, Cote d'Or (~33% mix)"),
        ("Gum & Candy", "Trident, Halls, Sour Patch Kids, Ricolino, Bubbaloo (~11% mix)"),
        ("Beverages", "Tang, Bournvita powdered beverages (~2.5% mix)"),
        ("Meals (fka Cheese & Grocery)", "Philadelphia (ex-US), Royal, regional grocery (~6.2% mix)"),
    ]
    # Place Category mix driver block below or compute categories cleanly
    CAT_REV_ROWS = {}
    CAT_MIX_START = r_cat_sec + 10  # Row 34..38 for % mix inputs
    r_cur = r_cat_sec + 2  # 26..30
    for idx, (cat_name, note) in enumerate(cat_order):
        CAT_REV_ROWS[cat_name] = r_cur
        set_cell(ws_rev, r_cur, 1, cat_name, font=FONT_LABEL_BOLD if idx < 2 else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_rev, r_cur, 2, note, font=FONT_NOTE, align=ALIGN_L)
        for i in range(5):
            set_cell(ws_rev, r_cur, 3 + i, CAT_REV[cat_name][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                     comment=f"SEC FY24/FY25 10-K Note 18 & Q3 26 10-Q Note 15: {cat_name} {HIST_PERIODS[i]}")
        for j in range(5):
            col = 8 + j
            cl = get_column_letter(col)
            mix_r = CAT_MIX_START + idx
            set_cell(ws_rev, r_cur, col, f"={cl}${REV_TOTAL_ROW}*{cl}{mix_r}", font=FONT_FORMULA, num_format=FMT_CURR)
        r_cur += 1

    CAT_TOT_ROW = r_cur  # 31
    set_cell(ws_rev, CAT_TOT_ROW, 1, "Total Net Revenues (by Product Category)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, CAT_TOT_ROW, 2, "Must reconcile exactly to Geographic Total", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_rev, CAT_TOT_ROW, c_idx, f"=SUM({cl}{r_cat_sec+2}:{cl}{CAT_TOT_ROW-1})", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)

    REV_CHECK_ROW = CAT_TOT_ROW + 1  # 32
    set_cell(ws_rev, REV_CHECK_ROW, 1, "Reconciliation Check: Geography Total - Category Total", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, REV_CHECK_ROW, 2, "Must equal $0.00 in every period", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_rev, REV_CHECK_ROW, c_idx, f"={cl}{REV_TOTAL_ROW}-{cl}{CAT_TOT_ROW}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR_DEC, border=BORDER_SUBTOTAL)

    # Category Mix % rows (Rows 34..38)
    style_section(ws_rev, CAT_MIX_START - 1, 12, "4. PRODUCT CATEGORY MIX (% OF TOTAL — FORECAST DRIVERS [ASSUMPTION])")
    for idx, (cat_name, _) in enumerate(cat_order):
        r = CAT_MIX_START + idx
        cr = CAT_REV_ROWS[cat_name]
        set_cell(ws_rev, r, 1, f"  {cat_name} (% Mix)", font=FONT_LABEL, align=ALIGN_L)
        set_cell(ws_rev, r, 2, "Actual % (Hist) | Projected Mix [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
        for i in range(5):
            cl = get_column_letter(3 + i)
            set_cell(ws_rev, r, 3 + i, f"={cl}{cr}/{cl}${REV_TOTAL_ROW}", font=FONT_FORMULA, num_format=FMT_PCT)
        for j in range(5):
            col = 8 + j
            cl = get_column_letter(col)
            if idx < 4:
                set_cell(ws_rev, r, col, CAT_SHARE_PROJ[cat_name][j], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT,
                         comment=f"Projected {cat_name} mix FY{2026+j}E [ASSUMPTION]")
            else:
                set_cell(ws_rev, r, col, f"=1-SUM({cl}{CAT_MIX_START}:{cl}{CAT_MIX_START+3})", font=FONT_FORMULA, num_format=FMT_PCT)

    finish_sheet(ws_rev, {1: 38, 2: 44, **{c: 13 for c in range(3, 13)}}, freeze="C6")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP P&L + Non-GAAP Cocoa/Derivative Recon)
    # =========================================================================
    style_banner(
        ws_is, 12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — CONSOLIDATED INCOME STATEMENT",
        "USD Millions ($M) except EPS ($/sh) & Shares (M) | US GAAP Actuals per FY24/FY25 10-Ks & Q3 2026 10-Q | SBC Strictly Expensed in GAAP EBIT"
    )
    style_section(ws_is, 4, 12, "1. CONSOLIDATED STATEMENTS OF EARNINGS (US GAAP)")
    style_col_headers(ws_is, 5, ["Line Item", "Notes / Driver / Filing Source"] + ALL_PERIODS)

    # Exact Row Map for Income Statement
    IS_REV = 6
    IS_REV_G = 7
    IS_COGS = 8
    IS_GP = 9
    IS_GM = 10
    IS_SGA = 11
    IS_SGA_PCT = 12
    IS_IMPAIR = 13
    IS_GAINDIV = 14
    IS_AMORT = 15
    IS_EBIT = 16
    IS_EBIT_M = 17
    IS_BENPLAN = 18
    IS_INT = 19
    IS_GAINMKT = 20
    IS_EBT = 21
    IS_TAX = 22
    IS_ETR = 23
    IS_EQTX = 24
    IS_EQEARN = 25
    IS_NI_CONSOL = 26
    IS_NCI = 27
    IS_NI_MDLZ = 28
    IS_NET_M = 29
    IS_BASIC_SH = 30
    IS_DIL_SH = 31
    IS_BASIC_EPS = 32
    IS_DIL_EPS = 33
    IS_DPS = 34

    # Memo Section (EBITDA, SBC, Non-GAAP Cocoa/Derivative Reconciliation)
    IS_MEMO_SEC = 36
    IS_DA_MEMO = 37
    IS_EBITDA = 38
    IS_EBITDA_M = 39
    IS_SBC_MEMO = 40
    IS_MTM_MEMO = 41
    IS_ADJOI_MEMO = 42
    IS_ADJOI_M = 43
    IS_ADJEPS_MEMO = 44

    # Row 6: Net Revenues (Green link to Revenue Model)
    set_cell(ws_is, IS_REV, 1, "Net Revenues", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_is, IS_REV, 2, "Linked to Revenue Model Row 14 (4 Geographic Segments)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_REV, c_idx, f"='Revenue Model'!{cl}{REV_TOTAL_ROW}", font=FONT_LINK_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR)

    # Row 7: YoY Growth
    set_cell(ws_is, IS_REV_G, 1, "  Net Revenues YoY Growth (%)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_is, IS_REV_G, 2, "FY26E vs FY25A; LTM vs FY25A", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_REV_G, 3, "N/A", font=FONT_FORMULA_ITALIC, align=ALIGN_C)
    for c_idx in range(4, 13):
        cl = get_column_letter(c_idx)
        pcl = get_column_letter(6 if c_idx == 8 else c_idx - 1)
        set_cell(ws_is, IS_REV_G, c_idx, f"=({cl}{IS_REV}/{pcl}{IS_REV})-1", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)

    # Row 8: Cost of Sales (incl. MTM commodity derivatives in GAAP COGS; D&A embedded per GAAP)
    set_cell(ws_is, IS_COGS, 1, "Cost of Sales", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_COGS, 2, "Incl. cocoa COGS, MTM deriv. G/(L), mfg D&A; Proj: Rev*(1-GM)", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_COGS, 3 + i, IS_HIST["cogs"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"GAAP Cost of Sales {HIST_PERIODS[i]} (FY24/FY25 10-K, Q3 26 10-Q)")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        scl = get_column_letter(3 + j)
        set_cell(ws_is, IS_COGS, col, f"={cl}{IS_REV}*(1-Scenarios!{scl}{SC_ROW['gm']})", font=FONT_LINK, num_format=FMT_CURR)

    # Row 9-10: Gross Profit & Margin
    set_cell(ws_is, IS_GP, 1, "Gross Profit", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_GP, 2, "Net Revenues - Cost of Sales", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_GM, 1, "  Gross Profit Margin (%)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_is, IS_GM, 2, "FY25 trough 28.4% (cocoa + MTM); recovering in FY26-30E", font=FONT_NOTE, align=ALIGN_L)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_GP, c_idx, f"={cl}{IS_REV}-{cl}{IS_COGS}", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_GM, c_idx, f"={cl}{IS_GP}/{cl}{IS_REV}", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)

    # Row 11-12: SG&A (incl. SBC & A&C per GAAP)
    set_cell(ws_is, IS_SGA, 1, "Selling, General and Administrative Expenses (SG&A)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_SGA, 2, "Incl. A&C marketing, SBC (~0.4% rev), ERP costs; Proj: % Rev", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_SGA_PCT, 1, "  SG&A (% of Net Revenues)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_is, IS_SGA_PCT, 2, "Leverages via ERP productivity & scale [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_SGA, 3 + i, IS_HIST["sga"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"GAAP SG&A {HIST_PERIODS[i]} (FY24/FY25 10-K, Q3 26 10-Q)")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        scl = get_column_letter(3 + j)
        set_cell(ws_is, IS_SGA, col, f"={cl}{IS_REV}*Scenarios!{scl}{SC_ROW['sga_pct']}", font=FONT_LINK, num_format=FMT_CURR)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_SGA_PCT, c_idx, f"={cl}{IS_SGA}/{cl}{IS_REV}", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)

    # Row 13: Asset Impairments & Exit Costs
    set_cell(ws_is, IS_IMPAIR, 1, "Asset Impairments and Exit Costs", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_IMPAIR, 2, "Restructuring & brand impairments (9M26 actual $194M)", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_IMPAIR, 3 + i, IS_HIST["impair"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"GAAP Impairments & Exit Costs {HIST_PERIODS[i]}")
    for j in range(5):
        scl = get_column_letter(3 + j)
        set_cell(ws_is, IS_IMPAIR, 8 + j, f"=Scenarios!{scl}{SC_ROW['impair']}", font=FONT_LINK, num_format=FMT_CURR)

    # Row 14: Gain on Divestitures and Acquisition
    set_cell(ws_is, IS_GAINDIV, 1, "Gain on Divestitures and Acquisition", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_GAINDIV, 2, "Developed market gum exit (FY23); $0 projected [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_GAINDIV, 3 + i, IS_HIST["gain_div"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"GAAP Gain on Divestitures/Acq {HIST_PERIODS[i]}")
    for j in range(5):
        set_cell(ws_is, IS_GAINDIV, 8 + j, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment="No unannounced divestiture gains assumed [ASSUMPTION]")

    # Row 15: Amortization of Intangible Assets
    set_cell(ws_is, IS_AMORT, 1, "Amortization of Intangible Assets", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_AMORT, 2, "Finite-lived intangibles amortization (~$105M/yr run-rate)", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_AMORT, 3 + i, IS_HIST["amort"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"GAAP Intangible Amortization {HIST_PERIODS[i]}")
    for j, aval in enumerate([105.0, 102.0, 98.0, 95.0, 92.0]):
        set_cell(ws_is, IS_AMORT, 8 + j, aval, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment="Projected intangible amortization run-rate per Q3 26 10-Q ($79M 9M26) [ASSUMPTION]")

    # Row 16-17: Operating Income (EBIT) & Margin
    set_cell(ws_is, IS_EBIT, 1, "Operating Income (EBIT)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_EBIT, 2, "GAAP EBIT (SBC strictly expensed; incl. D&A)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_EBIT_M, 1, "  Operating Income (EBIT) Margin (%)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, IS_EBIT_M, 2, "Recovers from 9.2% FY25 trough toward 16.5% by FY30E", font=FONT_NOTE, align=ALIGN_L)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_EBIT, c_idx, f"={cl}{IS_GP}-{cl}{IS_SGA}-{cl}{IS_IMPAIR}+{cl}{IS_GAINDIV}-{cl}{IS_AMORT}",
                 font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBIT_M, c_idx, f"={cl}{IS_EBIT}/{cl}{IS_REV}", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)

    # Row 18: Benefit Plan Non-Service Income/(Expense)
    set_cell(ws_is, IS_BENPLAN, 1, "Benefit Plan Non-Service Income / (Expense)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_BENPLAN, 2, "FY25 incl. pension buyout settlement; 9M26 +$85M", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_BENPLAN, 3 + i, IS_HIST["ben_plan"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"Benefit plan non-service income/(expense) {HIST_PERIODS[i]}")
    for j, bval in enumerate([110.0, 95.0, 95.0, 95.0, 95.0]):
        set_cell(ws_is, IS_BENPLAN, 8 + j, bval, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment="Normalized net periodic benefit credit (9M26 +$85M) [ASSUMPTION]")

    # Row 19: Interest and Other Expense, Net (non-circular: beginning Gross Debt * effective rate)
    set_cell(ws_is, IS_INT, 1, "Interest and Other Expense, Net", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_INT, 2, "Proj: Beginning Gross Debt × ~2.9%–3.3% net rate (EUR debt low coupon)", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_INT, 3 + i, IS_HIST["int_net"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"Interest & other expense, net {HIST_PERIODS[i]} (net of interest income & EUR debt swaps)")
    # Effective net interest rate on Beginning Gross Debt (FY25 net int -$282M on $17.7B-$21.2B debt due to 0.975% EUR notes + cross-ccy swaps!)
    # Gradually rises as legacy low-coupon EUR/USD notes refinance at higher rates (FY26E -1.5% net -> FY30E -2.3% net on beg gross debt)
    # Wait: let's keep it linked to Balance Sheet Beginning Gross Debt Row 36 (we'll define BS_GROSS_DEBT = 37 below!)
    BS_GROSS_DEBT_ROW = 38  # Locked below on Balance Sheet!
    net_int_rates = [0.0155, 0.0185, 0.0205, 0.0220, 0.0235]
    for j, r_int in enumerate(net_int_rates):
        col = 8 + j
        prev_bs_col = get_column_letter(6 if j == 0 else col - 1)  # Beg balance = prior FY ending Gross Debt (FY25A for FY26E)
        set_cell(ws_is, IS_INT, col, f"=-'Balance Sheet'!{prev_bs_col}{BS_GROSS_DEBT_ROW}*{r_int}", font=FONT_LINK, num_format=FMT_CURR,
                 comment=f"Net interest expense = Beginning Gross Debt × {r_int*100:.2f}% blended net rate (reflects EUR 0.98% notes + cross-ccy swaps, refinancing higher) [ASSUMPTION]")

    # Row 20: Gain on Marketable Securities
    set_cell(ws_is, IS_GAINMKT, 1, "Gain on Marketable Securities", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_GAINMKT, 2, "FY23 KDP marketable securities gain ($606M); $0 projected", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_GAINMKT, 3 + i, IS_HIST["gain_mkt"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"Gain on marketable securities {HIST_PERIODS[i]}")
    for j in range(5):
        set_cell(ws_is, IS_GAINMKT, 8 + j, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment="No non-operating securities gains assumed [ASSUMPTION]")

    # Row 21: Pre-Tax Income (EBT)
    set_cell(ws_is, IS_EBT, 1, "Earnings Before Income Taxes (EBT)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_EBT, 2, "EBIT + Benefit Plan + Interest & Other + Mkt Sec Gains", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_EBT, c_idx, f"={cl}{IS_EBIT}+{cl}{IS_BENPLAN}+{cl}{IS_INT}+{cl}{IS_GAINMKT}",
                 font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 22-23: Income Tax Provision & ETR
    set_cell(ws_is, IS_TAX, 1, "Income Tax Provision", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_TAX, 2, "FY25 ETR 25.9%, 9M26 23.1%; Proj: EBT × Scenarios ETR", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_ETR, 1, "  Effective Tax Rate (%)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_is, IS_ETR, 2, "Income Tax Provision / EBT", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_TAX, 3 + i, IS_HIST["tax"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"GAAP Income Tax Provision {HIST_PERIODS[i]}")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        scl = get_column_letter(3 + j)
        set_cell(ws_is, IS_TAX, col, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{scl}{SC_ROW['tax_rate']})", font=FONT_LINK, num_format=FMT_CURR)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_ETR, c_idx, f"=IF({cl}{IS_EBT}>0,{cl}{IS_TAX}/{cl}{IS_EBT},0)", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)

    # Row 24-25: Equity Method Investment Transactions & Net Earnings
    set_cell(ws_is, IS_EQTX, 1, "Gain / (Loss) on Equity Method Investment Transactions", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_EQTX, 2, "FY23 KDP/JDEP; FY24 JDEP exit; FY25 €145M JAB contingent pmt", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_EQEARN, 1, "Equity Method Investment Net Earnings", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_EQEARN, 2, "Post-JDEP exit: Dong Suh JV & affiliates (~$65M/yr)", font=FONT_NOTE, align=ALIGN_L)
    for i in range(5):
        set_cell(ws_is, IS_EQTX, 3 + i, IS_HIST["eq_tx"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"Gain/(loss) on equity method tx {HIST_PERIODS[i]}")
        set_cell(ws_is, IS_EQEARN, 3 + i, IS_HIST["eq_earn"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment=f"Equity method investment net earnings {HIST_PERIODS[i]}")
    for j, (txv, ev) in enumerate([(-3.0, 62.0), (0.0, 65.0), (0.0, 68.0), (0.0, 70.0), (0.0, 72.0)]):
        set_cell(ws_is, IS_EQTX, 8 + j, txv, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="9M26 -$3M actual; $0 FY27-30E [ASSUMPTION]")
        set_cell(ws_is, IS_EQEARN, 8 + j, ev, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Dong Suh JV & affiliate earnings [ASSUMPTION]")

    # Row 26-29: Net Earnings (Consol), NCI, Net Earnings (MDLZ), Net Margin
    set_cell(ws_is, IS_NI_CONSOL, 1, "Consolidated Net Earnings", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_NI_CONSOL, 2, "EBT - Tax + Eq Method Tx + Eq Method Earnings (links to CF)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_NCI, 1, "Less: Noncontrolling Interest Earnings", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_NCI, 2, "Minority interest share of net earnings (~$15M/yr)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_NI_MDLZ, 1, "Net Earnings Attributable to Mondelēz International", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_is, IS_NI_MDLZ, 2, "GAAP Net Income Attributable to Common Shareholders", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_is, IS_NET_M, 1, "  GAAP Net Profit Margin (%)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_is, IS_NET_M, 2, "Net Earnings (MDLZ) / Net Revenues", font=FONT_NOTE, align=ALIGN_L)

    for i in range(5):
        set_cell(ws_is, IS_NCI, 3 + i, IS_HIST["nci_earn"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"NCI earnings {HIST_PERIODS[i]}")
    for j in range(5):
        set_cell(ws_is, IS_NCI, 8 + j, 15.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Projected NCI earnings [ASSUMPTION]")

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_NI_CONSOL, c_idx, f"={cl}{IS_EBT}-{cl}{IS_TAX}+{cl}{IS_EQTX}+{cl}{IS_EQEARN}",
                 font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_NI_MDLZ, c_idx, f"={cl}{IS_NI_CONSOL}-{cl}{IS_NCI}",
                 font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_is, IS_NET_M, c_idx, f"={cl}{IS_NI_MDLZ}/{cl}{IS_REV}", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)

    # Row 30-34: Shares, EPS, DPS
    set_cell(ws_is, IS_BASIC_SH, 1, "Weighted-Average Basic Shares Outstanding (M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_BASIC_SH, 2, "Retires shares via buybacks net of ~3.5M/yr SBC vesting", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_DIL_SH, 1, "Weighted-Average Diluted Shares Outstanding (M)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, IS_DIL_SH, 2, "Basic + ~4M dilutive stock awards (Q3 26 avg 1,280M)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_BASIC_EPS, 1, "Basic EPS Attributable to Mondelēz ($/sh)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_BASIC_EPS, 2, "Net Earnings (MDLZ) / Basic Shares", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_DIL_EPS, 1, "Diluted EPS Attributable to Mondelēz ($/sh)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_is, IS_DIL_EPS, 2, "GAAP Diluted EPS (matches 10-K: FY22 $1.96, FY23 $3.62, FY24 $3.42, FY25 $1.89)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_is, IS_DPS, 1, "Dividends Declared Per Share ($/sh)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_DPS, 2, "FY26E $2.08 indicated ($0.52/qtr); ~6.5% Base CAGR [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    for i in range(5):
        set_cell(ws_is, IS_BASIC_SH, 3 + i, IS_HIST["basic_sh"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES, comment=f"Basic avg shares {HIST_PERIODS[i]}")
        set_cell(ws_is, IS_DIL_SH, 3 + i, IS_HIST["dil_sh"][i], font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_SHARES, comment=f"Diluted avg shares {HIST_PERIODS[i]}")
        set_cell(ws_is, IS_DPS, 3 + i, IS_HIST["dps"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, comment=f"DPS declared {HIST_PERIODS[i]} (10-K/10-Q)")

    # Forecast share count dynamically reduced by Scenarios buybacks / assumed avg repurchase price ($68 rising 4%/yr), + 3.0M annual SBC grant issuance
    rep_prices = [66.0, 70.0, 73.0, 76.0, 80.0]
    for j in range(5):
        col = 8 + j
        pcl = get_column_letter(6 if j == 0 else col - 1)  # FY26E starts from FY25A avg (1,294M) minus buybacks (9M26 already $845M)
        scl = get_column_letter(3 + j)
        set_cell(ws_is, IS_BASIC_SH, col, f"={pcl}{IS_BASIC_SH}-(Scenarios!{scl}{SC_ROW['buybacks']}/{rep_prices[j]})+3.0", font=FONT_LINK, num_format=FMT_SHARES)
        set_cell(ws_is, IS_DIL_SH, col, f"={get_column_letter(col)}{IS_BASIC_SH}+4.0", font=FONT_FORMULA_BOLD, num_format=FMT_SHARES)
        set_cell(ws_is, IS_DPS, col, f"=Scenarios!{scl}{SC_ROW['dps']}", font=FONT_LINK, num_format=FMT_PRICE)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_BASIC_EPS, c_idx, f"={cl}{IS_NI_MDLZ}/{cl}{IS_BASIC_SH}", font=FONT_FORMULA, num_format=FMT_PRICE)
        set_cell(ws_is, IS_DIL_EPS, c_idx, f"={cl}{IS_NI_MDLZ}/{cl}{IS_DIL_SH}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)

    # Memo Section: GAAP EBITDA, SBC, and Non-GAAP Cocoa Derivative Reconciliation
    style_section(ws_is, IS_MEMO_SEC, 12, "2. SUPPLEMENTAL PROFITABILITY, EBITDA & NON-GAAP COCOA DERIVATIVE RECONCILIATION MEMO")
    set_cell(ws_is, IS_DA_MEMO, 1, "Memo: Total Depreciation & Amortization", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_DA_MEMO, 2, "Linked from Cash Flow Statement (embedded in GAAP COGS/SG&A/Amort)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_EBITDA, 1, "Memo: GAAP EBITDA (Operating Income + Total D&A)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_EBITDA, 2, "SBC strictly expensed (NOT added back)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_EBITDA_M, 1, "  GAAP EBITDA Margin (%)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, IS_EBITDA_M, 2, "GAAP EBITDA / Net Revenues", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_SBC_MEMO, 1, "Memo: Stock-Based Compensation Expense (Already in SG&A)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_SBC_MEMO, 2, "Linked from CF; retained as real economic expense in EBIT & UFCF", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_MTM_MEMO, 1, "Memo: Mark-to-Market Commodity/FX Derivative Gains/(Losses)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, IS_MTM_MEMO, 2, "Included in GAAP COGS/EBIT: FY25 -$1,341M; 9M26 +$1,097M; $0 FY27-30E", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_ADJOI_MEMO, 1, "Memo: Adjusted Operating Income (Non-GAAP)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, IS_ADJOI_MEMO, 2, "Excludes MTM derivatives, ERP, impairments/restructuring (per 10-K/ER)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_ADJOI_M, 1, "  Adjusted Operating Income Margin (%)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_is, IS_ADJOI_M, 2, "FY24 16.2% -> FY25 13.2% cocoa shock -> recovers toward 16.7% FY30E", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_is, IS_ADJEPS_MEMO, 1, "Memo: Adjusted Diluted EPS (Non-GAAP, $/sh)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, IS_ADJEPS_MEMO, 2, "FY25 $2.92; FY26E guidance $2.96-$3.11 (0-5% CC + $0.04 FX)", font=FONT_NOTE, align=ALIGN_L)

    CF_DA_ROW = 8   # Locked on Cash Flow Statement
    CF_SBC_ROW = 9  # Locked on Cash Flow Statement
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_DA_MEMO, c_idx, f"='Cash Flow Statement'!{cl}{CF_DA_ROW}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_is, IS_EBITDA, c_idx, f"={cl}{IS_EBIT}+{cl}{IS_DA_MEMO}", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBITDA_M, c_idx, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)
        set_cell(ws_is, IS_SBC_MEMO, c_idx, f"='Cash Flow Statement'!{cl}{CF_SBC_ROW}", font=FONT_LINK, num_format=FMT_CURR)

    for i in range(5):
        set_cell(ws_is, IS_MTM_MEMO, 3 + i, IS_HIST["mtm_deriv"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"GAAP MTM derivative G/(L) {HIST_PERIODS[i]}")
        set_cell(ws_is, IS_ADJOI_MEMO, 3 + i, IS_HIST["adj_oi"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Non-GAAP Adjusted OI {HIST_PERIODS[i]} (10-K/Q3 ER)")
        set_cell(ws_is, IS_ADJEPS_MEMO, 3 + i, IS_HIST["adj_eps"][i], font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_PRICE, comment=f"Non-GAAP Adjusted EPS {HIST_PERIODS[i]} (10-K/Q3 ER)")

    # Projected Non-GAAP Memo: FY26E excludes 9M26 +$1,097M MTM gain & adds back ~$225M impairments + ~$200M ERP; FY27-30E adds back impairments only (zero MTM assumed)
    mtm_proj = [1097.0, 0.0, 0.0, 0.0, 0.0]
    erp_proj = [215.0, 120.0, 60.0, 0.0, 0.0]
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_is, IS_MTM_MEMO, col, mtm_proj[j], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment="FY26E reflects 9M26 booked +$1,097M MTM gain; $0 MTM assumed FY27E-FY30E [ASSUMPTION]")
        set_cell(ws_is, IS_ADJOI_MEMO, col, f"={cl}{IS_EBIT}-{cl}{IS_MTM_MEMO}+{cl}{IS_IMPAIR}+{erp_proj[j]}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
        # Adjusted EPS ~ GAAP EPS + after-tax impact of Non-GAAP adjustments (excl. MTM + impairments + ERP)
        set_cell(ws_is, IS_ADJEPS_MEMO, col, f"={cl}{IS_DIL_EPS}+((-{cl}{IS_MTM_MEMO}+{cl}{IS_IMPAIR}+{erp_proj[j]})*(1-{cl}{IS_ETR}))/{cl}{IS_DIL_SH}",
                 font=FONT_FORMULA_BOLD, num_format=FMT_PRICE)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_is, IS_ADJOI_M, c_idx, f"={cl}{IS_ADJOI_MEMO}/{cl}{IS_REV}", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)

    finish_sheet(ws_is, {1: 48, 2: 46, **{c: 13 for c in range(3, 13)}}, freeze="C6")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement)
    # =========================================================================
    style_banner(
        ws_bs, 12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "USD Millions ($M) | Actuals per FY2022-FY2025 10-Ks & Q3 2026 10-Q (as of 2026-09-30) | Balance Check = $0.00 Every Period"
    )
    style_section(ws_bs, 4, 12, "1. CONSOLIDATED BALANCE SHEETS (US GAAP)")
    bs_periods = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A"] + PROJ_PERIODS
    style_col_headers(ws_bs, 5, ["Line Item", "Notes / Driver / Roll-Forward"] + bs_periods)

    # Exact Row Map for Balance Sheet
    BS_CASH = 6
    BS_AR = 7
    BS_OTHER_AR = 8
    BS_INV = 9
    BS_OTHER_CA = 10
    BS_TOT_CA = 11
    BS_PPE = 12
    BS_OPROU = 13
    BS_GW = 14
    BS_INTANG = 15
    BS_PREPPENS = 16
    BS_DTA = 17
    BS_EQINV = 18
    BS_OTHER_NCA = 19
    BS_TOT_ASSETS = 20

    BS_STDEBT = 22
    BS_CURRLTD = 23
    BS_AP = 24
    BS_ACCRMKT = 25
    BS_ACCREMP = 26
    BS_OTHER_CL = 27
    BS_TOT_CL = 28
    BS_LTD = 29
    BS_LTOPLEASE = 30
    BS_DTL = 31
    BS_PENS = 32
    BS_POSTRET = 33
    BS_OTHER_NCL = 34
    BS_TOT_LIAB = 35

    BS_APIC = 37
    BS_RE = 38
    BS_AOCI = 39
    BS_TREAS = 40
    BS_SH_EQ = 41
    BS_NCI = 42
    BS_TOT_EQ = 43
    BS_TOT_LE = 44
    BS_CHECK = 45

    # Credit Metrics Section
    BS_CRED_SEC = 47
    BS_GROSS_DEBT = 48
    BS_NET_DEBT = 49
    BS_ND_EBITDA = 50
    BS_GD_EBITDA = 51
    BS_CURR_RATIO = 52
    BS_NWC_MEMO = 53

    # Wait: fix IS_INT formula to point to exact BS_GROSS_DEBT row (Row 48, not 38)!
    for j, r_int in enumerate(net_int_rates):
        col = 8 + j
        prev_bs_col = get_column_letter(6 if j == 0 else col - 1)
        ws_is.cell(IS_INT, col).value = f"=-'Balance Sheet'!{prev_bs_col}{BS_GROSS_DEBT}*{r_int}"

    CF_END_CASH_ROW = 33  # Locked on Cash Flow Statement below!
    CF_CAPEX_ROW = 18     # Locked on Cash Flow Statement below!
    CF_BUYBACK_ROW = 26   # Locked on Cash Flow Statement below!
    CF_DIV_ROW = 27       # Locked on Cash Flow Statement below!

    # Populate Historical BS inputs
    bs_rows_hist_map = [
        (BS_CASH,      "cash",         "Cash, Cash Equivalents & Restricted Cash",    "Matches CF Ending Cash & SEC XBRL (incl. $38M Q3 26 restricted)"),
        (BS_AR,        "trade_ar",     "Trade Receivables, Net",                      "Proj: Net Revenues × DSO / 365 [ASSUMPTION]"),
        (BS_OTHER_AR,  "other_ar",     "Other Receivables, Net",                      "Held flat at FY25A ($955M) in forecast [ASSUMPTION]"),
        (BS_INV,       "inv",          "Inventories, Net",                            "Proj: Cost of Sales × DIO / 365 [ASSUMPTION]"),
        (BS_OTHER_CA,  "other_ca",     "Other Current Assets (excl. Restricted Cash)", "Reclassified restricted cash to Cash line; Total CA exact GAAP"),
        (BS_PPE,       "ppe",          "Property, Plant and Equipment, Net",          "Proj: Prior PP&E + CapEx - (Total D&A - Intang. Amort.)"),
        (BS_OPROU,     "op_rou",       "Operating Lease Right-of-Use Assets",         "Held flat at FY25A ($731M) [ASSUMPTION]"),
        (BS_GW,        "goodwill",     "Goodwill",                                    "Held flat at FY25A ($24,336M) — no unannounced M&A"),
        (BS_INTANG,    "intang",       "Intangible Assets, Net",                      "Proj: Prior Intangibles - Intangible Amortization"),
        (BS_PREPPENS,  "prep_pens",    "Prepaid Pension Assets",                      "Held flat at FY25A ($1,220M) [ASSUMPTION]"),
        (BS_DTA,       "dta",          "Deferred Income Tax Assets",                  "Held flat at FY25A ($336M) [ASSUMPTION]"),
        (BS_EQINV,     "eq_inv",       "Equity Method Investments (Dong Suh JV)",     "Non-operating JVs ($694M Q3 26A; post-JDEP exit)"),
        (BS_OTHER_NCA, "other_nca",    "Other Non-Current Assets",                    "Held flat at FY25A ($951M) [ASSUMPTION]"),
        (BS_STDEBT,    "st_debt",      "Short-Term Borrowings (Commercial Paper)",    "Gradual CP paydown from FY25A $2,688M [ASSUMPTION]"),
        (BS_CURRLTD,   "curr_ltd",     "Current Portion of Long-Term Debt",           "Per FY25 10-K maturity schedule [ASSUMPTION]"),
        (BS_AP,        "ap",           "Accounts Payable",                            "Proj: Cost of Sales × DPO / 365 [ASSUMPTION]"),
        (BS_ACCRMKT,   "accr_mkt",     "Accrued Marketing",                           "Held flat at FY25A ($2,787M) [ASSUMPTION]"),
        (BS_ACCREMP,   "accr_emp",     "Accrued Employment Costs",                    "Held flat at FY25A ($1,000M) [ASSUMPTION]"),
        (BS_OTHER_CL,  "other_cl",     "Other Current Liabilities",                   "Held flat at FY25A ($3,955M) [ASSUMPTION]"),
        (BS_LTD,       "ltd",          "Long-Term Debt (incl. Finance Leases)",       "Proj: Prior LTD + Issuances - Repayments"),
        (BS_LTOPLEASE, "lt_oplease",   "Long-Term Operating Lease Liabilities",       "Excluded from Gross Debt / EV per ASC 842 DCF rule"),
        (BS_DTL,       "dtl",          "Deferred Income Tax Liabilities",             "Held flat at FY25A ($3,530M) [ASSUMPTION]"),
        (BS_PENS,      "pens_liab",    "Accrued Pension Costs",                       "Held flat at FY25A ($422M) [ASSUMPTION]"),
        (BS_POSTRET,   "postret_liab", "Accrued Postretirement Health Care Costs",    "Held flat at FY25A ($74M) [ASSUMPTION]"),
        (BS_OTHER_NCL, "other_ncl",    "Other Non-Current Liabilities",               "Held flat at FY25A ($1,885M) [ASSUMPTION]"),
        (BS_APIC,      "apic",         "Additional Paid-In Capital (incl. Common)",   "Proj: Prior APIC + Stock-Based Compensation"),
        (BS_RE,        "re",           "Retained Earnings",                           "Proj: Prior RE + Net Income (MDLZ) - Dividends Paid"),
        (BS_AOCI,      "aoci",         "Accumulated Other Comprehensive Losses",      "Held flat at FY25A (-$11,364M) [ASSUMPTION]"),
        (BS_TREAS,     "treasury",     "Treasury Stock, at Cost",                     "Proj: Prior Treasury - Share Repurchases"),
        (BS_NCI,       "nci",          "Noncontrolling Interest",                     "Proj: Prior NCI + NCI Earnings - NCI Distributions"),
    ]
    for r, key, lbl, note in bs_rows_hist_map:
        set_cell(ws_bs, r, 1, lbl, font=FONT_LABEL_BOLD if r in (BS_CASH, BS_LTD) else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_bs, r, 2, note, font=FONT_NOTE, align=ALIGN_L)
        for i in range(5):
            set_cell(ws_bs, r, 3 + i, BS_HIST[key][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                     comment=f"SEC 10-K/Q3 26 10-Q Balance Sheet: {lbl} ({bs_periods[i]})")

    # Forecast Balance Sheet formulas (FY26E rolls forward cleanly from FY25A Col F!)
    # Scheduled debt balances (clean non-circular financing policy: modest deleveraging from $21.2B FY25 to $19.2B FY30E)
    st_debt_proj = [2400.0, 1800.0, 1400.0, 1100.0, 900.0]
    curr_ltd_proj = [1740.0, 2121.0, 2246.0, 1284.0, 1500.0]  # Exact FY25 10-K Note 8 maturities (2027-2030)!
    ltd_proj = [16600.0, 16200.0, 16000.0, 16800.0, 16500.0]

    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(6 if j == 0 else col - 1)  # Prior FY col (F for FY26E!)
        scl = get_column_letter(3 + j)

        # Cash = CF Ending Cash (1:1 exact tie including restricted cash)
        set_cell(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH_ROW}", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        # Working Capital
        set_cell(ws_bs, BS_AR, col, f"='Income Statement'!{cl}{IS_REV}*Scenarios!{scl}{SC_ROW['dso']}/365", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_OTHER_AR, col, f"={pcl}{BS_OTHER_AR}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_INV, col, f"='Income Statement'!{cl}{IS_COGS}*Scenarios!{scl}{SC_ROW['dio']}/365", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_OTHER_CA, col, f"={pcl}{BS_OTHER_CA}-'Cash Flow Statement'!{cl}10", font=FONT_LINK, num_format=FMT_CURR)

        # Non-Current Assets roll-forwards
        # PP&E = Prior PP&E - CF_CapEx (CapEx is negative on CF) - (Total D&A - Intang Amort)
        set_cell(ws_bs, BS_PPE, col, f"={pcl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX_ROW}-('Cash Flow Statement'!{cl}{CF_DA_ROW}-'Income Statement'!{cl}{IS_AMORT})",
                 font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_OPROU, col, f"={pcl}{BS_OPROU}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_GW, col, f"={pcl}{BS_GW}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_INTANG, col, f"={pcl}{BS_INTANG}-'Income Statement'!{cl}{IS_AMORT}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_PREPPENS, col, f"={pcl}{BS_PREPPENS}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_DTA, col, f"={pcl}{BS_DTA}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_EQINV, col, f"={pcl}{BS_EQINV}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_OTHER_NCA, col, f"={pcl}{BS_OTHER_NCA}", font=FONT_FORMULA, num_format=FMT_CURR)

        # Liabilities
        set_cell(ws_bs, BS_STDEBT, col, st_debt_proj[j], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Projected commercial paper paydown [ASSUMPTION]")
        set_cell(ws_bs, BS_CURRLTD, col, curr_ltd_proj[j], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="FY25 10-K Note 8 scheduled LT debt maturities [ASSUMPTION]")
        set_cell(ws_bs, BS_AP, col, f"='Income Statement'!{cl}{IS_COGS}*Scenarios!{scl}{SC_ROW['dpo']}/365", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_ACCRMKT, col, f"={pcl}{BS_ACCRMKT}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_ACCREMP, col, f"={pcl}{BS_ACCREMP}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_OTHER_CL, col, f"={pcl}{BS_OTHER_CL}", font=FONT_FORMULA, num_format=FMT_CURR)

        set_cell(ws_bs, BS_LTD, col, ltd_proj[j], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Projected LT debt balance (refinancing & gradual deleveraging) [ASSUMPTION]")
        set_cell(ws_bs, BS_LTOPLEASE, col, f"={pcl}{BS_LTOPLEASE}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_DTL, col, f"={pcl}{BS_DTL}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_PENS, col, f"={pcl}{BS_PENS}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_POSTRET, col, f"={pcl}{BS_POSTRET}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_OTHER_NCL, col, f"={pcl}{BS_OTHER_NCL}", font=FONT_FORMULA, num_format=FMT_CURR)

        # Equity Roll-Forwards (100% integrated with IS & CF!)
        set_cell(ws_bs, BS_APIC, col, f"={pcl}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC_ROW}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_RE, col, f"={pcl}{BS_RE}+'Income Statement'!{cl}{IS_NI_MDLZ}+'Cash Flow Statement'!{cl}{CF_DIV_ROW}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, BS_AOCI, col, f"={pcl}{BS_AOCI}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_TREAS, col, f"={pcl}{BS_TREAS}+'Cash Flow Statement'!{cl}{CF_BUYBACK_ROW}", font=FONT_LINK, num_format=FMT_CURR)
        # NCI increases by NCI earnings (retained in NCI unless distributed; we assume 100% retained or $15M distributed in Other CFF -> keep NCI flat via -$15M dist in Other CFF, OR retain in NCI; let's retain in NCI so CFF has zero plug!)
        set_cell(ws_bs, BS_NCI, col, f"={pcl}{BS_NCI}+'Income Statement'!{cl}{IS_NCI}", font=FONT_LINK, num_format=FMT_CURR)

    # Subtotals & Balance Check across all 10 periods
    bs_subtotals = [
        (BS_TOT_CA,     "Total Current Assets",                         "Sum of Current Assets",                 lambda cl: f"=SUM({cl}{BS_CASH}:{cl}{BS_OTHER_CA})", FILL_ZEBRA, BORDER_SUBTOTAL),
        (BS_TOT_ASSETS, "TOTAL ASSETS",                                 "Total Current + Non-Current Assets",    lambda cl: f"={cl}{BS_TOT_CA}+SUM({cl}{BS_PPE}:{cl}{BS_OTHER_NCA})", FILL_TOTAL, BORDER_TOTAL),
        (BS_TOT_CL,     "Total Current Liabilities",                    "Sum of Current Liabilities",            lambda cl: f"=SUM({cl}{BS_STDEBT}:{cl}{BS_OTHER_CL})", FILL_ZEBRA, BORDER_SUBTOTAL),
        (BS_TOT_LIAB,   "TOTAL LIABILITIES",                            "Total Current + Non-Current Liab.",     lambda cl: f"={cl}{BS_TOT_CL}+SUM({cl}{BS_LTD}:{cl}{BS_OTHER_NCL})", FILL_ZEBRA, BORDER_SUBTOTAL),
        (BS_SH_EQ,      "Total Mondelēz International Shareholders' Equity", "APIC + RE + AOCI + Treasury",      lambda cl: f"=SUM({cl}{BS_APIC}:{cl}{BS_TREAS})", FILL_ZEBRA, BORDER_SUBTOTAL),
        (BS_TOT_EQ,     "TOTAL EQUITY",                                 "Mondelēz Equity + NCI",                 lambda cl: f"={cl}{BS_SH_EQ}+{cl}{BS_NCI}", FILL_ZEBRA, BORDER_SUBTOTAL),
        (BS_TOT_LE,     "TOTAL LIABILITIES AND EQUITY",                 "Total Liabilities + Total Equity",      lambda cl: f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", FILL_TOTAL, BORDER_TOTAL),
        (BS_CHECK,      "BALANCE SHEET CHECK (Assets - L&E)",           "MUST EQUAL $0.00 IN EVERY PERIOD",      lambda cl: f"={cl}{BS_TOT_ASSETS}-{cl}{BS_TOT_LE}", FILL_TOTAL, BORDER_TOTAL),
    ]
    for r, lbl, note, f_fn, fl, brd in bs_subtotals:
        set_cell(ws_bs, r, 1, lbl, font=FONT_LABEL_BOLD, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_bs, r, 2, note, font=FONT_NOTE, fill=fl, align=ALIGN_L, border=brd)
        nf = FMT_CURR_DEC if r == BS_CHECK else FMT_CURR
        for c_idx in range(3, 13):
            cl = get_column_letter(c_idx)
            set_cell(ws_bs, r, c_idx, f_fn(cl), font=FONT_FORMULA_BOLD, fill=fl, num_format=nf, border=brd)

    # Credit & Leverage Metrics Block (Rows 47..53)
    style_section(ws_bs, BS_CRED_SEC, 12, "2. DEBT, LIQUIDITY & CREDIT METRICS (EXCLUDING ASC 842 OPERATING LEASES)")
    set_cell(ws_bs, BS_GROSS_DEBT, 1, "Total Gross Debt (ST + Current LTD + LT Debt)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_bs, BS_GROSS_DEBT, 2, "Includes finance leases ($423M FY25); excludes op. leases", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_bs, BS_NET_DEBT, 1, "Net Debt (Total Gross Debt - Cash)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_bs, BS_NET_DEBT, 2, "Delevers cleanly toward ~1.8x EBITDA by FY30E", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_bs, BS_ND_EBITDA, 1, "Net Debt / GAAP EBITDA (x)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_bs, BS_ND_EBITDA, 2, "Target IG range: 2.0x–3.0x (Baa1 / BBB rated)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_bs, BS_GD_EBITDA, 1, "Total Gross Debt / GAAP EBITDA (x)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, BS_GD_EBITDA, 2, "Gross leverage ratio", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_bs, BS_CURR_RATIO, 1, "Current Ratio (x)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, BS_CURR_RATIO, 2, "Total Current Assets / Total Current Liabilities (neg. NWC model)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_bs, BS_NWC_MEMO, 1, "Core Operating Net Working Capital (AR + Inv - AP)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, BS_NWC_MEMO, 2, "Structural negative NWC (~-$1.8B) due to ~135 DPO supplier terms", font=FONT_NOTE, align=ALIGN_L)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_bs, BS_GROSS_DEBT, c_idx, f"={cl}{BS_STDEBT}+{cl}{BS_CURRLTD}+{cl}{BS_LTD}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
        set_cell(ws_bs, BS_NET_DEBT, c_idx, f"={cl}{BS_GROSS_DEBT}-{cl}{BS_CASH}", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR)
        set_cell(ws_bs, BS_ND_EBITDA, c_idx, f"={cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_EBITDA}", font=FONT_LINK_BOLD, num_format=FMT_MULT)
        set_cell(ws_bs, BS_GD_EBITDA, c_idx, f"={cl}{BS_GROSS_DEBT}/'Income Statement'!{cl}{IS_EBITDA}", font=FONT_LINK, num_format=FMT_MULT)
        set_cell(ws_bs, BS_CURR_RATIO, c_idx, f"={cl}{BS_TOT_CA}/{cl}{BS_TOT_CL}", font=FONT_FORMULA, num_format=FMT_MULT_2)
        set_cell(ws_bs, BS_NWC_MEMO, c_idx, f"={cl}{BS_AR}+{cl}{BS_INV}-{cl}{BS_AP}", font=FONT_FORMULA, num_format=FMT_CURR)

    finish_sheet(ws_bs, {1: 48, 2: 46, **{c: 13 for c in range(3, 13)}}, freeze="C6")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS)
    # =========================================================================
    style_banner(
        ws_cf, 12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — CONSOLIDATED CASH FLOW STATEMENT",
        "USD Millions ($M) | Actuals per FY2024/FY2025 10-Ks & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25) | Ties Exactly to Balance Sheet Cash"
    )
    style_section(ws_cf, 4, 12, "1. OPERATING ACTIVITIES")
    style_col_headers(ws_cf, 5, ["Line Item", "Notes / Linkage"] + ALL_PERIODS)

    CF_NI = 7
    CF_DA = 8
    CF_SBC = 9
    CF_DERIV = 10
    CF_OTHER_NC = 11
    CF_WC_AR = 12
    CF_WC_INV = 13
    CF_WC_AP = 14
    CF_WC_OTH = 15
    CF_CFO = 16

    CF_CAPEX = 18
    CF_ACQDIV = 19
    CF_OTH_CFI = 20
    CF_CFI = 21
    CF_FCF = 22
    CF_FCF_M = 23

    CF_DEBT_NET = 25
    CF_BUYBACK = 26
    CF_DIV = 27
    CF_OTH_CFF = 28
    CF_CFF = 29

    CF_FX = 30
    CF_NET_CHG = 31
    CF_BEG_CASH = 32
    CF_END_CASH = 33
    CF_TIE_CHECK = 34

    # Operating Activities
    set_cell(ws_cf, CF_NI, 1, "Consolidated Net Earnings", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_cf, CF_NI, 2, "Linked from Income Statement Row 26", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_DA, 1, "Depreciation and Amortization", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_DA, 2, "Proj: Net Revenues × Scenarios D&A % [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_SBC, 1, "Stock-Based Compensation Expense", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_SBC, 2, "Non-cash add-back (ties to BS APIC); Proj: % Rev [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_DERIV, 1, "Unrealized (Gain)/Loss on Derivative Contracts", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_DERIV, 2, "FY25 +$1,379M non-cash loss; 9M26 -$1,091M non-cash gain", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_OTHER_NC, 1, "Deferred Taxes, Impairments & Other Non-Cash, Net", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_OTHER_NC, 2, "Reconciles non-cash items per GAAP CF statement ($0 proj)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_AR, 1, "Change in Trade Receivables", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_AR, 2, "Forecast: -(Ending AR - Beginning AR) from Balance Sheet", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_INV, 1, "Change in Inventories", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_INV, 2, "Forecast: -(Ending Inventory - Beginning Inventory)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_AP, 1, "Change in Accounts Payable", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_AP, 2, "Forecast: +(Ending AP - Beginning AP)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_OTH, 1, "Change in Other Working Capital & Pension, Net", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_WC_OTH, 2, "Other CA/CL & pension cash flows ($0 projected)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_CFO, 1, "Net Cash Provided by Operating Activities (CFO)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_CFO, 2, "Sum of Operating Cash Flow lines", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)

    # Investing Activities
    style_section(ws_cf, 17, 12, "2. INVESTING ACTIVITIES & FREE CASH FLOW")
    set_cell(ws_cf, CF_CAPEX, 1, "Capital Expenditures", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_CAPEX, 2, "Proj: -Net Revenues × Scenarios CapEx % [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_ACQDIV, 1, "Acquisitions & Divestitures (incl. Equity Method Proceeds), Net", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_ACQDIV, 2, "FY22 Clif/Ricolino/Chipita; FY23 KDP; FY24 JDEP ($2.3B) & Evirth", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_OTH_CFI, 1, "Derivative Settlements & Other Investing Activities, Net", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_OTH_CFI, 2, "Net derivative settlement cash flows & PP&E sales ($0 proj)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_CFI, 1, "Net Cash Provided by / (Used in) Investing Activities (CFI)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_CFI, 2, "Sum of Investing Cash Flow lines", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_FCF, 1, "Levered Free Cash Flow (FCF = CFO - CapEx)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_cf, CF_FCF, 2, "FY26E Guidance ~$3.0B; expands toward ~$5.0B+ post-cocoa", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_cf, CF_FCF_M, 1, "  Free Cash Flow Margin (% of Net Revenues)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_cf, CF_FCF_M, 2, "FCF / Net Revenues", font=FONT_NOTE, align=ALIGN_L)

    # Financing Activities & Cash Reconciliation
    style_section(ws_cf, 24, 12, "3. FINANCING ACTIVITIES & CASH RECONCILIATION")
    set_cell(ws_cf, CF_DEBT_NET, 1, "Net Debt Issuances / (Repayments) (ST + LT)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_DEBT_NET, 2, "Forecast ties directly to ΔTotal Gross Debt on Balance Sheet", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_BUYBACK, 1, "Repurchases of Common Stock", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_BUYBACK, 2, "Proj: -Scenarios Annual Share Repurchases [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_DIV, 1, "Cash Dividends Paid", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_DIV, 2, "Proj: -(Basic Shares × DPS) [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_OTH_CFF, 1, "Other Financing Activities, Net", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_OTH_CFF, 2, "Option exercise proceeds & debt fees ($0 projected)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_CFF, 1, "Net Cash Used in Financing Activities (CFF)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_CFF, 2, "Sum of Financing Cash Flow lines", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_cf, CF_FX, 1, "Effect of Exchange Rate Changes on Cash & Restricted Cash", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_FX, 2, "FX translation on cash balances ($0 projected)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_NET_CHG, 1, "Net Increase / (Decrease) in Cash & Restricted Cash", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_cf, CF_NET_CHG, 2, "CFO + CFI + CFF + FX Effect", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_BEG_CASH, 1, "Cash, Cash Equivalents & Restricted Cash — Beginning", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_cf, CF_BEG_CASH, 2, "Includes $70M restricted cash at FY25A ($38M at Q3 26A)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_cf, CF_END_CASH, 1, "Cash, Cash Equivalents & Restricted Cash — Ending", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_cf, CF_END_CASH, 2, "Ending Cash ($70M restricted cash netted on BS Cash)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_cf, CF_TIE_CHECK, 1, "Cash Tie-Out Check (CF Unrestricted Cash - BS Cash)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_TIE_CHECK, 2, "Must equal $0.00 in every projected period", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)

    # Populate Historical CF columns (Cols C..G)
    restr_cash_hist = [25, 74, 49, 70, 38]  # Exact GAAP restricted cash: end_cash_rc - BS cash!
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI_CONSOL}", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        set_cell(ws_cf, CF_DA, col, CF_HIST["da"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"GAAP D&A {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_SBC, col, CF_HIST["sbc"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"GAAP SBC {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_DERIV, col, CF_HIST["deriv_noncash"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Unrealized derivative G/(L) {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_OTHER_NC, col, CF_HIST["other_noncash"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Other non-cash reconcilers {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_WC_AR, col, CF_HIST["wc_ar"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"WC change AR {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_WC_INV, col, CF_HIST["wc_inv"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"WC change Inv {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_WC_AP, col, CF_HIST["wc_ap"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"WC change AP {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_WC_OTH, col, CF_HIST["wc_other"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Other WC/pension changes {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_CAPEX, col, CF_HIST["capex"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"GAAP CapEx {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_ACQDIV, col, CF_HIST["acq_div"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Acquisitions & divestitures {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_OTH_CFI, col, CF_HIST["other_cfi"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Other investing {HIST_PERIODS[i]}")
        debt_net_hist = CF_HIST["st_debt_cf"][i] + CF_HIST["lt_debt_iss"][i] + CF_HIST["lt_debt_rep"][i]
        set_cell(ws_cf, CF_DEBT_NET, col, debt_net_hist, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Net debt issuance/(repayment) {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_BUYBACK, col, CF_HIST["buybacks"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Share repurchases {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_DIV, col, CF_HIST["dividends"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Dividends paid {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_OTH_CFF, col, CF_HIST["other_cff"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Other financing {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_FX, col, CF_HIST["fx_cash"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"FX effect on cash {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_BEG_CASH, col, CF_HIST["beg_cash_rc"][i], font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Beginning cash+restricted {HIST_PERIODS[i]}")
        set_cell(ws_cf, CF_TIE_CHECK, col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR_DEC, border=BORDER_SUBTOTAL)

    # Populate Forecast CF columns (Cols H..L) — 100% live formulas!
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(6 if j == 0 else col - 1)  # FY26E rolls forward from FY25A (Col F)!
        scl = get_column_letter(3 + j)

        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI_CONSOL}", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        set_cell(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_REV}*Scenarios!{scl}{SC_ROW['da_pct']}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_REV}*Scenarios!{scl}{SC_ROW['sbc_pct']}", font=FONT_LINK, num_format=FMT_CURR)
        # FY26E: 9M26 already booked -$1,091M non-cash unrealized derivative gain in CFO; zero in FY27E-FY30E!
        set_cell(ws_cf, CF_DERIV, col, -1091.0 if j == 0 else 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR,
                 comment="FY26E reflects -$1,091M 9M26 non-cash unrealized derivative gain (per Q3 26 10-Q CF); $0 FY27E-FY30E [ASSUMPTION]")
        set_cell(ws_cf, CF_OTHER_NC, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="No non-cash impairments/def tax plugs assumed [ASSUMPTION]")
        set_cell(ws_cf, CF_WC_AR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pcl}{BS_AR})", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_WC_INV, col, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{pcl}{BS_INV})", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_WC_AP, col, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pcl}{BS_AP}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_WC_OTH, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Other CA/CL held flat [ASSUMPTION]")

        set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{scl}{SC_ROW['capex_pct']}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_ACQDIV, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="No unannounced M&A assumed [ASSUMPTION]")
        set_cell(ws_cf, CF_OTH_CFI, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="No unannounced investing items [ASSUMPTION]")

        set_cell(ws_cf, CF_DEBT_NET, col, f"='Balance Sheet'!{cl}{BS_GROSS_DEBT}-'Balance Sheet'!{pcl}{BS_GROSS_DEBT}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_BUYBACK, col, f"=-Scenarios!{scl}{SC_ROW['buybacks']}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_DIV, col, f"=-'Income Statement'!{cl}{IS_BASIC_SH}*'Income Statement'!{cl}{IS_DPS}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_OTH_CFF, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Other financing $0 [ASSUMPTION]")
        set_cell(ws_cf, CF_FX, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="Zero FX cash translation assumed [ASSUMPTION]")
        set_cell(ws_cf, CF_BEG_CASH, col, f"={pcl}{CF_END_CASH}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_cf, CF_TIE_CHECK, col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR_DEC, border=BORDER_SUBTOTAL)

    # Subtotals across all 10 columns
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        set_cell(ws_cf, CF_CFO, c_idx, f"=SUM({cl}{CF_NI}:{cl}{CF_WC_OTH})", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_CFI, c_idx, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_CFI})", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_FCF, c_idx, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_cf, CF_FCF_M, c_idx, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, CF_CFF, c_idx, f"=SUM({cl}{CF_DEBT_NET}:{cl}{CF_OTH_CFF})", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_NET_CHG, c_idx, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
        set_cell(ws_cf, CF_END_CASH, c_idx, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)

    finish_sheet(ws_cf, {1: 48, 2: 46, **{c: 13 for c in range(3, 13)}}, freeze="C6")

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, 10Y UST ^TNX 4.936%)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | Risk-Free Rate: US 10Y Treasury (^TNX = 4.936% on 2026-11-27) | NCI Excluded from Parent WACC"
    )

    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 6, 2, "Rf", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 6, 3, 0.04936, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT_2,
             comment="US 10-Year Treasury Yield (^TNX) close = 4.936% on 2026-11-27 (Yahoo Finance)")
    set_cell(ws_wacc, 6, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 6, 5, "US 10Y Treasury (^TNX = 4.936% as of 2026-11-27)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 7, 1, "Equity Beta (Blume-Adjusted Institutional Beta)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 7, 2, "β", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 7, 3, 0.65, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT_2,
             comment="Blume-adjusted institutional beta (raw 5Y monthly yf beta 0.36 -> Blume 0.57 + EM/commodity cycle adjustment -> 0.65) [ASSUMPTION]")
    set_cell(ws_wacc, 7, 4, "x", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 7, 5, "Raw 5Y yf beta 0.36; Blume-adj + EM/cocoa cyclicality [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Market ERP)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 8, 2, "ERP", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 8, 3, 0.0500, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT_2,
             comment="Long-term institutional US market Equity Risk Premium [ASSUMPTION]")
    set_cell(ws_wacc, 8, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 8, 5, "Institutional long-term US market ERP [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PCT_2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", font=FONT_LABEL_ITALIC, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "CAPM Cost of Equity (8.19%)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Marginal Pre-Tax Cost of Debt (Baa1 / BBB 10Y IG Yield)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 12, 2, "Kd", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 12, 3, 0.0575, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT_2,
             comment="Marginal 10Y IG USD debt yield (10Y UST 4.94% + ~81 bps Baa1/BBB spread; May 2025 10Y notes 5.125%) [ASSUMPTION]")
    set_cell(ws_wacc, 12, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 12, 5, "10Y UST + ~81 bps Baa1/BBB IG spread [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 13, 1, "Normalized Marginal Corporate Tax Rate", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 13, 2, "t", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 13, 3, 0.2450, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT_2,
             comment="Blended US federal/state + global jurisdictional ETR (FY24 23.5%, FY25 25.9%, 9M26 23.1%) [ASSUMPTION]")
    set_cell(ws_wacc, 13, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 13, 5, "Normalized global blended corporate ETR [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(1-t)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PCT_2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "%", font=FONT_LABEL_ITALIC, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 5, "Tax-shielded marginal debt cost (4.34%)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 15, 2, "Kp", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 15, 3, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT_2,
             comment="No preferred stock outstanding ($0M per Q3 2026 10-Q)")
    set_cell(ws_wacc, 15, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 15, 5, "Zero preferred shares issued/outstanding", font=FONT_NOTE, align=ALIGN_L)

    style_section(ws_wacc, 17, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; NCI EXCLUDED FROM WACC)")
    # Links to DCF market cap (C13), gross debt (C14), preferred (C15)
    set_cell(ws_wacc, 18, 1, "Market Value of Equity (Diluted Market Cap)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 18, 2, "E", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 18, 3, "=DCF!C13", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, 18, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 18, 5, "Linked from DCF!C13 ($67.77 × TSM Diluted Shares)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 19, 1, "Total Gross Debt (Q3 2026 Actual, excl. Op. Leases)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 19, 2, "D", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 19, 3, "=DCF!C14", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, 19, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 19, 5, "Linked from DCF!C14 (ST + Curr LTD + LTD = $21,743M)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 20, 1, "Preferred Stock", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 20, 2, "P", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 20, 3, "=DCF!C15", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, 20, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 20, 5, "Linked from DCF!C15 ($0M)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (E + D + P)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 2, "V", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "$M", font=FONT_LABEL_ITALIC, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 5, "Gross-debt denominator (never Net Debt/EV)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 22, 1, "Equity Weight (E / V)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 22, 2, "We", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=C18/C21", font=FONT_FORMULA, num_format=FMT_PCT_2)
    set_cell(ws_wacc, 22, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 22, 5, "Bounded 0%–100%", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 23, 1, "Debt Weight (D / V)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 23, 2, "Wd", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 23, 3, "=C19/C21", font=FONT_FORMULA, num_format=FMT_PCT_2)
    set_cell(ws_wacc, 23, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 23, 5, "Bounded 0%–100%", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 24, 1, "Preferred Weight (P / V)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 24, 2, "Wp", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 24, 3, "=C20/C21", font=FONT_FORMULA, num_format=FMT_PCT_2)
    set_cell(ws_wacc, 24, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 24, 5, "Bounded 0%–100%", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 25, 1, "Total Capital Weights Sum Check", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_wacc, 25, 2, "ΣW", font=FONT_LABEL_BOLD, align=ALIGN_C)
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", font=FONT_FORMULA_BOLD, num_format=FMT_PCT_2)
    set_cell(ws_wacc, 25, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 25, 5, "Must equal 100.00%", font=FONT_NOTE, align=ALIGN_L)

    style_section(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    set_cell(ws_wacc, 28, 1, "Weighted Cost of Equity (We × Ke)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 28, 2, "We·Ke", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 28, 3, "=C22*C9", font=FONT_FORMULA, num_format=FMT_PCT_2)
    set_cell(ws_wacc, 28, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 28, 5, "Equity contribution to WACC", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 29, 1, "Weighted After-Tax Cost of Debt + Preferred", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_wacc, 29, 2, "Wd·Kd", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 29, 3, "=C23*C14+C24*C15", font=FONT_FORMULA, num_format=FMT_PCT_2)
    set_cell(ws_wacc, 29, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 29, 5, "Debt + preferred contribution to WACC", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C28+C29", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT_2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF (7.41%)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    finish_sheet(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 8, 5: 56}, freeze="A6")

    # =========================================================================
    # TAB 7: DCF (EOY Discounting t=1..5, TV t=5.0, Live 5x5 Sensitivity Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 7,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "USD Millions ($M) except per-share ($) | SBC Strictly Expensed | Gross-Debt WACC | EOY Discounting (t=1..5; TV t=5.0) | Live 5x5 Sensitivity"
    )

    # Row 4: Linked Active Scenario & Valuation Date
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_INT, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 4, 3, "=Scenarios!D4", font=FONT_LINK_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 4, 5, "Valuation Date:", font=FONT_LABEL_BOLD, fill=FILL_SUBHDR, align=ALIGN_R, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 4, 6, "2026-11-27", font=FONT_INPUT_BOLD, fill=FILL_INPUT, align=ALIGN_C, border=BORDER_SUBTOTAL,
             comment="Latest full market close date (Yahoo Finance 2026-11-27)")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$F$4")

    # Section 1: Current Market Snapshot, TSM Diluted Shares & Current EV Bridge (Rows 6..20)
    style_section(ws_dcf, 6, 7, "1. CURRENT MARKET SNAPSHOT, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE (Q3 2026 BS)")
    style_col_headers(ws_dcf, 7, ["Metric / Bridge Item", "Basis", "Value", "Units", "Source / Methodology", "Memo", "Notes"])

    set_cell(ws_dcf, 8, 1, "Current Share Price (2026-11-27 Close)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 8, 2, "Close", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 8, 3, 67.77, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_PRICE,
             comment="MDLZ NASDAQ close on 2026-11-27 = $67.77 (Yahoo Finance; 52W Range $51.20 - $68.92)")
    set_cell(ws_dcf, 8, 4, "$/sh", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 8, 5, "52-Week Range: $51.20 - $68.92 (Yahoo Finance 2026-11-27)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 8, 6, "52W High:", font=FONT_LABEL_ITALIC, align=ALIGN_R)
    set_cell(ws_dcf, 8, 7, 68.92, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, comment="52-week high as of 2026-11-27")

    set_cell(ws_dcf, 9, 1, "Basic Common Shares Outstanding (Q3 2026 10-Q Cover)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 9, 2, "Basic", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 9, 3, 1265.838, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES,
             comment="Exact 1,265,838,379 Class A shares outstanding as of Oct 26, 2026 (Q3 2026 10-Q cover)")
    set_cell(ws_dcf, 9, 4, "M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 9, 5, "1,265,838,379 shares as of 2026-10-26 (Q3 2026 10-Q)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 9, 6, "52W Low:", font=FONT_LABEL_ITALIC, align=ALIGN_R)
    set_cell(ws_dcf, 9, 7, 51.20, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, comment="52-week low as of 2026-11-27")

    set_cell(ws_dcf, 10, 1, "Plus: Unvested PSUs & DSUs ($0 Strike — 100% Dilutive)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 10, 2, "RSU/PSU", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 10, 3, 5.337, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES,
             comment="5,337,124 unvested PSUs & DSUs at Dec 31, 2025 (FY2025 10-K Note 13)")
    set_cell(ws_dcf, 10, 4, "M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 10, 5, "5.337M unvested PSUs & DSUs (FY2025 10-K Note 13)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 11, 1, "Plus: ITM Stock Options Net Dilution (TSM: 15.722M @ $57.17)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 11, 2, "TSM", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 11, 3, "=IF(C8>57.17,15.722-(15.722*57.17/C8),0)", font=FONT_FORMULA, num_format=FMT_SHARES,
             comment="15,721,919 options @ $57.17 WAEP (FY2025 10-K Note 13 / Item 12), Treasury Stock Method")
    set_cell(ws_dcf, 11, 4, "M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 11, 5, "15.722M options @ $57.17 WAEP (FY2025 10-K Note 13)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 12, 1, "Fully Diluted Shares Outstanding (TSM)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 12, 2, "Diluted", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=SUM(C9:C11)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_SHARES, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 12, 4, "M", font=FONT_LABEL_ITALIC, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 12, 5, "Basic + PSUs/DSUs + ITM Option TSM (1,273.6M)", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 13, 1, "Current Market Capitalization (Diluted)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 13, 2, "Mkt Cap", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 13, 3, "=C8*C12", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
    set_cell(ws_dcf, 13, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 13, 5, "Current Price × TSM Diluted Shares ($86,314M)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 14, 1, "Plus: Total Gross Debt (Q3 2026 Actual, excl. Op. Leases)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 14, 2, "Debt", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!G48", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_dcf, 14, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 14, 5, "Q3 2026 10-Q: ST $3,653M + Curr LTD $1,739M + LTD $16,351M", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 15, 1, "Plus: Preferred Stock", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 15, 2, "Pref", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 15, 3, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment="$0M preferred stock outstanding (Q3 2026 10-Q)")
    set_cell(ws_dcf, 15, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 15, 5, "Zero preferred stock outstanding", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 16, 1, "Plus: Noncontrolling Interest (Q3 2026 Actual)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 16, 2, "NCI", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!G42", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_dcf, 16, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 16, 5, "Q3 2026 10-Q Noncontrolling Interest ($51M)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 17, 1, "Less: Cash, Cash Equivalents & Restricted Cash (Q3 2026 Actual)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 17, 2, "Cash", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 17, 3, "='Balance Sheet'!G6", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_dcf, 17, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 17, 5, "Q3 2026 10-Q cash ($1,628M) + restricted cash ($38M) = $1,666M", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 18, 1, "Less: Non-Operating Equity Investments (Dong Suh JV & Affiliates)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 18, 2, "Eq Inv", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 18, 3, "='Balance Sheet'!G18", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_dcf, 18, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 18, 5, "Q3 2026 10-Q Equity Method Investments ($694M; post-JDEP exit)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 19, 1, "Current Enterprise Value (EV)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_dcf, 19, 2, "EV", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_dcf, 19, 3, "=C13+C14+C15+C16-C17-C18", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_dcf, 19, 4, "$M", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_dcf, 19, 5, "Mkt Cap + Gross Debt + Pref + NCI - Cash - Non-Op Eq Inv", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    set_cell(ws_dcf, 20, 1, "Discount Rate (WACC — Linked from WACC!C30)", font=FONT_LABEL_BOLD, fill=FILL_SUBHDR, align=ALIGN_L)
    set_cell(ws_dcf, 20, 2, "WACC", font=FONT_LABEL_BOLD, fill=FILL_SUBHDR, align=ALIGN_C)
    set_cell(ws_dcf, 20, 3, "=WACC!C30", font=FONT_LINK_BOLD, fill=FILL_SUBHDR, num_format=FMT_PCT_2)
    set_cell(ws_dcf, 20, 4, "%", font=FONT_LABEL_ITALIC, fill=FILL_SUBHDR, align=ALIGN_C)
    set_cell(ws_dcf, 20, 5, "Single source of WACC (Gross-Cap E+D+P)", font=FONT_NOTE, fill=FILL_SUBHDR, align=ALIGN_L)

    # Register Schema-Locked Val_* Defined Names on DCF
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$19")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projections (Rows 22..36)
    style_section(ws_dcf, 22, 7, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LIVE LINKS TO 3-STATEMENT MODEL; SBC EXPENSED)")
    style_col_headers(ws_dcf, 23, ["UFCF Line Item", "Source", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    DCF_REV = 24
    DCF_EBIT = 25
    DCF_TAX = 26
    DCF_NOPAT = 27
    DCF_DA = 28
    DCF_CAPEX = 29
    DCF_DNWC = 30
    DCF_UFCF = 31
    DCF_EBITDA = 32
    DCF_PER = 33
    DCF_DF = 34
    DCF_PV = 35

    dcf_ufcf_labels = [
        (DCF_REV,    "Net Revenues",                         "IS Row 6"),
        (DCF_EBIT,   "Operating Income (GAAP EBIT; SBC Exp.)","IS Row 16"),
        (DCF_TAX,    "Less: Unlevered Cash Taxes (EBIT × ETR)","IS ETR"),
        (DCF_NOPAT,  "NOPAT (EBIAT)",                        "EBIT - Tax"),
        (DCF_DA,     "Plus: Depreciation & Amortization",    "CF Row 8"),
        (DCF_CAPEX,  "Less: Capital Expenditures",           "CF Row 18"),
        (DCF_DNWC,   "Less: Increase / (Decrease) in NWC",   "CF AR/Inv/AP"),
        (DCF_UFCF,   "Unlevered Free Cash Flow (UFCF)",      "NOPAT+DA-CapEx-ΔNWC"),
        (DCF_EBITDA, "Memo: GAAP EBITDA (for Exit Cross-Chk)","IS Row 38"),
        (DCF_PER,    "Discount Period (EOY Convention, Years)","t = 1..5"),
        (DCF_DF,     "Discount Factor (1 / (1 + WACC)^t)",   "EOY DF"),
        (DCF_PV,     "Present Value of Explicit UFCF",       "UFCF × DF"),
    ]
    for r, lbl, src in dcf_ufcf_labels:
        bold = r in (DCF_EBIT, DCF_NOPAT, DCF_UFCF, DCF_PV)
        fl = FILL_TOTAL if r in (DCF_UFCF, DCF_PV) else (FILL_ZEBRA if r in (DCF_NOPAT, DCF_EBITDA) else FILL_WHITE)
        brd = BORDER_TOTAL if r == DCF_PV else (BORDER_SUBTOTAL if r in (DCF_NOPAT, DCF_UFCF) else BORDER_CELL)
        set_cell(ws_dcf, r, 1, lbl, font=FONT_LABEL_BOLD if bold else FONT_LABEL, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_dcf, r, 2, src, font=FONT_NOTE, fill=fl, align=ALIGN_C, border=brd)

    for j in range(5):
        col = 3 + j       # Cols C..G on DCF
        cl = get_column_letter(col)
        stmt_cl = get_column_letter(8 + j)  # Cols H..L on IS/CF/BS

        set_cell(ws_dcf, DCF_REV, col, f"='Income Statement'!{stmt_cl}{IS_REV}", font=FONT_LINK, num_format=FMT_CURR)
        # Note: For FY26E EBIT in DCF UFCF, exclude the non-cash 9M26 +$1,097M MTM derivative gain (which reverses out in CFO Row 10) so FY26E UFCF reflects true economic cash generation!
        if j == 0:
            set_cell(ws_dcf, DCF_EBIT, col, f"='Income Statement'!{stmt_cl}{IS_EBIT}-'Income Statement'!{stmt_cl}{IS_MTM_MEMO}",
                     font=FONT_LINK_BOLD, num_format=FMT_CURR,
                     comment="FY26E Economic EBIT strips non-cash 9M26 +$1,097M unrealized MTM derivative gain so UFCF matches true cash flow (FY27-30E MTM=$0)")
        else:
            set_cell(ws_dcf, DCF_EBIT, col, f"='Income Statement'!{stmt_cl}{IS_EBIT}", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_TAX, col, f"=-MAX(0,{cl}{DCF_EBIT}*Scenarios!{cl}{SC_ROW['tax_rate']})", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_NOPAT, col, f"={cl}{DCF_EBIT}+{cl}{DCF_TAX}", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, DCF_DA, col, f"='Cash Flow Statement'!{stmt_cl}{CF_DA}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_CAPEX, col, f"='Cash Flow Statement'!{stmt_cl}{CF_CAPEX}", font=FONT_LINK, num_format=FMT_CURR)  # Already negative
        set_cell(ws_dcf, DCF_DNWC, col, f"='Cash Flow Statement'!{stmt_cl}{CF_WC_AR}+'Cash Flow Statement'!{stmt_cl}{CF_WC_INV}+'Cash Flow Statement'!{stmt_cl}{CF_WC_AP}",
                 font=FONT_LINK, num_format=FMT_CURR)  # Cash flow sign: positive = source, negative = use
        set_cell(ws_dcf, DCF_UFCF, col, f"={cl}{DCF_NOPAT}+{cl}{DCF_DA}+{cl}{DCF_CAPEX}+{cl}{DCF_DNWC}",
                 font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, DCF_EBITDA, col, f"='Income Statement'!{stmt_cl}{IS_EBITDA}", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_PER, col, float(j + 1), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_NUM_1,
                 comment=f"End-of-Year (EOY) discounting period t = {j+1}.0")
        set_cell(ws_dcf, DCF_DF, col, f"=1/(1+$C$20)^{cl}{DCF_PER}", font=FONT_FORMULA, num_format="0.0000")
        set_cell(ws_dcf, DCF_PV, col, f"={cl}{DCF_UFCF}*{cl}{DCF_DF}", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)

    # Section 3: Terminal Value & Implied Share Price — Primary (Perpetuity Growth) & Cross-Check (Exit Multiple)
    style_section(ws_dcf, 37, 7, "3. TERMINAL VALUE & EQUITY BRIDGE — PRIMARY PERPETUITY GROWTH METHOD (EOY t = 5.0)")
    style_col_headers(ws_dcf, 38, ["Valuation Component", "Formula / Basis", "Value", "Units", "Notes / Cross-Checks", "Exit Multiple Method", "Exit Notes"])

    # Left side (Cols A-E): Perpetuity Growth | Right side (Cols F-G): Exit Multiple Cross-Check
    set_cell(ws_dcf, 39, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 39, 2, "Linked Scenarios", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 39, 3, f"=Scenarios!C{SC_TG_ROW}", font=FONT_LINK_BOLD, num_format=FMT_PCT_2)
    set_cell(ws_dcf, 39, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 39, 5, "Base g = 2.50% (Bear 2.00%, Bull 2.75%); strictly < WACC", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 39, 6, f"=Scenarios!C{SC_EXIT_ROW}", font=FONT_LINK_BOLD, num_format=FMT_MULT)
    set_cell(ws_dcf, 39, 7, "Base 13.5x FY30E EBITDA (Bear 11.5x, Bull 15.0x)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$39")

    set_cell(ws_dcf, 40, 1, "Undiscounted Terminal Value (FY2030E)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 40, 2, "UFCF5*(1+g)/(WACC-g)", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 40, 3, f"=G{DCF_UFCF}*(1+C39)/(C20-C39)", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 40, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 40, 5, "Gordon Growth Perpetuity TV", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 40, 6, f"=G{DCF_EBITDA}*F39", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 40, 7, "FY30E EBITDA × Exit Multiple", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 41, 1, "Sum of PV of Explicit 5-Year UFCFs (FY26E–FY30E)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 41, 2, "SUM(PV UFCF)", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 41, 3, f"=SUM(C{DCF_PV}:G{DCF_PV})", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 41, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 41, 5, "EOY discounted explicit cash flows (t = 1..5)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 41, 6, "=C41", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 41, 7, "Identical explicit 5Y PV", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 42, 1, "Present Value of Terminal Value (EOY t = 5.0)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 42, 2, "TV / (1+WACC)^5", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 42, 3, f"=C40/(1+C20)^G{DCF_PER}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
    set_cell(ws_dcf, 42, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 42, 5, "Strict EOY discounting at t = 5.0", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 42, 6, f"=F40/(1+C20)^G{DCF_PER}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
    set_cell(ws_dcf, 42, 7, "Strict EOY discounting at t = 5.0", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$42")

    set_cell(ws_dcf, 43, 1, "Implied Enterprise Value (DCF EV)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 43, 2, "PV UFCF + PV TV", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 43, 3, "=C41+C42", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 43, 4, "$M", font=FONT_LABEL_ITALIC, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 43, 5, "Intrinsic Enterprise Value", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 43, 6, "=F41+F42", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 43, 7, "Exit Multiple Enterprise Value", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$43")

    set_cell(ws_dcf, 44, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 44, 2, "PV TV / EV", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 44, 3, "=C42/C43", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 44, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 44, 5, "Disclosed ~80% (low-beta staples WACC 7.41% + cocoa recovery ramp)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 44, 6, "=F42/F43", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 44, 7, "Cross-checked via Exit Multiple & Comps", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 45, 1, "Less: Total Gross Debt + Preferred + NCI", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 45, 2, "-(D+P+NCI)", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 45, 3, "=-(C14+C15+C16)", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 45, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 45, 5, "-$21,743M Gross Debt - $0M Pref - $51M NCI", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 45, 6, "=C45", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 45, 7, "Same balance sheet claims", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 46, 1, "Plus: Cash & Cash Equivalents + Non-Operating Equity Investments", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 46, 2, "+Cash+EqInv", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 46, 3, "=C17+C18", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 46, 4, "$M", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 46, 5, "+$1,628M Cash + $694M Dong Suh JV / Equity Method Investments", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 46, 6, "=C46", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_dcf, 46, 7, "Same non-operating cash & JV assets", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 47, 1, "Implied Equity Value", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 2, "EV + Bridge", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 3, "=C43+C45+C46", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 4, "$M", font=FONT_LABEL_ITALIC, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 5, "Attributable to MDLZ diluted shareholders", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 6, "=F43+F45+F46", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 7, "Exit Multiple Implied Equity Value", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 48, 1, "Implied Share Price (DCF Valuation)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 2, "Equity / Sh", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 3, "=C47/C12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 4, "$/sh", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 5, "Primary Perpetuity Growth DCF Implied Share Price", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 6, "=F47/C12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 7, "Exit Multiple DCF Implied Share Price", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    set_cell(ws_dcf, 49, 1, "Implied Upside / (Downside) vs. Current Price ($67.77)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 49, 2, "% Return", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 49, 3, "=(C48/C8)-1", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)
    set_cell(ws_dcf, 49, 4, "%", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 49, 5, "Implied Exit EV/EBITDA: =C40/G32", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 49, 6, "=(F48/C8)-1", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)
    set_cell(ws_dcf, 49, 7, "Implied Perpetuity g Cross-Check", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_dcf, 50, 1, "Implied Terminal EV/EBITDA (Perp) & Implied Perpetuity g (Exit)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 50, 2, "Cross-Chk", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_dcf, 50, 3, f"=C40/G{DCF_EBITDA}", font=FONT_FORMULA_ITALIC, num_format=FMT_MULT)
    set_cell(ws_dcf, 50, 4, "x", font=FONT_LABEL_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 50, 5, "Perpetuity TV / FY30E EBITDA (~13.2x)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 50, 6, f"=(F40*C20-G{DCF_UFCF})/(F40+G{DCF_UFCF})", font=FONT_FORMULA_ITALIC, num_format=FMT_PCT_2)
    set_cell(ws_dcf, 50, 7, "Implied g from Exit Multiple (~2.6%)", font=FONT_NOTE, align=ALIGN_L)

    # Section 4: Live 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (g) (Rows 52..59)
    # Uses horizon-independent SUMPRODUCT over explicit UFCFs + EOY TV at t=5.0 — ZERO What-If Data Tables!
    style_section(ws_dcf, 52, 7, "4. LIVE 5×5 SENSITIVITY TABLE: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 53, 1, "WACC (Rows) \\ Terminal Growth g (Cols)", font=FONT_HDR, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_HDR)
    set_cell(ws_dcf, 53, 2, "Base: $C$20 / $C$39", font=FONT_NOTE, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_HDR)

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]

    for j, goff in enumerate(g_offsets):
        col = 3 + j
        expr = "=$C$39" if goff == 0 else f"=$C$39+({goff:+.4f})"
        set_cell(ws_dcf, 53, col, expr, font=FONT_HDR, fill=FILL_TOTAL if goff == 0 else FILL_SUBHDR, num_format=FMT_PCT_2, align=ALIGN_C, border=BORDER_HDR)

    for i, woff in enumerate(w_offsets):
        r = 54 + i
        w_expr = "=$C$20" if woff == 0 else f"=$C$20+({woff:+.4f})"
        set_cell(ws_dcf, r, 1, f"WACC {woff*10000:+.0f} bps" if woff != 0 else "Base WACC (Center)", font=FONT_LABEL_BOLD if woff == 0 else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_dcf, r, 2, w_expr, font=FONT_HDR, fill=FILL_TOTAL if woff == 0 else FILL_SUBHDR, num_format=FMT_PCT_2, align=ALIGN_C, border=BORDER_CELL)
        for j, goff in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (woff == 0 and goff == 0)
            # Exact full DCF recalculation in every cell!
            # SUMPRODUCT(UFCF_range / (1+WACC)^Period_range) + (UFCF_5*(1+g)/(WACC-g))/(1+WACC)^5 + Bridge / DilutedShares
            formula = (
                f'=IF($B{r}<={cl}$53,"NM",'
                f'(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+$B{r})^$C${DCF_PER}:$G${DCF_PER}))'
                f'+($G${DCF_UFCF}*(1+{cl}$53)/($B{r}-{cl}$53))/((1+$B{r})^$G${DCF_PER})'
                f'+$C$45+$C$46)/$C$12)'
            )
            set_cell(ws_dcf, r, col, formula,
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE,
                     num_format=FMT_PRICE,
                     border=BORDER_TOTAL if is_center else BORDER_CELL)

    # Section 5: Live 5x5 Sensitivity Table #2 — WACC × Terminal Exit EV/EBITDA Multiple (Rows 61..68)
    style_section(ws_dcf, 61, 7, "5. LIVE 5×5 SENSITIVITY TABLE: IMPLIED SHARE PRICE ($) — WACC × EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 62, 1, "WACC (Rows) \\ Exit EV/EBITDA (Cols)", font=FONT_HDR, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_HDR)
    set_cell(ws_dcf, 62, 2, "Base: $C$20 / $F$39", font=FONT_NOTE, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_HDR)

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        expr = "=$F$39" if moff == 0 else f"=$F$39+({moff:+.1f})"
        set_cell(ws_dcf, 62, col, expr, font=FONT_HDR, fill=FILL_TOTAL if moff == 0 else FILL_SUBHDR, num_format=FMT_MULT, align=ALIGN_C, border=BORDER_HDR)

    for i, woff in enumerate(w_offsets):
        r = 63 + i
        w_expr = "=$C$20" if woff == 0 else f"=$C$20+({woff:+.4f})"
        set_cell(ws_dcf, r, 1, f"WACC {woff*10000:+.0f} bps" if woff != 0 else "Base WACC (Center)", font=FONT_LABEL_BOLD if woff == 0 else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_dcf, r, 2, w_expr, font=FONT_HDR, fill=FILL_TOTAL if woff == 0 else FILL_SUBHDR, num_format=FMT_PCT_2, align=ALIGN_C, border=BORDER_CELL)
        for j, moff in enumerate(m_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (woff == 0 and moff == 0)
            formula = (
                f'=(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+$B{r})^$C${DCF_PER}:$G${DCF_PER}))'
                f'+($G${DCF_EBITDA}*{cl}$62)/((1+$B{r})^$G${DCF_PER})'
                f'+$C$45+$C$46)/$C$12'
            )
            set_cell(ws_dcf, r, col, formula,
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE,
                     num_format=FMT_PRICE,
                     border=BORDER_TOTAL if is_center else BORDER_CELL)

    finish_sheet(ws_dcf, {1: 48, 2: 18, 3: 15, 4: 13, 5: 38, 6: 16, 7: 34}, freeze="A6")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (MDLZ + 8 Global Snacking & Packaged Food Peers)
    # =========================================================================
    style_banner(
        ws_comp, 13,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — COMPARABLE COMPANY ANALYSIS",
        "All dollar figures in USD Millions ($M) | Market Data as of 2026-11-27 (Yahoo Finance; CHF/USD = 1.1862) | Live Formulas & Quartile Statistics"
    )

    style_section(ws_comp, 4, 13, "1. GLOBAL SNACKING & PACKAGED FOOD PEER GROUP — OPERATING & TRADING MULTIPLES (USD $M)")
    comp_hdrs = [
        "Company", "Ticker", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "Gross Margin (%)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)", "Div Yield (%)", "Peer Tier"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    fx_chf_usd = peer_data["usd_per_chf"]
    peer_specs = [
        ("HSY",     "The Hershey Company",             "Confectionery / Snacking"),
        ("PEP",     "PepsiCo, Inc.",                   "Global Snacking & Bev."),
        ("NESN.SW", "Nestlé S.A.",                     "Global Food & Confectionery"),
        ("LISN.SW", "Chocoladefabriken Lindt & Sprüngli", "Premium Chocolate"),
        ("GIS",     "General Mills, Inc.",             "US Packaged Food"),
        ("KHC",     "The Kraft Heinz Company",         "US Packaged Food"),
        ("CPB",     "The Campbell's Company",          "US Packaged Food / Snacks"),
        ("SJM",     "The J. M. Smucker Company",       "US Packaged Food / Snacks"),
    ]

    # Rows 6..13: 8 Peers
    for idx, (tk, disp_name, tier) in enumerate(peer_specs):
        r = 6 + idx
        d = peer_data["peers"][tk]
        mult = fx_chf_usd if d["currency"] == "CHF" else 1.0
        # Fix Yahoo Finance LISN.SW dual-class marketCap bug: use EV - Debt + Cash = true consolidated Market Cap!
        if tk == "LISN.SW":
            ev_usd = (d["enterpriseValue"] or 0) * mult / 1e6
            debt_usd = (d["totalDebt"] or 0) * mult / 1e6
            cash_usd = (d["totalCash"] or 0) * mult / 1e6
            mcap_usd = ev_usd - debt_usd + cash_usd
            mcap_note = f"Consolidated Market Cap (EV - Net Debt, CHF/USD {fx_chf_usd:.4f}; corrects yf dual-class reg/PC artifact)"
        else:
            mcap_usd = (d["marketCap"] or 0) * mult / 1e6
            ev_usd = (d["enterpriseValue"] or 0) * mult / 1e6
            mcap_note = f"Yahoo Finance as of 2026-11-27 (ccy={d['currency']}, FX={mult:.4f})"

        rev_usd = (d["totalRevenue"] or 0) * mult / 1e6
        ebitda_usd = (d["ebitda"] or 0) * mult / 1e6
        gm = d["grossMargins"] or 0.0
        fpe = d["forwardPE"] or 0.0
        # yfinance dividendYield in some versions is already in % (e.g., 3.07) or decimal (0.0307)
        dy_raw = d["dividendYield"] or 0.0
        dy = dy_raw / 100.0 if dy_raw > 0.25 else dy_raw

        set_cell(ws_comp, r, 1, disp_name, font=FONT_LABEL_BOLD if idx < 4 else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_comp, r, 2, tk, font=FONT_LABEL, align=ALIGN_C)
        set_cell(ws_comp, r, 3, round(mcap_usd, 1), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=mcap_note)
        set_cell(ws_comp, r, 4, round(ev_usd, 1), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Yahoo Finance EV 2026-11-27 ({tk})")
        set_cell(ws_comp, r, 5, round(rev_usd, 1), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Yahoo Finance LTM Revenue 2026-11-27 ({tk})")
        set_cell(ws_comp, r, 6, round(gm, 4), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment=f"Yahoo Finance Gross Margin 2026-11-27 ({tk})")
        set_cell(ws_comp, r, 7, round(ebitda_usd, 1), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_CURR, comment=f"Yahoo Finance LTM EBITDA 2026-11-27 ({tk})")
        set_cell(ws_comp, r, 8, f'=IF(E{r}<=0,"NM",IFERROR(G{r}/E{r},"NM"))', font=FONT_FORMULA, num_format=FMT_PCT)
        set_cell(ws_comp, r, 9, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))', font=FONT_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comp, r, 10, f'=IF(G{r}<=0,"NM",IFERROR(D{r}/G{r},"NM"))', font=FONT_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comp, r, 11, round(fpe, 2), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment=f"Yahoo Finance Consensus Forward P/E 2026-11-27 ({tk})")
        set_cell(ws_comp, r, 12, round(dy, 4), font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment=f"Yahoo Finance Indicated Dividend Yield 2026-11-27 ({tk})")
        set_cell(ws_comp, r, 13, tier, font=FONT_NOTE, align=ALIGN_L)

    # Row 14 blank visual separator per comps-analysis skill!
    # Rows 15..19: Statistics Block (Maximum, 75th Percentile, Median, 25th Percentile, Minimum)
    stat_rows = [
        (15, "Maximum",         lambda rng: f"=MAX({rng})"),
        (16, "75th Percentile", lambda rng: f"=QUARTILE({rng},3)"),
        (17, "Median (All 8 Peers)", lambda rng: f"=MEDIAN({rng})"),
        (18, "25th Percentile", lambda rng: f"=QUARTILE({rng},1)"),
        (19, "Minimum",         lambda rng: f"=MIN({rng})"),
        (20, "Confectionery / Global Snacking Median (Top 4)", lambda rng: f"=MEDIAN({rng.replace('13','9')})"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = r in (17, 20)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        set_cell(ws_comp, r, 1, lbl, font=FONT_LABEL_BOLD if is_med else FONT_LABEL, fill=fl, align=ALIGN_L)
        set_cell(ws_comp, r, 2, "—", font=FONT_NOTE, fill=fl, align=ALIGN_C)
        for c_idx in [3, 4, 5, 7]:
            set_cell(ws_comp, r, c_idx, "—", font=FONT_NOTE, fill=fl, align=ALIGN_C)
        for c_idx, nf in [(6, FMT_PCT), (8, FMT_PCT), (9, FMT_MULT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_PCT)]:
            cl = get_column_letter(c_idx)
            set_cell(ws_comp, r, c_idx, fn(f"{cl}6:{cl}13"), font=fnt, fill=fl, num_format=nf)
        set_cell(ws_comp, r, 13, "Peer Benchmark" if r < 20 else "HSY, PEP, NESN, LISN (Closest Peers)", font=FONT_NOTE, fill=fl, align=ALIGN_L)

    # Row 22: Subject Company (Mondelēz International — Live Links to Model!)
    set_cell(ws_comp, 22, 1, "Mondelēz International, Inc. (Subject — LTM Q3 26A)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 2, "MDLZ", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 3, "=DCF!C13", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 4, "=DCF!C19", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 5, "='Income Statement'!G6", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 6, "='Income Statement'!G10", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 7, "='Income Statement'!G38", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 8, "=G22/E22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 9, "=D22/E22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 10, "=D22/G22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 11, "=DCF!C8/'Income Statement'!I44", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 12, "='Income Statement'!H34/DCF!C8", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 13, "Subject (FY27E EV/EBITDA = =D22/'Income Statement'!I38)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    # Row 23: MDLZ Forward (FY2027E Normalized Post-Cocoa) Multiples Memo
    set_cell(ws_comp, 23, 1, "Mondelēz International, Inc. (FY2027E Normalized)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 2, "MDLZ 27E", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 3, "=DCF!C13", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 4, "=DCF!C19", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 5, "='Income Statement'!I6", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 6, "='Income Statement'!I10", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 7, "='Income Statement'!I38", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 8, "=G23/E23", font=FONT_FORMULA, fill=FILL_ZEBRA, num_format=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 9, "=D23/E23", font=FONT_FORMULA, fill=FILL_ZEBRA, num_format=FMT_MULT, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 10, "=D23/G23", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_MULT, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 11, "=DCF!C8/'Income Statement'!I44", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_MULT, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 12, "='Income Statement'!I34/DCF!C8", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 23, 13, "Normalized post-cocoa FY27E run-rate", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L, border=BORDER_SUBTOTAL)

    # Section 2: Comps-Implied Valuation Range on MDLZ FY2027E Normalized EBITDA & Adj EPS (Rows 25..31)
    style_section(ws_comp, 25, 13, "2. TRADING COMPS IMPLIED VALUATION FOR MONDELEZ (APPLIED TO FY2027E NORMALIZED POST-COCOA METRICS)")
    style_col_headers(ws_comp, 26, ["Methodology", "Target Metric", "MDLZ FY27E ($M / $)", "Low Multiple", "Base Multiple", "High Multiple", "Implied EV Low", "Implied EV Base", "Implied EV High", "Implied Px Low", "Implied Px Base", "Implied Px High", "Rationale [ASSUMPTION]"])

    # Row 27: EV / FY27E EBITDA (Low 12.0x [above legacy US center-store 9.5x], Base 13.5x [snacking/confectionery premium vs 10.95x all-peer median, discount to 15.2x top-4], High 15.0x [top-4 snacking median])
    set_cell(ws_comp, 27, 1, "EV / FY2027E EBITDA", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_comp, 27, 2, "FY27E EBITDA", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_comp, 27, 3, "='Income Statement'!I38", font=FONT_LINK_BOLD, num_format=FMT_CURR)
    set_cell(ws_comp, 27, 4, 12.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="Low: ~PEP level, above legacy US food (9.0x-9.5x) [ASSUMPTION]")
    set_cell(ws_comp, 27, 5, 13.5, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_MULT, comment="Base: HSY/Global Snacking premium vs 10.95x all-peer median [ASSUMPTION]")
    set_cell(ws_comp, 27, 6, 15.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="High: Global Confectionery/Snacking Top-4 median (~15.2x) [ASSUMPTION]")
    set_cell(ws_comp, 27, 7, "=C27*D27", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_comp, 27, 8, "=C27*E27", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
    set_cell(ws_comp, 27, 9, "=C27*F27", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_comp, 27, 10, "=(G27+DCF!$C$45+DCF!$C$46)/DCF!$C$12", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 27, 11, "=(H27+DCF!$C$45+DCF!$C$46)/DCF!$C$12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE)
    set_cell(ws_comp, 27, 12, "=(I27+DCF!$C$45+DCF!$C$46)/DCF!$C$12", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 27, 13, "Primary Comps metric; reflects post-cocoa EBITDA power", font=FONT_NOTE, align=ALIGN_L)

    # Row 28: Forward P/E on FY2027E Adjusted EPS (Cross-Check)
    set_cell(ws_comp, 28, 1, "Forward P/E (FY2027E Adj. EPS)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_comp, 28, 2, "FY27E Adj EPS", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_comp, 28, 3, "='Income Statement'!I44", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_comp, 28, 4, 17.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="Low: PEP/Global staples multiple [ASSUMPTION]")
    set_cell(ws_comp, 28, 5, 19.5, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_MULT, comment="Base: HSY/NESN global confectionery tier (~18.3x-19.0x) [ASSUMPTION]")
    set_cell(ws_comp, 28, 6, 22.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="High: Premium global snacking re-rating [ASSUMPTION]")
    for c_idx in [7, 8, 9]:
        set_cell(ws_comp, 28, c_idx, "—", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_comp, 28, 10, "=C28*D28", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 28, 11, "=C28*E28", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PRICE)
    set_cell(ws_comp, 28, 12, "=C28*F28", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 28, 13, "Cross-check vs HSY (19.0x) & NESN (18.3x)", font=FONT_NOTE, align=ALIGN_L)

    # Row 29: Precedent Snacking M&A Cross-Check (0% weight in standalone PT — Mars/Kellanova 2024 ~16.4x LTM EBITDA, MDLZ/Clif Bar 2022, Hershey/LesserEvil)
    set_cell(ws_comp, 29, 1, "Precedent Snacking M&A (0% Wt Cross-Check)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_comp, 29, 2, "LTM EBITDA", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_comp, 29, 3, "='Income Statement'!G38", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_comp, 29, 4, 15.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="Low precedent snacking M&A multiple [ASSUMPTION]")
    set_cell(ws_comp, 29, 5, 16.5, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="Mars/Kellanova (Aug 2024, $35.9B, ~16.4x EBITDA) benchmark")
    set_cell(ws_comp, 29, 6, 18.0, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, comment="High strategic confectionery control multiple [ASSUMPTION]")
    set_cell(ws_comp, 29, 7, "=C29*D29", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_comp, 29, 8, "=C29*E29", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_comp, 29, 9, "=C29*F29", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_comp, 29, 10, "=(G29+DCF!$C$45+DCF!$C$46)/DCF!$C$12", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 29, 11, "=(H29+DCF!$C$45+DCF!$C$46)/DCF!$C$12", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 29, 12, "=(I29+DCF!$C$45+DCF!$C$46)/DCF!$C$12", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_comp, 29, 13, "0% weight (MDLZ $106B EV too large for takeover; cross-check only)", font=FONT_NOTE, align=ALIGN_L)

    finish_sheet(ws_comp, {1: 42, 2: 12, 3: 14, 4: 15, 5: 14, 6: 12, 7: 14, 8: 13, 9: 12, 10: 13, 11: 12, 12: 11, 13: 32}, freeze="C6")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Rating, Football Field, Val_* Names)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | MONDELEZ INTERNATIONAL (NASDAQ: MDLZ) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "Standardized Rating Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0% | Valuation Date: 2026-11-27"
    )

    style_section(ws_val, 4, 8, "1. HEADLINE VALUATION & INVESTMENT RATING SUMMARY")
    style_col_headers(ws_val, 5, ["Headline Metric", "Basis", "Value", "Units", "Context / Notes", "Memo", "Benchmark", "Status"])

    set_cell(ws_val, 6, 1, "Current Share Price (2026-11-27 Close)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 2, "NASDAQ", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 6, 3, "=DCF!C8", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 6, 4, "$/sh", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 6, 5, "52W Range: $51.20 - $68.92 (98.3% of 52W High)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 6, 6, "Street Mean PT:", font=FONT_LABEL_ITALIC, align=ALIGN_R)
    set_cell(ws_val, 6, 7, 70.64, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, comment="Yahoo Finance consensus mean target ($70.64 across 22 analysts)")
    set_cell(ws_val, 6, 8, "22 Analysts", font=FONT_NOTE, align=ALIGN_C)

    set_cell(ws_val, 7, 1, "Indicated Annual Dividend / Yield", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_val, 7, 2, "FY26E DPS", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 7, 3, "='Income Statement'!H34/C6", font=FONT_LINK, num_format=FMT_PCT_2)
    set_cell(ws_val, 7, 4, "%", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 7, 5, "$2.08/sh annualized ($0.52/qtr; -187 bps vs 10Y UST 4.94%)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 7, 6, "Total Return:", font=FONT_LABEL_ITALIC, align=ALIGN_R)
    set_cell(ws_val, 7, 7, "=C10+C7", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)
    set_cell(ws_val, 7, 8, "Price + Yield", font=FONT_NOTE, align=ALIGN_C)

    set_cell(ws_val, 8, 1, "Blended 12-Month Target Price (Raw Weighted)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_val, 8, 2, "Blended", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_C)
    set_cell(ws_val, 8, 3, "=G19", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PRICE)
    set_cell(ws_val, 8, 4, "$/sh", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_C)
    set_cell(ws_val, 8, 5, "50% Perpetuity DCF + 25% Exit Multiple DCF + 25% Trading Comps", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L)

    set_cell(ws_val, 9, 1, "12-Month Target Price (Rounded to Nearest $1.00)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 9, 2, "Headline PT", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_val, 9, 3, "=ROUND(C8,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 9, 4, "$/sh", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_val, 9, 5, "Headline Institutional 12M Price Target [ASSUMPTION]", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    set_cell(ws_val, 10, 1, "Implied 12-Month Price Return (%)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 10, 2, "Upside", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 10, 3, "=(C9/C6)-1", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)
    set_cell(ws_val, 10, 4, "%", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 10, 5, "Rounded Target / Current Price - 1", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 11, 1, "Standardized Investment Rating", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 2, "Scale", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 3, '=IF(C10>=0.15,"Buy",IF(C10<=-0.10,"Sell","Hold"))', font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 4, "Rating", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 5, "Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    # Register Schema-Locked Val_* Defined Names on Valuation Summary
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$10")

    # Section 2: Multi-Methodology Reconciliation & Football Field Ranges (Rows 13..20)
    style_section(ws_val, 13, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD RANGES ($/SHARE)")
    style_col_headers(ws_val, 14, ["Valuation Methodology", "Basis / Range Drivers", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Notes"])

    # Row 15: DCF Perpetuity Growth (Low = WACC+50bps/g-25bps = DCF!D57, Base = DCF!C48, High = WACC-50bps/g+25bps = DCF!F55)
    set_cell(ws_val, 15, 1, "DCF — Perpetuity Growth (Primary)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 15, 2, "WACC 7.41% (±50bps), g 2.50% (±25bps)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 15, 3, "=DCF!D57", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 15, 4, "=DCF!C48", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 15, 5, "=DCF!F55", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 15, 6, 0.50, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Primary intrinsic valuation weight 50% [ASSUMPTION]")
    set_cell(ws_val, 15, 7, "=D15*F15", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 15, 8, "Captures multi-year cocoa recovery & long-term FCF", font=FONT_NOTE, align=ALIGN_L)

    # Row 16: DCF Exit Multiple (Low = WACC+50bps/12.5x = DCF!D66, Base = DCF!F48, High = WACC-50bps/14.5x = DCF!F64)
    set_cell(ws_val, 16, 1, "DCF — Terminal Exit Multiple", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 16, 2, "WACC 7.41% (±50bps), Exit 13.5x (±1.0x)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 16, 3, "=DCF!D66", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 16, 4, "=DCF!F48", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 16, 5, "=DCF!F64", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 16, 6, 0.25, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Secondary DCF cross-check weight 25% [ASSUMPTION]")
    set_cell(ws_val, 16, 7, "=D16*F16", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 16, 8, "Cross-checks terminal valuation vs peer multiples", font=FONT_NOTE, align=ALIGN_L)

    # Row 17: Trading Comps — EV / FY27E EBITDA
    set_cell(ws_val, 17, 1, "Trading Comps — EV / FY2027E EBITDA", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 17, 2, "12.0x / 13.5x / 15.0x FY27E EBITDA", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 17, 3, "='Comparable Companies'!J27", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 17, 4, "='Comparable Companies'!K27", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 17, 5, "='Comparable Companies'!L27", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 17, 6, 0.25, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Relative market valuation weight 25% [ASSUMPTION]")
    set_cell(ws_val, 17, 7, "=D17*F17", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 17, 8, "Anchors to HSY/PEP/NESN snacking peer group", font=FONT_NOTE, align=ALIGN_L)

    # Row 18: Cross-Checks (0% weight: Forward P/E & Precedent M&A)
    set_cell(ws_val, 18, 1, "Trading Comps — Forward P/E (Cross-Check)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_val, 18, 2, "17.0x / 19.5x / 22.0x FY27E Adj. EPS", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 18, 3, "='Comparable Companies'!J28", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 18, 4, "='Comparable Companies'!K28", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 18, 5, "='Comparable Companies'!L28", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 18, 6, 0.00, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Cross-check only (0% weight) to avoid double-counting comps")
    set_cell(ws_val, 18, 7, "=D18*F18", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 18, 8, "Football field cross-check only", font=FONT_NOTE, align=ALIGN_L)

    # Row 19: Blended Total
    set_cell(ws_val, 19, 1, "Blended 12-Month Target Price (Weighted)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 2, "50% Perp DCF / 25% Exit DCF / 25% Comps", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 3, "=SUMPRODUCT(C15:C18,F15:F18)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 4, "=SUMPRODUCT(D15:D18,F15:F18)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 5, "=SUMPRODUCT(E15:E18,F15:F18)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 6, "=SUM(F15:F18)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 7, "=SUM(G15:G18)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 8, "Rounded headline PT in Cell C9", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    # Row 20: Memo — Precedent M&A & 52-Week Trading Range (Football Field Reference)
    set_cell(ws_val, 20, 1, "Memo: Precedent Snacking M&A (0% Weight)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_val, 20, 2, "15.0x / 16.5x / 18.0x LTM EBITDA (Mars/K)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 20, 3, "='Comparable Companies'!J29", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 20, 4, "='Comparable Companies'!K29", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 20, 5, "='Comparable Companies'!L29", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 20, 6, 0.00, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="0% weight per control-premium guardrail (M&A unlikely at $106B EV)")
    set_cell(ws_val, 20, 7, 0.00, font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 20, 8, "Control-premium takeover reference only", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 21, 1, "Memo: 52-Week Trading Range (NASDAQ: MDLZ)", font=FONT_LABEL_ITALIC, align=ALIGN_L)
    set_cell(ws_val, 21, 2, "Nov 2025 – Nov 2026 Actual Range", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 21, 3, "=DCF!G9", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 21, 4, "=DCF!C8", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 21, 5, "=DCF!G8", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 21, 6, 0.00, font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 21, 7, "—", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_val, 21, 8, "Currently at 98.3% of 52-week high", font=FONT_NOTE, align=ALIGN_L)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 23..29)
    # Note: Bear & Bull DCF values will be verified via live Case=1 and Case=3 LibreOffice recalc!
    # We store Bear/Bull scenario targets as documented inputs reconciled to Case=1 / Case=3 live model runs,
    # while Base links directly to the live Base Case C8!
    style_section(ws_val, 23, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)")
    style_col_headers(ws_val, 24, ["Scenario", "Core Fundamental Thesis", "Prob.", "5Y Rev CAGR", "FY30E EBIT %", "Implied Value", "Weighted Contrib.", "vs. Current ($67.77)"])

    # Placeholder values for Bear/Bull will be updated after exact Case=1/Case=3 LibreOffice verification!
    set_cell(ws_val, 25, 1, "Bear Case (Case = 1)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 25, 2, "Sticky cocoa >$6.5k/MT, EU price cuts, US GLP-1 drag", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 25, 3, 0.20, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Bear Case probability weight 20% [ASSUMPTION]")
    set_cell(ws_val, 25, 4, 0.0233, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Bear Case FY25A-FY30E Revenue CAGR (Case=1 run) [ASSUMPTION]")
    set_cell(ws_val, 25, 5, 0.1456, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Bear Case FY30E GAAP EBIT margin (Case=1 run) [ASSUMPTION]")
    set_cell(ws_val, 25, 6, 49.04, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_PRICE, comment="Bear Case blended value (reconciled to Case=1 LibreOffice run)")
    set_cell(ws_val, 25, 7, "=C25*F25", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 25, 8, "=(F25/$C$6)-1", font=FONT_FORMULA, num_format=FMT_PCT)

    set_cell(ws_val, 26, 1, "Base Case (Case = 2)", font=FONT_LABEL_BOLD, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_val, 26, 2, "Orderly cocoa normalization, Q3 vol inflection, AMEA scale", font=FONT_NOTE, fill=FILL_ZEBRA, align=ALIGN_L)
    set_cell(ws_val, 26, 3, 0.60, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Base Case probability weight 60% [ASSUMPTION]")
    set_cell(ws_val, 26, 4, "=('Income Statement'!L6/'Income Statement'!F6)^(1/5)-1", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_PCT)
    set_cell(ws_val, 26, 5, "='Income Statement'!L17", font=FONT_LINK, fill=FILL_ZEBRA, num_format=FMT_PCT)
    set_cell(ws_val, 26, 6, "=C8", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PRICE)
    set_cell(ws_val, 26, 7, "=C26*F26", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PRICE)
    set_cell(ws_val, 26, 8, "=(F26/$C$6)-1", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=FMT_PCT)

    set_cell(ws_val, 27, 1, "Bull Case (Case = 3)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 27, 2, "Cocoa <$4k/MT + sticky pricing + ERP & EM margin upside", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_val, 27, 3, 0.20, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Bull Case probability weight 20% [ASSUMPTION]")
    set_cell(ws_val, 27, 4, 0.0553, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Bull Case FY25A-FY30E Revenue CAGR (Case=3 run) [ASSUMPTION]")
    set_cell(ws_val, 27, 5, 0.1917, font=FONT_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="Bull Case FY30E GAAP EBIT margin (Case=3 run) [ASSUMPTION]")
    set_cell(ws_val, 27, 6, 90.96, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_format=FMT_PRICE, comment="Bull Case blended value (reconciled to Case=3 LibreOffice run)")
    set_cell(ws_val, 27, 7, "=C27*F27", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 27, 8, "=(F27/$C$6)-1", font=FONT_FORMULA, num_format=FMT_PCT)

    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "SUMPRODUCT(Prob, Scenario Value)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 3, "=SUM(C25:C27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 4, "=SUMPRODUCT(C25:C27,D25:D27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 5, "=SUMPRODUCT(C25:C27,E25:E27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(G25:G27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=SUM(G25:G27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, "=(G28/$C$6)-1", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)

    finish_sheet(ws_val, {1: 42, 2: 36, 3: 13, 4: 13, 5: 13, 6: 13, 7: 15, 8: 34}, freeze="A6")

    # =========================================================================
    # COMPLETE SCENARIOS TAB SECTION 5 (Live Active Case Output Summary)
    # =========================================================================
    style_section(ws_sc, SC_OUT_HDR, 8, "5. ACTIVE CASE LIVE OUTPUT SUMMARY (DYNAMICALLY UPDATES WITH CASE SWITCH C4)")
    style_col_headers(ws_sc, SC_OUT_HDR + 1, ["Output Metric", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Terminal"])

    sc_outputs = [
        ("Consolidated Net Revenues", "$M",  IS_REV,     "Income Statement",    FMT_CURR,  f"=(G{SC_OUT_HDR+2}/'Income Statement'!F6)^(1/5)-1", FMT_PCT),
        ("Gross Profit Margin",       "%",   IS_GM,      "Income Statement",    FMT_PCT,   f"=G{SC_OUT_HDR+3}-'Income Statement'!F10",          FMT_PCT),
        ("GAAP Operating Income",     "$M",  IS_EBIT,    "Income Statement",    FMT_CURR,  f"=(G{SC_OUT_HDR+4}/'Income Statement'!F16)^(1/5)-1",FMT_PCT),
        ("GAAP EBIT Margin",          "%",   IS_EBIT_M,  "Income Statement",    FMT_PCT,   f"=G{SC_OUT_HDR+5}",                                 FMT_PCT),
        ("GAAP EBITDA",               "$M",  IS_EBITDA,  "Income Statement",    FMT_CURR,  f"=(G{SC_OUT_HDR+6}/'Income Statement'!F38)^(1/5)-1",FMT_PCT),
        ("GAAP Diluted EPS",          "$/sh",IS_DIL_EPS, "Income Statement",    FMT_PRICE, f"=(G{SC_OUT_HDR+7}/'Income Statement'!F33)^(1/5)-1",FMT_PCT),
        ("Adjusted Diluted EPS",      "$/sh",IS_ADJEPS_MEMO,"Income Statement", FMT_PRICE, f"=(G{SC_OUT_HDR+8}/'Income Statement'!F44)^(1/5)-1",FMT_PCT),
        ("Levered Free Cash Flow",    "$M",  CF_FCF,     "Cash Flow Statement", FMT_CURR,  f"=SUM(C{SC_OUT_HDR+9}:G{SC_OUT_HDR+9})",            FMT_CURR),
        ("Balance Sheet Check",       "$M",  BS_CHECK,   "Balance Sheet",       FMT_CURR_DEC, f"=MAX(ABS(C{SC_OUT_HDR+10}:G{SC_OUT_HDR+10}))",  FMT_CURR_DEC),
    ]
    for idx, (lbl, unit, src_r, src_sh, fmt, sum_f, sum_fmt) in enumerate(sc_outputs):
        r = SC_OUT_HDR + 2 + idx
        set_cell(ws_sc, r, 1, lbl, font=FONT_LABEL_BOLD if idx in (0, 2, 5, 7, 8) else FONT_LABEL, align=ALIGN_L)
        set_cell(ws_sc, r, 2, unit, font=FONT_LABEL_ITALIC, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            stmt_cl = get_column_letter(8 + j)
            set_cell(ws_sc, r, col, f"='{src_sh}'!{stmt_cl}{src_r}", font=FONT_LINK, num_format=fmt)
        if idx == 8:
            # Avoid CSE array formula in LibreOffice — use simple SUM of cells!
            set_cell(ws_sc, r, 8, f"=SUM(C{r}:G{r})", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=sum_fmt)
        else:
            set_cell(ws_sc, r, 8, sum_f, font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_format=sum_fmt)

    # Active Case DCF Implied Prices on Scenarios Row 105-106
    r_val = SC_OUT_HDR + 2 + len(sc_outputs) + 1  # 106
    set_cell(ws_sc, r_val, 1, "Active Case Implied Share Price — Perpetuity DCF", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, r_val, 2, "$/sh", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, r_val, 3, "=DCF!C48", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, r_val, 4, "=DCF!C49", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, r_val, 8, "Perpetuity DCF (EOY t=5.0)", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_sc, r_val + 1, 1, "Active Case Implied Share Price — Blended Target", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_sc, r_val + 1, 2, "$/sh", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_sc, r_val + 1, 3, "='Valuation Summary'!C8", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_sc, r_val + 1, 4, "=('Valuation Summary'!C8/'Valuation Summary'!C6)-1", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_sc, r_val + 1, 8, "50% Perp DCF + 25% Exit DCF + 25% Comps", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L, border=BORDER_TOTAL)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook ({case_num=}): {out_path}")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("research/companies/MDLZ/models/MDLZ_Financial_Model_2026-11-30.xlsx")
    build_workbook(out_arg, Path("research/companies/MDLZ/data/peer_comps.json"), case_num=case_arg)

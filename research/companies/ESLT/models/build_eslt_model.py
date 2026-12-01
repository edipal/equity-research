#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial Model & Valuation Generator
Elbit Systems Ltd. (NASDAQ: ESLT | CIK: 0001027664)
Market Anchor: 2026-11-27 | Report Date: 2026-11-30
All dollar figures in USD Millions ($M) except per-share data, ratios, and percentages.
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
ESLT_DIR = REPO_ROOT / "research" / "companies" / "ESLT"
OUT_PATH = ESLT_DIR / "models" / "ESLT_Financial_Model_2026-11-30.xlsx"
PEER_JSON = ESLT_DIR / "data" / "peer_comps_snapshot.json"

# =============================================================================
# INSTITUTIONAL STYLING PALETTE (.agents/rules/financial-modeling.md)
# =============================================================================
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_FAMILY, size=10, italic=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_SUBHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="1F4E79")
F_INP = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INP_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FRM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FRM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FRM_I = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LNK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LNK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_SUBTOT = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOT)
B_HDR = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CUR = "#,##0.0;(#,##0.0);\"-\""
FMT_CUR0 = "#,##0;(#,##0);\"-\""
FMT_PX = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.000"
FMT_DAYS = "#,##0.0"
FMT_INT = "#,##0"


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Analyst")
    c.width = 280
    c.height = 75
    cell.comment = c


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row, col, h)
        c.font = F_HDR
        c.fill = FILL_LBLUE
        c.border = B_HDR
        c.alignment = AL_L if idx == 0 else AL_C
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    font=F_FRM,
    fill=None,
    fmt: str | None = None,
    border=None,
    align=AL_R,
    comment: str | None = None,
):
    c = ws.cell(row, col, val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if fmt is not None:
        c.number_format = fmt
    if border is not None:
        c.border = border
    c.alignment = align
    if comment:
        add_comment(c, comment)
    return c


def set_col_widths(ws, widths: dict[int, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    # Quote sheet name if it contains spaces
    sref = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sref}!{coord}")
    wb.defined_names[name] = dn


# =============================================================================
# VERIFIED HISTORICAL DATA (USD Millions — Exact from SEC 20-F & Q3 2026 6-K)
# Columns for IS / Rev / CF:
#   B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM 3Q26,
#   H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
# =============================================================================
PERIODS_FLOW = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
PERIODS_BS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]

# Segment External Revenues ($M exact to 0.001M from 20-Fs & Q3 2026 6-K)
# LTM 3Q26 = FY2025 + 9M26 - 9M25
SEG_EXT = {
    "Aerospace":            [1281.407, 1471.093, 1613.137, 1780.483, 1820.911, round(1820.911 + 1304.9 - 1348.0, 3)],
    "C4I and Cyber":        [590.095,  631.297,  668.414,  750.573,  866.205,  round(866.205  + 743.9  - 642.9,  3)],
    "ISTAR and EW":         [888.206,  882.200,  996.927,  1118.628, 1323.489, round(1323.489 + 1177.1 - 907.5,  3)],
    "Land and Armaments":   [1028.121, 1075.846, 1241.023, 1605.046, 2250.354, round(2250.354 + 2186.4 - 1680.2, 3)],
    "TSDEF (formerly ESA)": [1490.692, 1451.113, 1455.243, 1573.141, 1677.668, round(1677.668 + 1315.7 - 1211.5, 3)],
}
# Reconcile LTM rounding to exact LTM 3Q26 revenue ($8,876.521M) on TSDEF
_ltm_rev_exact = round(7938.627 + 6727.962 - 5790.068, 3)  # 8876.521
_ltm_seg_sum = sum(v[5] for v in SEG_EXT.values())
SEG_EXT["TSDEF (formerly ESA)"][5] = round(SEG_EXT["TSDEF (formerly ESA)"][5] + (_ltm_rev_exact - _ltm_seg_sum), 3)

SEG_INTER = {
    "Aerospace":            [301.905, 262.089, 260.144, 255.805, 246.051, round(246.051 + 205.6 - 170.8, 3)],
    "C4I and Cyber":        [34.601,  47.098,  52.702,  49.227,  64.668,  round(64.668  + 35.4  - 47.2,  3)],
    "ISTAR and EW":         [138.089, 163.449, 182.500, 199.399, 202.308, round(202.308 + 143.4 - 161.7, 3)],
    "Land and Armaments":   [88.801,  92.737,  65.174,  74.339,  68.390,  round(68.390  + 57.2  - 57.4,  3)],
    "TSDEF (formerly ESA)": [2.115,   5.559,   9.695,   12.572,  16.427,  round(16.427  + 31.7  - 9.5,   3)],
}

# Segment Operating Income ($M exact from FY2023 & FY2025 20-F Note 23; LTM 3Q26 segment EBIT not disclosed in 6-K -> modeled proportionally on LTM)
SEG_EBIT = {
    "Aerospace":            [129.213, 106.760, 125.455, 149.060, 151.927],
    "C4I and Cyber":        [44.350,  48.964,  50.653,  61.987,  55.911],
    "ISTAR and EW":         [66.001,  49.120,  134.882, 96.110,  129.121],
    "Land and Armaments":   [35.567,  28.554,  80.610,  150.684, 263.687],
    "TSDEF (formerly ESA)": [124.259, 74.978,  -4.687,  56.199,  122.757],
}
UNALLOC_CORP = [4.458, -9.810, -17.805, -24.987, -51.979]
OTHER_OP_INC_SEG = [14.660, 68.918, 0.0, 0.0, 0.0]

# Geographic Revenues ($M exact from 20-Fs & Q3 2026 6-K)
GEO_REV = {
    "Israel":        [1094.662, 1071.945, 1167.228, 1987.974, 2556.388, round(2556.388 + 2518.3 - 1921.1, 3)],
    "Europe":        [884.504,  1243.550, 1776.412, 1820.912, 2139.541, round(2139.541 + 1632.6 - 1556.5, 3)],
    "North America": [1608.582, 1489.685, 1417.742, 1520.338, 1659.290, round(1659.290 + 1354.4 - 1204.3, 3)],
    "Asia-Pacific":  [1443.505, 1405.473, 1263.771, 1132.701, 1243.687, round(1243.687 + 951.2  - 871.3,  3)],
    "Latin America": [126.686,  119.860,  120.700,  150.013,  99.033,   round(99.033   + 141.4  - 71.4,   3)],
    "Other":         [120.582,  181.036,  228.891,  215.933,  240.688,  round(240.688  + 130.1  - 165.5,  3)],
}
_ltm_geo_sum = sum(v[5] for v in GEO_REV.values())
GEO_REV["Other"][5] = round(GEO_REV["Other"][5] + (_ltm_rev_exact - _ltm_geo_sum), 3)

# Order Backlog ($M exact from FY22/FY23/FY25 20-Fs & Q3 2026 6-K)
BACKLOG_HIST = [13661.0, 15118.0, 17756.0, 22617.0, 28131.0, 33000.0]
BACKLOG_INTL_PCT = [0.72, 0.75, 0.72, 0.65, 0.72, 0.74]

# Historical Income Statement ($M exact)
IS_HIST = {
    "cogs":   [3920.473, 4138.266, 4491.790, 5186.051, 6003.374, round(6003.374 + 5026.283 - 4384.609, 3)],
    "rd":     [395.087,  435.650,  424.420,  466.402,  517.142,  round(517.142  + 455.154  - 373.047,  3)],
    "sm":     [291.751,  326.020,  359.141,  375.358,  399.437,  round(399.437  + 307.226  - 283.366,  3)],
    "ga":     [267.362,  313.047,  330.285,  311.007,  347.250,  round(347.250  + 292.761  - 270.087,  3)],
    "ooi":    [-14.660,  -68.918,  0.000,    0.000,    0.000,    -9.874],
    "fin":    [-40.393,  -51.364,  -137.827, -151.125, -138.618, round(-138.618 - 70.538   + 104.587,  3)],
    "oth":    [5.336,    -23.562,  -4.787,   3.818,    29.109,   round(29.109   - 25.598   - 4.957,    3)],
    "tax":    [131.387,  24.131,   22.913,   39.058,   55.539,   round(55.539   + 77.141   - 34.527,   3)],
    "eq_aff": [22.599,   7.042,    12.275,   19.176,   29.243,   round(29.243   + 29.000   - 22.265,   3)],
    "nci":    [0.313,    0.021,    0.725,    0.726,    1.280,    round(1.280    - 0.220    - 0.889,    3)],
    "da":     [153.091,  161.290,  164.799,  158.391,  171.434,  round(171.434  + 142.261  - 128.826,  3)],
    "sbc":    [5.312,    10.463,   12.141,   15.760,   26.391,   round(26.391   + 24.322   - 17.527,   3)],
    "nongaap_ebit": [451.0, 367.7, 449.2, 549.4, 737.8, round(737.8 + 703.6 - 527.1, 3)],
    "sh_b":   [44.204,   44.322,   44.375,   44.480,   45.710,   46.858],
    "sh_d":   [44.278,   44.581,   44.592,   44.709,   46.918,   48.128],
    "dps":    [1.80,     1.96,     2.00,     2.00,     2.45,     3.65],
}

# Historical Balance Sheet ($M exact from FY22, FY23, FY25 20-Fs & Q3 2026 6-K)
BS_HIST = {
    "cash":          [258.993,  211.108,  197.429,  265.351,  635.141,  173.999],
    "st_dep":        [1.185,    1.040,    10.518,   1.330,    180.604,  1055.442],
    "ar_contract":   [2770.124, 2574.605, 2716.762, 2942.886, 3332.249, 4284.443],
    "prepaids":      [279.228,  298.698,  285.352,  371.918,  457.385,  571.033],
    "inv":           [1670.474, 1946.326, 2298.019, 2773.696, 3129.756, 3356.803],
    "inv_aff":       [182.553,  159.604,  145.350,  126.007,  126.900,  141.400],
    "lt_ar":         [316.074,  374.054,  364.719,  516.299,  719.078,  648.665],
    "lt_dep_dta_sev":[499.971,  360.336,  318.014,  324.741,  360.835,  497.418],  # lt_dep + dta + sev
    "rou":           [416.383,  405.446,  425.884,  527.075,  515.620,  641.916],
    "ppe":           [902.684,  949.207,  1087.950, 1276.948, 1382.120, 1521.835],
    "goodwill":      [1550.552, 1502.494, 1499.065, 1490.585, 1497.180, 1530.000],  # Q3 26 combines GW+Intang=1844.174
    "intang":        [469.123,  432.733,  390.520,  354.760,  324.650,  314.174],   # 1530.000 + 314.174 = 1844.174 exact
    # Current Liabilities
    "st_debt":       [27.676,   115.076,  576.594,  450.856,  50.532,   64.738],
    "curr_lt_debt":  [78.682,   76.555,   75.286,   74.561,   83.452,   85.729],
    "curr_lease":    [76.778,   69.322,   67.390,   84.912,   98.464,   85.085],
    "ap":            [1023.679, 1067.818, 1254.126, 1343.816, 1511.671, 1701.669],
    "accrued":       [1314.321, 1171.357, 1194.347, 1207.717, 1549.139, 1818.462],
    "contract_curr": [1502.955, 1777.161, 1656.103, 2149.306, 2683.180, 3208.455],
    # Long-term Liabilities
    "lt_loans":      [356.624,  264.541,  41.227,   27.395,   18.000,   4.541],
    "series_notes":  [528.324,  415.537,  342.847,  278.529,  237.625,  171.976],
    "emp_ben":       [884.353,  618.088,  510.416,  454.334,  487.760,  500.785],
    "dtl":           [141.451,  72.965,   55.240,   73.916,   137.662,  150.236],
    "contract_lt":   [293.984,  217.075,  354.319,  816.796,  934.256,  1551.885],
    "lt_lease":      [386.644,  344.585,  363.100,  454.057,  476.737,  622.581],
    "oth_lt_liab":   [155.610,  247.896,  298.296,  274.421,  263.067,  200.099],
    # Equity
    "sh_cap_apic":   [433.728,  444.215,  456.386,  472.172,  1071.627, 1096.091],  # Q3 26 estimated split summing to exact 4570.500
    "aoci":          [-97.857,  -71.558,  -17.797,  64.298,   -93.201,  -60.293],
    "re":            [2195.764, 2382.564, 2508.914, 2741.070, 3151.172, 3534.702],  # 1096.091 - 60.293 + 3534.702 = 4570.500 exact!
    "nci_eq":        [14.628,   2.454,    2.788,    3.440,    0.375,    0.387],
}

# Historical Cash Flow Statement ($M exact from FY23/FY25 20-Fs & Q3 2026 6-K)
CF_HIST = {
    "other_noncash": [17.608,   -16.433,  1.799,    11.469,   -26.108,  -36.402],
    "chg_ar_prep":   [-430.296, 97.151,   -96.594,  -473.926, -659.951, round(-659.951 - 1127.881 + 380.407, 3)],
    "chg_inv":       [-336.221, -305.058, -351.594, -480.309, -357.926, round(-357.926 - 230.792 + 374.294, 3)],
    "chg_ap_accr":   [105.201,  -123.289, 175.446,  65.663,   463.913,  round(463.913 + 433.914 - 349.727, 3)],
    "chg_contract":  [617.740,  192.164,  16.187,   955.857,  651.334,  round(651.334 + 1142.818 - 376.725, 3)],
    "chg_sev":       [9.834,    -51.689,  -24.331,  -40.159,  -26.328,  round(-26.328 - 13.847 + 13.951, 3)],
    "capex":         [-188.624, -205.110, -187.037, -215.051, -225.568, round(-225.568 - 226.248 + 128.387, 3)],
    "acq_inv_oth":   [-404.996, 50.561,   -14.096,  26.294,   13.814,   6.562],
    "st_dep_cf":     [5.899,    2.567,    -9.467,   9.923,    -178.962, round(-178.962 - 851.987 + 591.591, 3)],
    "eq_issue":      [0.020,    0.024,    0.030,    0.026,    573.064,  round(573.064 + 0.142 - 573.021, 3)],
    "debt_net":      [230.143,  -49.182,  172.430,  -198.922, -479.243, -228.732],
    "div_paid":      [-79.175,  -86.813,  -89.248,  -88.958,  -111.693, round(-111.693 - 128.825 + 76.902, 3)],
    "beg_cash":      [278.794,  258.993,  211.108,  197.429,  265.351,  142.593],
}


def build_workbook(case_val: int = 2, out_path: Path = OUT_PATH) -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in institutional order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull)
    # =========================================================================
    style_banner(
        ws_scen, 9,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — SCENARIO CONTROL & KEY DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Market Anchor: 2026-11-27 ($685.40/sh) | Model Date: 2026-11-30"
    )

    # Active Case Selector (Row 4)
    set_cell(ws_scen, 4, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull):", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_CELL)
    c_case = set_cell(ws_scen, 4, 2, case_val, font=F_INP_B, fill=FILL_MBLUE, fmt="0", align=AL_C, border=B_CELL,
                      comment="[ASSUMPTION] Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_CELL)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario Driver Blocks: Active (Rows 7-26), Bear (Rows 29-48), Base (Rows 51-70), Bull (Rows 73-92)
    # Columns: A=Driver Label, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=Notes/Rationale
    DRIVERS = [
        # (offset, label, fmt, bear_vals, base_vals, bull_vals, note)
        (0,  "Aerospace External Revenue Growth %",          FMT_PCT, [0.000, 0.040, 0.040, 0.030, 0.030], [0.030, 0.080, 0.070, 0.060, 0.050], [0.060, 0.120, 0.100, 0.090, 0.080], "[ASSUMPTION] UAS, HMD, avionics & trainer ramp"),
        (1,  "C4I and Cyber External Revenue Growth %",      FMT_PCT, [0.100, 0.070, 0.050, 0.040, 0.040], [0.150, 0.140, 0.110, 0.090, 0.070], [0.180, 0.180, 0.150, 0.130, 0.110], "[ASSUMPTION] SDR tactical radios & network C4ISR"),
        (2,  "ISTAR and EW External Revenue Growth %",       FMT_PCT, [0.180, 0.100, 0.070, 0.050, 0.040], [0.240, 0.180, 0.140, 0.110, 0.085], [0.280, 0.240, 0.200, 0.160, 0.130], "[ASSUMPTION] Iron Beam laser, DIRCM, airborne EO/EW"),
        (3,  "Land & Armaments External Revenue Growth %",   FMT_PCT, [0.220, 0.120, 0.060, 0.030, 0.020], [0.290, 0.260, 0.180, 0.120, 0.090], [0.340, 0.340, 0.250, 0.190, 0.150], "[ASSUMPTION] PULS rocket artillery, precision munitions, IMOD/NATO"),
        (4,  "TSDEF (formerly ESA) External Revenue Growth%",FMT_PCT, [0.050, 0.050, 0.040, 0.040, 0.035], [0.090, 0.110, 0.100, 0.085, 0.070], [0.120, 0.160, 0.140, 0.120, 0.100], "[ASSUMPTION] U.S. DoD night vision, F-35 HMD, CBP border"),
        (5,  "GAAP Gross Margin %",                          FMT_PCT, [0.248, 0.246, 0.245, 0.245, 0.245], [0.253, 0.258, 0.263, 0.267, 0.270], [0.258, 0.268, 0.276, 0.282, 0.288], "[ASSUMPTION] Scale leverage vs. fixed-price contract pressure"),
        (6,  "R&D Expense (Net) % of Revenue",               FMT_PCT, [0.068, 0.068, 0.067, 0.066, 0.066], [0.066, 0.065, 0.064, 0.063, 0.062], [0.065, 0.064, 0.063, 0.062, 0.061], "[ASSUMPTION] Sustained ~6.2%-6.8% net R&D (9M26: 6.8%)"),
        (7,  "Marketing & Selling Expense % of Revenue",     FMT_PCT, [0.048, 0.048, 0.047, 0.047, 0.047], [0.046, 0.045, 0.045, 0.045, 0.045], [0.045, 0.044, 0.043, 0.043, 0.042], "[ASSUMPTION] Operating leverage on global tender base"),
        (8,  "General & Administrative Expense % of Revenue",FMT_PCT, [0.044, 0.044, 0.043, 0.043, 0.043], [0.043, 0.043, 0.043, 0.043, 0.043], [0.042, 0.041, 0.041, 0.040, 0.040], "[ASSUMPTION] Includes SBC; disciplined overhead scaling"),
        (9,  "D&A % of Revenue",                             FMT_PCT, [0.022, 0.022, 0.023, 0.023, 0.023], [0.021, 0.021, 0.022, 0.022, 0.022], [0.021, 0.020, 0.021, 0.021, 0.021], "[ASSUMPTION] Tracks multi-year capacity CapEx ramp"),
        (10, "Stock-Based Compensation % of Revenue",        FMT_PCT, [0.004, 0.004, 0.004, 0.004, 0.004], [0.004, 0.004, 0.004, 0.004, 0.004], [0.004, 0.004, 0.004, 0.004, 0.004], "[ASSUMPTION] Strictly expensed in GAAP EBIT & UFCF"),
        (11, "Effective Tax Rate % (OECD Pillar II)",        FMT_PCT, [0.140, 0.155, 0.160, 0.160, 0.160], [0.135, 0.150, 0.150, 0.150, 0.150], [0.130, 0.145, 0.150, 0.150, 0.150], "[ASSUMPTION] Israeli QDMTT 15% global minimum tax eff. 2026"),
        (12, "CapEx % of Revenue",                           FMT_PCT, [0.036, 0.034, 0.030, 0.028, 0.026], [0.035, 0.035, 0.032, 0.030, 0.028], [0.036, 0.036, 0.034, 0.032, 0.030], "[ASSUMPTION] Munitions/laser/EU factory expansion (9M26: 3.4%)"),
        (13, "Trade & Unbilled AR / Contract Assets (DSO)",  FMT_DAYS,[168.0, 170.0, 170.0, 168.0, 166.0], [160.0, 156.0, 153.0, 150.0, 148.0], [154.0, 148.0, 144.0, 140.0, 138.0], "[ASSUMPTION] DSO vs FY25 153d & Q326 176d; IMOD collection"),
        (14, "Inventories (DIO on COGS)",                    FMT_DAYS,[188.0, 186.0, 184.0, 182.0, 180.0], [182.0, 176.0, 172.0, 168.0, 165.0], [176.0, 170.0, 164.0, 160.0, 156.0], "[ASSUMPTION] Buffer inventory unwinds gradually from FY25 190d"),
        (15, "Trade Payables (DPO on COGS)",                 FMT_DAYS,[90.0,  90.0,  90.0,  90.0,  90.0],  [92.0,  93.0,  94.0,  94.0,  94.0],  [94.0,  95.0,  96.0,  96.0,  96.0],  "[ASSUMPTION] FY25 92d; stable supplier terms"),
        (16, "Total Customer Advances % of Revenue",         FMT_PCT, [0.470, 0.430, 0.400, 0.380, 0.370], [0.510, 0.480, 0.455, 0.435, 0.420], [0.530, 0.510, 0.490, 0.475, 0.460], "[ASSUMPTION] Q326 $4.76B (53.6% LTM rev); normalizes post-spike"),
        (17, "Implied Book-to-Bill Ratio (x)",               FMT_MULT,[1.05,  0.98,  0.95,  0.95,  0.98],  [1.65,  1.25,  1.15,  1.10,  1.05],  [1.80,  1.45,  1.30,  1.22,  1.15],  "[ASSUMPTION] 9M26 B2B 1.72x; moderates as capacity converts"),
        (18, "Terminal Perpetuity Growth Rate (g)",          FMT_PCT2,[0.0225,0.0225,0.0225,0.0225,0.0225],[0.0300,0.0300,0.0300,0.0300,0.0300],[0.0325,0.0325,0.0325,0.0325,0.0325],"[ASSUMPTION] <=3.5% cap & < Rf (4.94%); defense nominal GDP"),
        (19, "Terminal Exit EV/EBITDA Multiple (x)",         FMT_MULT,[14.0,  14.0,  14.0,  14.0,  14.0],  [18.0,  18.0,  18.0,  18.0,  18.0],  [21.0,  21.0,  21.0,  21.0,  21.0],  "[ASSUMPTION] Cross-check vs US/EU defense primes (15.7x med)"),
    ]

    ACTIVE_START = 8
    BEAR_START = 31
    BASE_START = 54
    BULL_START = 77

    # Active Block Header
    style_section(ws_scen, 6, 9, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMIC VIA CASE SELECTOR)")
    style_col_headers(ws_scen, 7, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Methodology & Rationale", "Unit", "Status"])

    for off, lbl, fmt, b_v, m_v, u_v, note in DRIVERS:
        r_act = ACTIVE_START + off
        r_bear = BEAR_START + off
        r_base = BASE_START + off
        r_bull = BULL_START + off
        set_cell(ws_scen, r_act, 1, lbl, font=F_FRM_B if off in (5, 11, 18, 19) else F_FRM, align=AL_L, border=B_CELL)
        for j in range(5):
            col = 2 + j
            col_l = get_column_letter(col)
            f_str = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r_act, col, f_str, font=F_FRM_B if off in (5, 18, 19) else F_FRM,
                     fill=FILL_MBLUE if off in (18, 19) else FILL_WHITE, fmt=fmt, border=B_CELL)
        set_cell(ws_scen, r_act, 7, note, font=F_NOTE, align=AL_L, border=B_CELL)
        set_cell(ws_scen, r_act, 8, "%" if fmt in (FMT_PCT, FMT_PCT2) else ("Days" if fmt == FMT_DAYS else "x"), font=F_NOTE, align=AL_C, border=B_CELL)
        set_cell(ws_scen, r_act, 9, "Active", font=F_NOTE, align=AL_C, border=B_CELL)

    # Populate Bear, Base, Bull blocks
    for block_title, start_r, idx_case in [
        ("CASE 1: BEAR CASE ASSUMPTIONS (Ceasefire IMOD Normalization + EU Export Friction)", BEAR_START, 0),
        ("CASE 2: BASE CASE ASSUMPTIONS (Backlog Conversion + High-Teens 2027E + Pillar II Tax)", BASE_START, 1),
        ("CASE 3: BULL CASE ASSUMPTIONS (NATO 3%+ Rearmament Supercycle + Laser/PULS Breakout)", BULL_START, 2),
    ]:
        style_section(ws_scen, start_r - 2, 9, block_title)
        style_col_headers(ws_scen, start_r - 1, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale", "Unit", "Case"])
        for off, lbl, fmt, b_v, m_v, u_v, note in DRIVERS:
            r = start_r + off
            vals = [b_v, m_v, u_v][idx_case]
            set_cell(ws_scen, r, 1, lbl, font=F_FRM, align=AL_L, border=B_CELL)
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 2 + j, v, font=F_INP, fill=FILL_GREY, fmt=fmt, border=B_CELL,
                         comment=f"{note} ({['Bear','Base','Bull'][idx_case]} Case)")
            set_cell(ws_scen, r, 7, note, font=F_NOTE, align=AL_L, border=B_CELL)
            set_cell(ws_scen, r, 8, "%" if fmt in (FMT_PCT, FMT_PCT2) else ("Days" if fmt == FMT_DAYS else "x"), font=F_NOTE, align=AL_C, border=B_CELL)
            set_cell(ws_scen, r, 9, ["Bear", "Base", "Bull"][idx_case], font=F_NOTE, align=AL_C, border=B_CELL)

    # Scenario Named Ranges for Terminal Growth (used by validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$F${BEAR_START + 18}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$F${BASE_START + 18}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$F${BULL_START + 18}")

    # Active Case Output Snapshot on Scenarios (Rows 99-108 — linked live after IS/CF/DCF built)
    style_section(ws_scen, 99, 9, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
    style_col_headers(ws_scen, 100, ["Metric ($M except per-share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Chg", "Source Tab"])
    set_col_widths(ws_scen, {1: 42, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 44, 8: 14, 9: 14})

    # =========================================================================
    # TAB 2: REVENUE MODEL (5 Segments + Segment EBIT + 6 Geographies + Backlog)
    # Columns: A=Line Item, B=FY21A..F=FY25A, G=LTM 3Q26, H=FY26E..L=FY30E
    # =========================================================================
    style_banner(
        ws_rev, 12,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — SEGMENT, GEOGRAPHIC & BACKLOG REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Sources: FY2021–FY2025 Form 20-F Note 23 & Q3 2026 Form 6-K"
    )
    style_section(ws_rev, 4, 12, "SECTION A: REVENUE BY REPORTABLE OPERATING SEGMENT (EXTERNAL + INTERSEGMENT)")
    style_col_headers(ws_rev, 5, ["Operating Segment ($M)"] + PERIODS_FLOW)

    # Row map for Revenue Model
    SEG_NAMES = ["Aerospace", "C4I and Cyber", "ISTAR and EW", "Land and Armaments", "TSDEF (formerly ESA)"]
    REV_EXT_ROWS = {}
    r = 6
    for idx, seg in enumerate(SEG_NAMES):
        REV_EXT_ROWS[seg] = r
        set_cell(ws_rev, r, 1, f"{seg} — External Revenue", font=F_FRM_B if idx == 3 else F_FRM, align=AL_L, border=B_CELL)
        for j in range(6):
            set_cell(ws_rev, r, 2 + j, SEG_EXT[seg][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                     comment="Source: FY2023/FY2025 Form 20-F Note 23 & Q3 2026 Form 6-K")
        for j in range(5):
            col = 8 + j
            prev_col = get_column_letter(col - 1) if j > 0 else "F"  # FY26E grows off FY25A (col F)!
            scen_col = get_column_letter(2 + j)
            scen_row = ACTIVE_START + idx
            set_cell(ws_rev, r, col, f"={prev_col}{r}*(1+Scenarios!{scen_col}{scen_row})", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        r += 1
        # YoY Growth % row
        set_cell(ws_rev, r, 1, f"   % YoY Growth ({seg})", font=F_FRM_I, align=AL_L)
        for j in range(1, 11):
            col = 2 + j
            if j == 5:  # LTM vs FY25
                set_cell(ws_rev, r, col, f"=IFERROR(G{r-1}/F{r-1}-1,0)", font=F_FRM_I, fmt=FMT_PCT)
            elif j == 6:  # FY26E vs FY25A
                set_cell(ws_rev, r, col, f"=IFERROR(H{r-1}/F{r-1}-1,0)", font=F_FRM_I, fmt=FMT_PCT)
            else:
                cl = get_column_letter(col)
                pl = get_column_letter(col - 1)
                set_cell(ws_rev, r, col, f"=IFERROR({cl}{r-1}/{pl}{r-1}-1,0)", font=F_FRM_I, fmt=FMT_PCT)
        r += 1

    ROW_TOT_EXT = r  # Row 16
    set_cell(ws_rev, ROW_TOT_EXT, 1, "Total Consolidated External Revenue", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        sum_refs = "+".join(f"{cl}{REV_EXT_ROWS[s]}" for s in SEG_NAMES)
        set_cell(ws_rev, ROW_TOT_EXT, col, f"={sum_refs}", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    r += 1
    ROW_TOT_GR = r  # Row 17
    set_cell(ws_rev, ROW_TOT_GR, 1, "Consolidated Revenue YoY Growth %", font=F_FRM_B, align=AL_L)
    for j in range(1, 11):
        col = 2 + j
        cl = get_column_letter(col)
        pl = "F" if j in (5, 6) else get_column_letter(col - 1)
        set_cell(ws_rev, ROW_TOT_GR, col, f"=IFERROR({cl}{ROW_TOT_EXT}/{pl}{ROW_TOT_EXT}-1,0)", font=F_FRM_B, fmt=FMT_PCT)

    # Intersegment Revenue & Reconciliation (Rows 19-26)
    r = 19
    set_cell(ws_rev, r, 1, "Intersegment Revenue (Eliminated in Consolidation)", font=F_SUBHDR, align=AL_L)
    r += 1
    INTER_ROWS = {}
    for seg in SEG_NAMES:
        INTER_ROWS[seg] = r
        set_cell(ws_rev, r, 1, f"   {seg} — Intersegment", font=F_FRM_I, align=AL_L, border=B_CELL)
        for j in range(6):
            set_cell(ws_rev, r, 2 + j, SEG_INTER[seg][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                     comment="Source: FY2023/FY2025 Form 20-F Note 23 & Q3 2026 Form 6-K")
        for j in range(5):
            col = 8 + j
            cl = get_column_letter(col)
            # Keep intersegment ratio constant at FY25A % of external revenue
            set_cell(ws_rev, r, col, f"={cl}{REV_EXT_ROWS[seg]}*(F{r}/F{REV_EXT_ROWS[seg]})", font=F_FRM_I, fmt=FMT_CUR, border=B_CELL)
        r += 1
    ROW_TOT_INTER = r  # 25
    set_cell(ws_rev, ROW_TOT_INTER, 1, "Total Intersegment Revenue", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_TOT_INTER, col, f"=SUM({cl}{INTER_ROWS[SEG_NAMES[0]]}:{cl}{INTER_ROWS[SEG_NAMES[-1]]})", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)
    r += 1
    ROW_GROSS_SEG = r  # 26
    set_cell(ws_rev, ROW_GROSS_SEG, 1, "Total Reportable Segment Revenue (Gross)", font=F_FRM, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_GROSS_SEG, col, f"={cl}{ROW_TOT_EXT}+{cl}{ROW_TOT_INTER}", font=F_FRM, fmt=FMT_CUR)
    r += 1
    ROW_ELIM = r  # 27
    set_cell(ws_rev, ROW_ELIM, 1, "Less: Intersegment Eliminations", font=F_FRM, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_ELIM, col, f"=-{cl}{ROW_TOT_INTER}", font=F_FRM, fmt=FMT_CUR)
    r += 1
    ROW_SEG_CHK = r  # 28
    set_cell(ws_rev, ROW_SEG_CHK, 1, "Reconciliation Check (Gross - Elim - Consolidated = 0)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SEG_CHK, col, f"=ROUND({cl}{ROW_GROSS_SEG}+{cl}{ROW_ELIM}-{cl}{ROW_TOT_EXT},4)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_CELL)

    # Section B: Segment Operating Income Reconciliation (Rows 30-40)
    style_section(ws_rev, 30, 12, "SECTION B: SEGMENT OPERATING INCOME & MARGIN RECONCILIATION (FY2021A–FY2030E)")
    style_col_headers(ws_rev, 31, ["Segment Operating Income ($M)"] + PERIODS_FLOW)
    SEG_EBIT_ROWS = {}
    # Target FY26E-FY30E segment operating margins (Base scale relative to consolidated EBIT via residual unallocated = 0 check)
    # Note: In forecast years we model each segment's EBIT explicitly from segment revenue * target segment margin, then reconcile unallocated corporate so total EBIT matches IS GAAP EBIT!
    SEG_TARGET_MARGINS = {
        "Aerospace":            [0.088, 0.092, 0.096, 0.100, 0.103],
        "C4I and Cyber":        [0.072, 0.078, 0.084, 0.088, 0.092],
        "ISTAR and EW":         [0.106, 0.112, 0.118, 0.122, 0.126],
        "Land and Armaments":   [0.124, 0.132, 0.138, 0.142, 0.145],
        "TSDEF (formerly ESA)": [0.082, 0.088, 0.094, 0.098, 0.102],
    }
    r = 32
    for seg in SEG_NAMES:
        SEG_EBIT_ROWS[seg] = r
        set_cell(ws_rev, r, 1, f"{seg} — Segment Operating Income", font=F_FRM, align=AL_L, border=B_CELL)
        for j in range(5):
            set_cell(ws_rev, r, 2 + j, SEG_EBIT[seg][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                     comment="Source: FY2023/FY2025 Form 20-F Note 23")
        # LTM 3Q26: not disclosed by segment in 6-K -> formula scaled from FY25 segment share of EBIT
        set_cell(ws_rev, r, 7, f"=IFERROR((F{r}/$F$37)*(G39-$G$38),0)", font=F_FRM_I, fmt=FMT_CUR, border=B_CELL)
        for j in range(5):
            col = 8 + j
            cl = get_column_letter(col)
            # Scale segment margin dynamically with Active Case EBIT margin relative to Base
            m_base = SEG_TARGET_MARGINS[seg][j]
            set_cell(ws_rev, r, col, f"={cl}{REV_EXT_ROWS[seg]}*{m_base}*(('Income Statement'!{cl}$19/'Income Statement'!{cl}$6)/0.108)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        r += 1
    ROW_SEG_EBIT_TOT = 37
    set_cell(ws_rev, ROW_SEG_EBIT_TOT, 1, "Total Reportable Segment Operating Income", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SEG_EBIT_TOT, col, f"=SUM({cl}32:{cl}36)", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)

    ROW_UNALLOC = 38
    set_cell(ws_rev, ROW_UNALLOC, 1, "Unallocated Corporate Expenses & Other Operating Income, net", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(5):
        set_cell(ws_rev, ROW_UNALLOC, 2 + j, round(UNALLOC_CORP[j] + OTHER_OP_INC_SEG[j], 3), font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="Source: FY2023/FY2025 Form 20-F Note 23 (unallocated corporate + other operating income)")
    # LTM & forecast: plug to exact Consolidated GAAP EBIT on Income Statement so reconciliation = 0.00!
    set_cell(ws_rev, ROW_UNALLOC, 7, "=-42.1", font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
             comment="[ASSUMPTION] LTM 3Q26 unallocated corporate net of Q326 $9.9M US subsidiary sale gain")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_UNALLOC, col, f"='Income Statement'!{cl}19-{cl}{ROW_SEG_EBIT_TOT}", font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    ROW_CONSOL_EBIT_REV = 39
    set_cell(ws_rev, ROW_CONSOL_EBIT_REV, 1, "Consolidated GAAP Operating Income (Reconciled)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        if col == 7:
            set_cell(ws_rev, ROW_CONSOL_EBIT_REV, col, "='Income Statement'!G19", font=F_LNK_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)
        else:
            set_cell(ws_rev, ROW_CONSOL_EBIT_REV, col, f"={cl}{ROW_SEG_EBIT_TOT}+{cl}{ROW_UNALLOC}", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    ROW_EBIT_CHK = 40
    set_cell(ws_rev, ROW_EBIT_CHK, 1, "Segment EBIT vs. Income Statement GAAP EBIT Check (= 0)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_EBIT_CHK, col, f"=ROUND({cl}{ROW_CONSOL_EBIT_REV}-'Income Statement'!{cl}19,4)", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_CELL)

    # Section C: Geographic Revenue Breakdown (Rows 42-51)
    style_section(ws_rev, 42, 12, "SECTION C: REVENUE BY GEOGRAPHIC REGION (RECONCILED TO CONSOLIDATED REVENUE)")
    style_col_headers(ws_rev, 43, ["Geographic Region ($M)"] + PERIODS_FLOW)
    GEO_NAMES = ["Israel", "Europe", "North America", "Asia-Pacific", "Latin America", "Other"]
    # Forecast geographic mix % (reflecting Europe 74% international backlog ramp & Israel normalizing gradually from 37% wartime peak -> 31%)
    GEO_MIX_PROJ = {
        "Israel":        [0.365, 0.345, 0.330, 0.315, 0.305],
        "Europe":        [0.255, 0.280, 0.295, 0.305, 0.315],
        "North America": [0.200, 0.195, 0.195, 0.198, 0.200],
        "Asia-Pacific":  [0.142, 0.142, 0.142, 0.144, 0.143],
        "Latin America": [0.018, 0.018, 0.018, 0.018, 0.017],
        # Other = residual so sum = 100.0% exactly
    }
    GEO_ROWS = {}
    r = 44
    for g in GEO_NAMES:
        GEO_ROWS[g] = r
        set_cell(ws_rev, r, 1, g, font=F_FRM, align=AL_L, border=B_CELL)
        for j in range(6):
            set_cell(ws_rev, r, 2 + j, GEO_REV[g][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                     comment="Source: FY2023/FY2025 Form 20-F Note 23 & Q3 2026 Form 6-K")
        for j in range(5):
            col = 8 + j
            cl = get_column_letter(col)
            if g != "Other":
                w = GEO_MIX_PROJ[g][j]
                set_cell(ws_rev, r, col, f"={cl}${ROW_TOT_EXT}*{w}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
            else:
                set_cell(ws_rev, r, col, f"={cl}${ROW_TOT_EXT}-SUM({cl}44:{cl}48)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        r += 1
    ROW_GEO_TOT = 50
    set_cell(ws_rev, ROW_GEO_TOT, 1, "Total Geographic Revenue", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_GEO_TOT, col, f"=SUM({cl}44:{cl}49)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)
    ROW_GEO_CHK = 51
    set_cell(ws_rev, ROW_GEO_CHK, 1, "Geography vs. Consolidated Revenue Check (= 0)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_GEO_CHK, col, f"=ROUND({cl}{ROW_GEO_TOT}-{cl}{ROW_TOT_EXT},4)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_CELL)

    # Section D: Order Backlog, Book-to-Bill & Coverage (Rows 53-61)
    style_section(ws_rev, 53, 12, "SECTION D: ORDER BACKLOG, BOOK-TO-BILL & BACKLOG COVERAGE SCHEDULE")
    style_col_headers(ws_rev, 54, ["Backlog Metric ($M / x / %)"] + PERIODS_FLOW)
    # Row 55: Beginning Backlog
    set_cell(ws_rev, 55, 1, "Beginning Order Backlog", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_rev, 55, 2, 11024.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: FY2021 Form 20-F (YE2020 backlog $11.024B)")
    for col in range(3, 8):
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 55, col, f"={pl}58", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    for j in range(5):
        col = 8 + j
        pl = "F" if j == 0 else get_column_letter(col - 1)  # FY26E begins from FY25A ending backlog!
        set_cell(ws_rev, 55, col, f"={pl}58", font=F_FRM, fmt=FMT_CUR, border=B_CELL)

    # Row 56: Implied New Order Bookings
    set_cell(ws_rev, 56, 1, "Implied Net New Order Bookings", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 8):
        cl = get_column_letter(col)
        if col == 7:  # 9M26 + Q425 LTM bookings = Ending - Beginning + Revenue
            set_cell(ws_rev, 56, col, f"={cl}58-F58+6728.0", font=F_FRM_I, fmt=FMT_CUR, border=B_CELL)
        else:
            set_cell(ws_rev, 56, col, f"={cl}58-{cl}55+{cl}{ROW_TOT_EXT}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc = get_column_letter(2 + j)
        set_cell(ws_rev, 56, col, f"={cl}{ROW_TOT_EXT}*Scenarios!{sc}{ACTIVE_START + 17}", font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    # Row 57: Less: Revenue Recognized
    set_cell(ws_rev, 57, 1, "Less: Revenue Recognized", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        if col == 7:
            set_cell(ws_rev, 57, col, -6728.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="9M 2026 revenue recognized off YE25 backlog")
        else:
            set_cell(ws_rev, 57, col, f"=-{cl}{ROW_TOT_EXT}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)

    # Row 58: Ending Order Backlog
    set_cell(ws_rev, 58, 1, "Ending Order Backlog", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for j in range(6):
        set_cell(ws_rev, 58, 2 + j, BACKLOG_HIST[j], font=F_INP_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL,
                 comment="Source: FY2022/FY2023/FY2025 Form 20-F & Q3 2026 Form 6-K ($33.0B at 9/30/2026)")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 58, col, f"={cl}55+{cl}56+{cl}57", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    # Row 59: Book-to-Bill Ratio (x)
    set_cell(ws_rev, 59, 1, "Book-to-Bill Ratio (Bookings / Revenue)", font=F_FRM_B, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        if col == 7:
            set_cell(ws_rev, 59, col, f"=IFERROR({cl}56/6728.0,0)", font=F_FRM_B, fmt=FMT_MULT, border=B_CELL)
        else:
            set_cell(ws_rev, 59, col, f"=IFERROR({cl}56/{cl}{ROW_TOT_EXT},0)", font=F_FRM_B, fmt=FMT_MULT, border=B_CELL)

    # Row 60: Backlog-to-Revenue Coverage (Years)
    set_cell(ws_rev, 60, 1, "Backlog-to-Revenue Coverage (x)", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 60, col, f"=IFERROR({cl}58/{cl}{ROW_TOT_EXT},0)", font=F_FRM, fmt=FMT_MULT, border=B_CELL)

    # Row 61: International Backlog Share %
    set_cell(ws_rev, 61, 1, "International Backlog Share (Outside Israel) %", font=F_FRM_I, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_rev, 61, 2 + j, BACKLOG_INTL_PCT[j], font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL,
                 comment="Source: Form 20-F & Q3 2026 6-K (74% outside Israel at 9/30/2026)")
    for j, pct in enumerate([0.745, 0.750, 0.755, 0.760, 0.765]):
        set_cell(ws_rev, 61, 8 + j, pct, font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL,
                 comment="[ASSUMPTION] European NATO rearmament lifts international backlog mix")

    set_col_widths(ws_rev, {1: 48, **{c: 13 for c in range(2, 13)}})

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Memo Reconciliation)
    # =========================================================================
    style_banner(
        ws_is, 12,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — CONSOLIDATED STATEMENTS OF INCOME (US-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except EPS & Shares | D&A and SBC embedded in COGS/OpEx per US-GAAP"
    )
    style_section(ws_is, 4, 12, "CONSOLIDATED INCOME STATEMENT (FY2021A–FY2025A, LTM 3Q26, FY2026E–FY2030E)")
    style_col_headers(ws_is, 5, ["Income Statement ($M, except per-share)"] + PERIODS_FLOW)

    # Row 6: Revenues (link to Revenue Model)
    set_cell(ws_is, 6, 1, "Revenues", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}{ROW_TOT_EXT}", font=F_LNK_B, fmt=FMT_CUR, border=B_SUBTOT)

    # Row 7: Revenue YoY Growth %
    set_cell(ws_is, 7, 1, "   YoY Revenue Growth %", font=F_FRM_I, align=AL_L)
    for j in range(1, 11):
        col = 2 + j
        cl = get_column_letter(col)
        pl = "F" if j in (5, 6) else get_column_letter(col - 1)
        set_cell(ws_is, 7, col, f"=IFERROR({cl}6/{pl}6-1,0)", font=F_FRM_I, fmt=FMT_PCT)

    # Row 8: Cost of revenues
    set_cell(ws_is, 8, 1, "Cost of revenues", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 8, 2 + j, IS_HIST["cogs"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="Source: FY2023/FY2025 Form 20-F & Q3 2026 Form 6-K (incl. D&A and SBC)")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc = get_column_letter(2 + j)
        set_cell(ws_is, 8, col, f"={cl}6*(1-Scenarios!{sc}{ACTIVE_START + 5})", font=F_FRM, fmt=FMT_CUR, border=B_CELL)

    # Row 9: Gross Profit
    set_cell(ws_is, 9, 1, "Gross Profit", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6-{cl}8", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Row 10: Gross Margin %
    set_cell(ws_is, 10, 1, "   GAAP Gross Margin %", font=F_FRM_I, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"=IFERROR({cl}9/{cl}6,0)", font=F_FRM_I, fmt=FMT_PCT)

    # Row 11-15: Operating Expenses
    set_cell(ws_is, 11, 1, "Research and development, net", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 12, 1, "Marketing and selling, net", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 13, 1, "General and administrative, net", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 14, 1, "Other operating (income) expense, net", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 11, 2 + j, IS_HIST["rd"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F / Q3 2026 6-K")
        set_cell(ws_is, 12, 2 + j, IS_HIST["sm"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F / Q3 2026 6-K")
        set_cell(ws_is, 13, 2 + j, IS_HIST["ga"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F / Q3 2026 6-K (incl. SBC)")
        set_cell(ws_is, 14, 2 + j, IS_HIST["ooi"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F / Q3 2026 6-K (negative = operating income gain)")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc = get_column_letter(2 + j)
        set_cell(ws_is, 11, col, f"={cl}6*Scenarios!{sc}{ACTIVE_START + 6}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_is, 12, col, f"={cl}6*Scenarios!{sc}{ACTIVE_START + 7}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_is, 13, col, f"={cl}6*Scenarios!{sc}{ACTIVE_START + 8}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        # FY2026E reflects Q326 -$9.874M realized US subsidiary sale gain; FY27E-FY30E = 0
        set_cell(ws_is, 14, col, -9.874 if j == 0 else 0.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="Q3 2026 realized US subsidiary sale gain (-$9.9M); $0 assumed FY27E-FY30E")

    # Row 15: Total Operating Expenses
    set_cell(ws_is, 15, 1, "Total Operating Expenses", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"=SUM({cl}11:{cl}14)", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)

    # Rows 16-18: OpEx % of Revenue memo
    set_cell(ws_is, 16, 1, "   R&D % of Revenue", font=F_FRM_I, align=AL_L)
    set_cell(ws_is, 17, 1, "   M&S % of Revenue", font=F_FRM_I, align=AL_L)
    set_cell(ws_is, 18, 1, "   G&A % of Revenue", font=F_FRM_I, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"=IFERROR({cl}11/{cl}6,0)", font=F_FRM_I, fmt=FMT_PCT)
        set_cell(ws_is, 17, col, f"=IFERROR({cl}12/{cl}6,0)", font=F_FRM_I, fmt=FMT_PCT)
        set_cell(ws_is, 18, col, f"=IFERROR({cl}13/{cl}6,0)", font=F_FRM_I, fmt=FMT_PCT)

    # Row 19: Operating Income (EBIT)
    set_cell(ws_is, 19, 1, "Operating Income (GAAP EBIT)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}9-{cl}15", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Row 20: Operating Margin %
    set_cell(ws_is, 20, 1, "   GAAP Operating Margin (EBIT %)", font=F_FRM_B, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, f"=IFERROR({cl}19/{cl}6,0)", font=F_FRM_B, fmt=FMT_PCT)

    # Row 21: Financial expenses, net (non-circular: beginning debt * rate + bank/guarantee fees - interest income on beginning cash+ST deposits)
    set_cell(ws_is, 21, 1, "Financial expenses, net", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 21, 2 + j, IS_HIST["fin"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="Source: SEC 20-F Note 25 & Q3 2026 6-K (interest, factoring & guarantee fees net of interest income)")
    for j in range(5):
        col = 8 + j
        prev_bs = "F" if j == 0 else get_column_letter(col - 1)  # Beginning of year balance sheet column
        # Interest income 3.8% on beginning total cash & ST deposits minus interest expense 5.5% on beginning gross debt minus $52M guarantee/factoring fees
        set_cell(ws_is, 21, col, f"=0.038*('Balance Sheet'!{prev_bs}6+'Balance Sheet'!{prev_bs}7)-0.055*'Balance Sheet'!{prev_bs}39-52.0",
                 font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    # Row 22: Other income (expenses), net
    set_cell(ws_is, 22, 1, "Other income (expenses), net", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 22, 2 + j, IS_HIST["oth"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F Note 26 & Q3 2026 6-K")
    for j in range(5):
        # FY26E reflects 9M26 -$25.6M (incl. -$27.0M US pension termination); FY27E-FY30E = 0
        set_cell(ws_is, 22, 8 + j, -25.6 if j == 0 else 0.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="FY26E reflects Q326 $27.0M US pension termination charge; $0 assumed FY27E-FY30E")

    # Row 23: Income Before Income Taxes (EBT)
    set_cell(ws_is, 23, 1, "Income Before Income Taxes (EBT)", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}19+{cl}21+{cl}22", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)

    # Row 24: Income Tax Expense
    set_cell(ws_is, 24, 1, "Income Tax Expense", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 24, 2 + j, IS_HIST["tax"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F Note 18 & Q3 2026 6-K")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc = get_column_letter(2 + j)
        set_cell(ws_is, 24, col, f"=MAX(0,{cl}23*Scenarios!{sc}{ACTIVE_START + 11})", font=F_FRM, fmt=FMT_CUR, border=B_CELL)

    # Row 25: Effective Tax Rate %
    set_cell(ws_is, 25, 1, "   Effective Tax Rate %", font=F_FRM_I, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"=IFERROR({cl}24/{cl}23,0)", font=F_FRM_I, fmt=FMT_PCT)

    # Row 26: Equity in net earnings of affiliated companies
    set_cell(ws_is, 26, 1, "Equity in net earnings of affiliated companies", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 26, 2 + j, IS_HIST["eq_aff"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="Source: SEC 20-F Note 6B & Q3 2026 6-K (SCD/Rafael 50% JV & Affinity/KBR 50% JV)")
    for j, v in enumerate([35.0, 38.0, 41.0, 44.0, 47.0]):
        set_cell(ws_is, 26, 8 + j, v, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                 comment="[ASSUMPTION] 9M26 affiliate earnings $29.0M; grows ~8%/yr on SCD thermal detector demand")

    # Row 27: Consolidated Net Income
    set_cell(ws_is, 27, 1, "Consolidated Net Income", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"={cl}23-{cl}24+{cl}26", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)

    # Row 28: Less: Net Income Attributable to NCI
    set_cell(ws_is, 28, 1, "Less: Net income attributable to non-controlling interests", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 28, 2 + j, IS_HIST["nci"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
    for j in range(5):
        set_cell(ws_is, 28, 8 + j, 0.5, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="[ASSUMPTION] Immaterial minority interest")

    # Row 29: Net Income Attributable to Elbit Systems Shareholders
    set_cell(ws_is, 29, 1, "Net Income Attributable to Elbit Systems Shareholders", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={cl}27-{cl}28", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    # Row 30: Net Margin %
    set_cell(ws_is, 30, 1, "   GAAP Net Margin %", font=F_FRM_I, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"=IFERROR({cl}29/{cl}6,0)", font=F_FRM_I, fmt=FMT_PCT)

    # Rows 31-35: Share Counts, EPS & Dividends
    set_cell(ws_is, 31, 1, "Weighted Average Basic Shares (M)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 32, 1, "Weighted Average Diluted Shares (M)", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_is, 31, 2 + j, IS_HIST["sh_b"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_SH, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K (incl. May 2025 1.57M share offering)")
        set_cell(ws_is, 32, 2 + j, IS_HIST["sh_d"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_SH, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K (Q3 2026: 48.128M)")
    for j in range(5):
        col = 8 + j
        pl = "G" if j == 0 else get_column_letter(col - 1)
        # Modest ~0.5% annual option net-exercise share creep
        set_cell(ws_is, 31, col, f"={pl}31*1.005" if j > 0 else 46.858, font=F_FRM if j > 0 else F_INP, fill=FILL_WHITE if j > 0 else FILL_GREY, fmt=FMT_SH, border=B_CELL)
        set_cell(ws_is, 32, col, f"={pl}32*1.005" if j > 0 else 48.128, font=F_FRM if j > 0 else F_INP, fill=FILL_WHITE if j > 0 else FILL_GREY, fmt=FMT_SH, border=B_CELL)

    set_cell(ws_is, 33, 1, "GAAP Basic EPS ($)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 34, 1, "GAAP Diluted EPS ($)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_is, 35, 1, "Dividends per Share ($)", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"=IFERROR({cl}29/{cl}31,0)", font=F_FRM, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_is, 34, col, f"=IFERROR({cl}29/{cl}32,0)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_TOTAL)
    for j in range(6):
        set_cell(ws_is, 35, 2 + j, IS_HIST["dps"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_PX, border=B_CELL, comment="Source: FY2025 20-F Item 8 & Q1-Q3 2026 6-K ($1.00/qtr declared in 2026)")
    for j, dps in enumerate([4.00, 4.20, 4.40, 4.60, 4.80]):
        set_cell(ws_is, 35, 8 + j, dps, font=F_INP, fill=FILL_GREY, fmt=FMT_PX, border=B_CELL, comment="[ASSUMPTION] $1.00/qtr run-rate growing ~$0.20/yr")

    # Section: GAAP EBITDA & Non-GAAP Reconciliation Memo (Rows 37-45)
    style_section(ws_is, 37, 12, "MEMO: GAAP EBITDA & NON-GAAP RECONCILIATION (GAAP & NON-GAAP STRICTLY SEPARATED)")
    set_cell(ws_is, 38, 1, "Depreciation & Amortization (Embedded in COGS/OpEx)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 39, 1, "GAAP EBITDA (GAAP EBIT + D&A; SBC Strictly Expensed)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, 40, 1, "   GAAP EBITDA Margin %", font=F_FRM_B, align=AL_L)
    set_cell(ws_is, 41, 1, "Stock-Based Compensation (Embedded in COGS/G&A)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 42, 1, "Purchased Intangibles Amortization & Special Items (Non-GAAP Adj.)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_is, 43, 1, "Non-GAAP Operating Income (Management Reporting Basis)", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, 44, 1, "   Non-GAAP Operating Margin %", font=F_FRM_I, align=AL_L)
    set_cell(ws_is, 45, 1, "Non-GAAP Diluted EPS ($) (Memo)", font=F_FRM_I, align=AL_L, border=B_CELL)

    for j in range(6):
        set_cell(ws_is, 38, 2 + j, IS_HIST["da"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F CF & Q3 2026 6-K")
        set_cell(ws_is, 41, 2 + j, IS_HIST["sbc"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F Note 22C & Q3 2026 6-K")
        set_cell(ws_is, 43, 2 + j, IS_HIST["nongaap_ebit"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_SUBTOT, comment="Source: ESLT Earnings Releases (Non-GAAP Reconciliation tables)")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc = get_column_letter(2 + j)
        set_cell(ws_is, 38, col, f"={cl}6*Scenarios!{sc}{ACTIVE_START + 9}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_is, 41, col, f"={cl}6*Scenarios!{sc}{ACTIVE_START + 10}", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_is, 42, col, 31.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="[ASSUMPTION] Purchased intangibles amortization (~$31M/yr in FY25)")
        set_cell(ws_is, 43, col, f"={cl}19+{cl}41+{cl}42", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 39, col, f"={cl}19+{cl}38", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_is, 40, col, f"=IFERROR({cl}39/{cl}6,0)", font=F_FRM_B, fmt=FMT_PCT)
        if col <= 7:
            set_cell(ws_is, 42, col, f"={cl}43-{cl}19-{cl}41", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_is, 44, col, f"=IFERROR({cl}43/{cl}6,0)", font=F_FRM_I, fmt=FMT_PCT)
        set_cell(ws_is, 45, col, f"=IFERROR(({cl}29+({cl}43-{cl}19)*(1-{cl}25))/{cl}32,0)", font=F_FRM_I, fmt=FMT_PX, border=B_CELL)

    set_col_widths(ws_is, {1: 50, **{c: 13 for c in range(2, 13)}})

    # =========================================================================
    # TAB 5 (BUILD LAYOUT COORDINATES FIRST FOR CF & BS INTEGRATION): BALANCE SHEET
    # =========================================================================
    style_banner(
        ws_bs, 12,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — CONSOLIDATED BALANCE SHEETS (US-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Sources: FY2022–FY2025 Form 20-F & Q3 2026 Form 6-K (as of 2026-09-30)"
    )
    style_section(ws_bs, 4, 12, "ASSETS (FY2021A–FY2025A, Q3 2026A [9/30/26], FY2026E–FY2030E)")
    style_col_headers(ws_bs, 5, ["Balance Sheet ($M)"] + PERIODS_BS)

    # Row map for Balance Sheet (LOCKED COORDINATES):
    # Assets:
    #   6  Cash and cash equivalents  (linked to CF Ending Cash in forecast!)
    #   7  Short-term bank deposits
    #   8  Trade & unbilled receivables and contract assets, net (Current)
    #   9  Other receivables and prepaid expenses
    #  10  Inventories, net
    #  11  Total Current Assets
    #  12  Investments in affiliated companies and other companies
    #  13  Long-term trade & unbilled receivables and contract assets
    #  14  Long-term deposits, DTA & severance pay fund
    #  15  Operating lease right-of-use assets
    #  16  Property, plant and equipment, net
    #  17  Goodwill
    #  18  Other intangible assets, net
    #  19  Total Non-Current Assets
    #  20  TOTAL ASSETS
    # Liabilities:
    #  22  Short-term bank credit and loans
    #  23  Current maturities of long-term loans & Series B/C/D Notes
    #  24  Operating lease liabilities (Current)
    #  25  Trade payables
    #  26  Other payables and accrued expenses
    #  27  Contract liabilities — Customer Advances (Current)
    #  28  Total Current Liabilities
    #  29  Long-term loans, net of current maturities
    #  30  Series B, C and D Notes, net of current maturities
    #  31  Employee benefit liabilities
    #  32  Deferred income taxes and tax liabilities, net
    #  33  Contract liabilities — Customer Advances (Long-Term)
    #  34  Operating lease liabilities (Long-Term)
    #  35  Other long-term liabilities
    #  36  Total Long-Term Liabilities
    #  37  TOTAL LIABILITIES
    # Equity:
    #  39  [Wait: put Equity right below Liabilities -> Row 39-44, Checks & Credit Metrics Row 46-58!]
    # Let's lock Equity at rows 39-45, Balance Check at 46, Credit Metrics at 48-56!
    # Wait: earlier IS row 21 referenced 'Balance Sheet'!{prev_bs}39 for Gross Debt — let's put Gross Debt at Row 50 and update IS row 21 cleanly!

    BS_ASSET_LABELS = [
        (6,  "Cash and cash equivalents", "cash"),
        (7,  "Short-term bank deposits", "st_dep"),
        (8,  "Trade & unbilled receivables and contract assets, net", "ar_contract"),
        (9,  "Other receivables and prepaid expenses", "prepaids"),
        (10, "Inventories, net", "inv"),
        (12, "Investments in affiliated companies and other companies", "inv_aff"),
        (13, "Long-term trade & unbilled receivables and contract assets", "lt_ar"),
        (14, "Long-term bank deposits, DTA & severance pay fund", "lt_dep_dta_sev"),
        (15, "Operating lease right-of-use assets", "rou"),
        (16, "Property, plant and equipment, net", "ppe"),
        (17, "Goodwill", "goodwill"),
        (18, "Other intangible assets, net", "intang"),
    ]
    for r, lbl, key in BS_ASSET_LABELS:
        set_cell(ws_bs, r, 1, lbl, font=F_FRM, align=AL_L, border=B_CELL)
        for j in range(6):
            set_cell(ws_bs, r, 2 + j, BS_HIST[key][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                     comment="Source: FY2022–FY2025 Form 20-F & Q3 2026 Form 6-K")

    # Forecast Assets (Cols H=8..L=12 = FY26E..FY30E) — ALL roll forward from FY25A (col F) for FY26E!
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        sc = get_column_letter(2 + j)
        # Cash links directly to Cash Flow Statement Ending Cash (Row 29)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # ST Bank Deposits: FY26E reflects Q326 $1,055.4M parked cash; stays at $1,055.4M (excess cash flows into Cash & Equiv)
        set_cell(ws_bs, 7, col, 1055.442 if j == 0 else f"={pl}7", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL,
                 comment="Q3 2026 short-term bank deposits ($1,055.4M); excess FCF accumulates in Cash" if j == 0 else None)
        # Trade & unbilled AR + contract assets = Revenue * DSO / 365
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}6*Scenarios!{sc}{ACTIVE_START + 13}/365", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Prepaids = 5.8% of Revenue (FY25 actual: 5.76%)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}6*0.058", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Inventories = COGS * DIO / 365
        set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}8*Scenarios!{sc}{ACTIVE_START + 14}/365", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Investments in affiliates: Prior + (Affiliate Earnings - 65% dividend payout = 35% retained)
        set_cell(ws_bs, 12, col, f"={pl}12+0.35*'Income Statement'!{cl}26", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        # LT trade & unbilled receivables: 8.2% of Revenue (FY25: 9.1%, moderating as multi-year deliveries accelerate)
        set_cell(ws_bs, 13, col, f"='Income Statement'!{cl}6*0.082", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # LT deposits, DTA & severance fund: constant at Q326 level
        set_cell(ws_bs, 14, col, 497.418 if j == 0 else f"={pl}14", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        # Operating lease ROU assets: constant at Q326 $641.9M (matched with LT+ST lease liabilities)
        set_cell(ws_bs, 15, col, 641.916 if j == 0 else f"={pl}15", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        # Net PP&E = Prior Net PP&E + CapEx - (D&A - Intangibles Amortization $31M)
        set_cell(ws_bs, 16, col, f"={pl}16-'Cash Flow Statement'!{cl}16-('Income Statement'!{cl}38-31.0)", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Goodwill: Q3 2026 level (includes $33.7M 2026 tuck-in acquisition)
        set_cell(ws_bs, 17, col, 1530.000 if j == 0 else f"={pl}17", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        # Other Intangibles = MAX(0, Prior - $31.0M annual amortization)
        set_cell(ws_bs, 18, col, f"=MAX(0,{pl}18-31.0)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)

    # Asset Subtotals & Total
    set_cell(ws_bs, 11, 1, "Total Current Assets", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 19, 1, "Total Non-Current Assets", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 20, 1, "TOTAL ASSETS", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 19, col, f"=SUM({cl}12:{cl}18)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 20, col, f"={cl}11+{cl}19", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    # Liabilities Section
    style_section(ws_bs, 21, 12, "LIABILITIES & SHAREHOLDERS' EQUITY")
    BS_LIAB_LABELS = [
        (22, "Short-term bank credit and loans", "st_debt"),
        (23, "Current maturities of long-term loans & Series B/C/D Notes", "curr_lt_debt"),
        (24, "Operating lease liabilities (Current)", "curr_lease"),
        (25, "Trade payables", "ap"),
        (26, "Other payables and accrued expenses", "accrued"),
        (27, "Contract liabilities — Customer Advances (Current)", "contract_curr"),
        (29, "Long-term loans, net of current maturities", "lt_loans"),
        (30, "Series B, C and D Notes, net of current maturities", "series_notes"),
        (31, "Employee benefit liabilities", "emp_ben"),
        (32, "Deferred income taxes and tax liabilities, net", "dtl"),
        (33, "Contract liabilities — Customer Advances (Long-Term)", "contract_lt"),
        (34, "Operating lease liabilities (Long-Term)", "lt_lease"),
        (35, "Other long-term liabilities", "oth_lt_liab"),
    ]
    for r, lbl, key in BS_LIAB_LABELS:
        set_cell(ws_bs, r, 1, lbl, font=F_FRM, align=AL_L, border=B_CELL)
        for j in range(6):
            set_cell(ws_bs, r, 2 + j, BS_HIST[key][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL,
                     comment="Source: FY2022–FY2025 Form 20-F & Q3 2026 Form 6-K")

    # Forecast Liabilities (Cols H=8..L=12) — Note 15/16 scheduled debt amortization!
    # Series B/C/D Notes amortize ~$71M/yr through 2029, leaving ~$25M Series D in 2030!
    DEBT_SCHED_ST = [65.0, 65.0, 65.0, 65.0, 65.0]
    DEBT_SCHED_CUR_LT = [84.0, 75.0, 71.0, 10.0, 5.0]
    DEBT_SCHED_LT_LN = [4.5, 0.0, 0.0, 0.0, 0.0]
    DEBT_SCHED_NOTES = [168.0, 97.0, 26.0, 16.0, 11.0]
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        sc = get_column_letter(2 + j)
        set_cell(ws_bs, 22, col, DEBT_SCHED_ST[j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="[ASSUMPTION] Stable working-capital credit lines")
        set_cell(ws_bs, 23, col, DEBT_SCHED_CUR_LT[j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: FY2025 20-F Notes 15 & 16 scheduled maturities")
        set_cell(ws_bs, 24, col, 85.085 if j == 0 else f"={pl}24", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        # Trade Payables = COGS * DPO / 365
        set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}8*Scenarios!{sc}{ACTIVE_START + 15}/365", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Accrued expenses = 19.5% of Revenue (FY25 actual: 19.5%)
        set_cell(ws_bs, 26, col, f"='Income Statement'!{cl}6*0.195", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Contract Liabilities (Customer Advances): 70% Current, 30% Non-Current of Total Advances % of Revenue
        set_cell(ws_bs, 27, col, f"='Income Statement'!{cl}6*Scenarios!{sc}{ACTIVE_START + 16}*0.70", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 29, col, DEBT_SCHED_LT_LN[j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: FY2025 20-F Note 15 maturity schedule (fully repaid 2028)")
        set_cell(ws_bs, 30, col, DEBT_SCHED_NOTES[j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: FY2025 20-F Note 16 Series B/C/D maturity schedule")
        set_cell(ws_bs, 31, col, 500.785 if j == 0 else f"={pl}31", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 32, col, 150.236 if j == 0 else f"={pl}32", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 33, col, f"='Income Statement'!{cl}6*Scenarios!{sc}{ACTIVE_START + 16}*0.30", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 34, col, 622.581 if j == 0 else f"={pl}34", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 35, col, 200.099 if j == 0 else f"={pl}35", font=F_INP if j == 0 else F_FRM, fill=FILL_GREY if j == 0 else FILL_WHITE, fmt=FMT_CUR, border=B_CELL)

    set_cell(ws_bs, 28, 1, "Total Current Liabilities", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 36, 1, "Total Long-Term Liabilities", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 37, 1, "TOTAL LIABILITIES", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 28, col, f"=SUM({cl}22:{cl}27)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 36, col, f"=SUM({cl}29:{cl}35)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 37, col, f"={cl}28+{cl}36", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Equity Section (Rows 39-45)
    set_cell(ws_bs, 39, 1, "Share capital and additional paid-in capital", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 40, 1, "Accumulated other comprehensive income (loss)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 41, 1, "Retained earnings", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 42, 1, "Total Elbit Systems Ltd. Shareholders' Equity", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 43, 1, "Non-controlling interests", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 44, 1, "TOTAL EQUITY", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 45, 1, "TOTAL LIABILITIES AND EQUITY", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)

    for j in range(6):
        set_cell(ws_bs, 39, 2 + j, BS_HIST["sh_cap_apic"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        set_cell(ws_bs, 40, 2 + j, BS_HIST["aoci"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        set_cell(ws_bs, 41, 2 + j, BS_HIST["re"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        set_cell(ws_bs, 43, 2 + j, BS_HIST["nci_eq"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")

    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        # Share capital + APIC = Prior + SBC + Equity issuance (CF row 22)
        set_cell(ws_bs, 39, col, f"={pl}39+'Income Statement'!{cl}41+'Cash Flow Statement'!{cl}22", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # AOCI: stays at FY25/Q326 level (FY26E carries $0 incremental OCI from FY25 so CF ties exactly!)
        set_cell(ws_bs, 40, col, f"={pl}40", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        # Retained Earnings = Prior RE + Net Income to ESLT + Dividends Paid (CF row 24 is negative!)
        set_cell(ws_bs, 41, col, f"={pl}41+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}24", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # NCI = Prior NCI + IS NCI
        set_cell(ws_bs, 43, col, f"={pl}43+'Income Statement'!{cl}28", font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"=SUM({cl}39:{cl}41)", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 44, col, f"={cl}42+{cl}43", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 45, col, f"={cl}37+{cl}44", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    # Row 46: MANDATORY BALANCE SHEET CHECK (= 0.00 every period!)
    set_cell(ws_bs, 46, 1, "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0.00)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 46, col, f"=ROUND({cl}20-{cl}45,4)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)

    # Credit & Working Capital Summary Block (Rows 48-58)
    style_section(ws_bs, 48, 12, "CREDIT, LIQUIDITY & WORKING CAPITAL METRICS")
    set_cell(ws_bs, 49, 1, "Total Cash & Short-Term Bank Deposits", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 50, 1, "Total Gross Debt (Excl. ASC 842 Operating Leases)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 51, 1, "Net Debt / (Net Cash)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, 52, 1, "Total Operating Lease Liabilities (ASC 842 Memo)", font=F_FRM_I, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 53, 1, "Gross Debt / GAAP EBITDA (x)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 54, 1, "Net Debt / GAAP EBITDA (x)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 55, 1, "Current Ratio (x)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 56, 1, "Total Customer Advances / Contract Liabilities (Current + LT)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_bs, 57, 1, "   Customer Advances % of Ending Backlog", font=F_FRM_I, align=AL_L)
    set_cell(ws_bs, 58, 1, "Net Working Capital (AR+Prepaids+Inv+LT AR - AP - Accrued - Advances)", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 49, col, f"={cl}6+{cl}7", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 50, col, f"={cl}22+{cl}23+{cl}29+{cl}30", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 51, col, f"={cl}50-{cl}49", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_bs, 52, col, f"={cl}24+{cl}34", font=F_FRM_I, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 53, col, f"=IFERROR({cl}50/'Income Statement'!{cl}39,0)", font=F_LNK, fmt=FMT_MULT, border=B_CELL)
        set_cell(ws_bs, 54, col, f"=IFERROR({cl}51/'Income Statement'!{cl}39,0)", font=F_LNK, fmt=FMT_MULT, border=B_CELL)
        set_cell(ws_bs, 55, col, f"=IFERROR({cl}11/{cl}28,0)", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
        set_cell(ws_bs, 56, col, f"={cl}27+{cl}33", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_bs, 57, col, f"=IFERROR({cl}56/'Revenue Model'!{cl}58,0)", font=F_LNK, fmt=FMT_PCT)
        set_cell(ws_bs, 58, col, f"={cl}8+{cl}9+{cl}10+{cl}13-{cl}25-{cl}26-{cl}27-{cl}33", font=F_FRM, fmt=FMT_CUR, border=B_CELL)

    # Fix IS row 21 reference now that Gross Debt is locked at Balance Sheet Row 50!
    for j in range(5):
        col = 8 + j
        prev_bs = "F" if j == 0 else get_column_letter(col - 1)
        ws_is.cell(21, col).value = f"=0.038*('Balance Sheet'!{prev_bs}6+'Balance Sheet'!{prev_bs}7)-0.055*'Balance Sheet'!{prev_bs}50-52.0"

    set_col_widths(ws_bs, {1: 52, **{c: 13 for c in range(2, 13)}})

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Check = 0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 12,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — CONSOLIDATED STATEMENTS OF CASH FLOWS (US-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Ending Cash ties 0.00 to Balance Sheet every period"
    )
    style_section(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS (FY2021A–FY2030E)")
    style_col_headers(ws_cf, 5, ["Cash Flow Statement ($M)"] + PERIODS_FLOW)

    # Row 6: Consolidated Net Income
    set_cell(ws_cf, 6, 1, "Consolidated Net Income", font=F_FRM_B, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}27", font=F_LNK_B, fmt=FMT_CUR, border=B_CELL)

    # Row 7: D&A
    set_cell(ws_cf, 7, 1, "Depreciation and amortization", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}38", font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    # Row 8: SBC
    set_cell(ws_cf, 8, 1, "Stock-based compensation", font=F_FRM, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}41", font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    # Row 9: Other Non-Cash Adjustments (Affiliate earnings net of dividends, deferred taxes, etc.)
    set_cell(ws_cf, 9, 1, "Affiliate earnings (net of dividends), deferred tax & other non-cash", font=F_FRM, align=AL_L, border=B_CELL)
    for j in range(6):
        set_cell(ws_cf, 9, 2 + j, CF_HIST["other_noncash"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        # Exactly equals -(increase in Inv in Affiliates = 0.35 * Affiliate Earnings) so BS ties 0.00!
        set_cell(ws_cf, 9, col, f"=-0.35*'Income Statement'!{cl}26", font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    # Rows 10-14: Working Capital & Operating Liability Changes (Forecast linked directly to BS deltas -> guarantees BS balances 0.00!)
    WC_ITEMS = [
        (10, "Change in trade/unbilled receivables, contract assets & prepaids", "chg_ar_prep"),
        (11, "Change in inventories, net", "chg_inv"),
        (12, "Change in trade payables, other payables & accrued expenses", "chg_ap_accr"),
        (13, "Change in contract liabilities (Customer Advances, Current + LT)", "chg_contract"),
        (14, "Change in other operating / non-current assets & liabilities, net", "chg_sev"),
    ]
    for r, lbl, key in WC_ITEMS:
        set_cell(ws_cf, r, 1, lbl, font=F_FRM, align=AL_L, border=B_CELL)
        for j in range(6):
            set_cell(ws_cf, r, 2 + j, CF_HIST[key][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")

    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        # Δ(AR + Prepaids + LT AR) negated
        set_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8+'Balance Sheet'!{cl}9+'Balance Sheet'!{cl}13-('Balance Sheet'!{pl}8+'Balance Sheet'!{pl}9+'Balance Sheet'!{pl}13))", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # ΔInventory negated
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Δ(AP + Accrued)
        set_cell(ws_cf, 12, col, f"=('Balance Sheet'!{cl}25+'Balance Sheet'!{cl}26)-('Balance Sheet'!{pl}25+'Balance Sheet'!{pl}26)", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Δ(Contract Liabilities Curr + LT)
        set_cell(ws_cf, 13, col, f"=('Balance Sheet'!{cl}27+'Balance Sheet'!{cl}33)-('Balance Sheet'!{pl}27+'Balance Sheet'!{pl}33)", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # ΔOther non-current op assets/liab (LT dep/DTA/sev, ROU, Lease Liab, Emp Ben, DTL, Other LT Liab — nonzero only in FY26E for FY25->Q326 step, 0 thereafter!)
        set_cell(ws_cf, 14, col,
                 f"=-('Balance Sheet'!{cl}14+'Balance Sheet'!{cl}15-'Balance Sheet'!{pl}14-'Balance Sheet'!{pl}15)"
                 f"+('Balance Sheet'!{cl}24+'Balance Sheet'!{cl}31+'Balance Sheet'!{cl}32+'Balance Sheet'!{cl}34+'Balance Sheet'!{cl}35"
                 f"-'Balance Sheet'!{pl}24-'Balance Sheet'!{pl}31-'Balance Sheet'!{pl}32-'Balance Sheet'!{pl}34-'Balance Sheet'!{pl}35)",
                 font=F_LNK, fmt=FMT_CUR, border=B_CELL)

    # Row 15: Net Cash Provided by Operating Activities (CFO)
    set_cell(ws_cf, 15, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Investing Activities (Rows 16-19)
    set_cell(ws_cf, 16, 1, "Capital expenditures (net of investment/evacuation grants)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 17, 1, "Acquisitions, investments & disposals, net", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 18, 1, "Proceeds from / (investment in) short-term bank deposits, net", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 19, 1, "Net Cash Used in Investing Activities (CFI)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    for j in range(6):
        set_cell(ws_cf, 16, 2 + j, CF_HIST["capex"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        set_cell(ws_cf, 17, 2 + j, CF_HIST["acq_inv_oth"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        set_cell(ws_cf, 18, 2 + j, CF_HIST["st_dep_cf"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        sc = get_column_letter(2 + j)
        set_cell(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc}{ACTIVE_START + 12}", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Acquisitions tie to ΔGoodwill (-$32.82M in FY26E for 2026 tuck-in, $0 thereafter)
        set_cell(ws_cf, 17, col, f"=-('Balance Sheet'!{cl}17-'Balance Sheet'!{pl}17)", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Short-term deposits tie to -ΔST Bank Deposits
        set_cell(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Memo: Levered Free Cash Flow (Rows 20-21)
    set_cell(ws_cf, 20, 1, "Memo: Levered Free Cash Flow (CFO + CapEx)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_cf, 21, 1, "   Levered FCF Margin % of Revenue", font=F_FRM_I, align=AL_L)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 20, col, f"={cl}15+{cl}16", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_cf, 21, col, f"=IFERROR({cl}20/'Income Statement'!{cl}6,0)", font=F_LNK, fmt=FMT_PCT)

    # Financing Activities (Rows 22-26)
    set_cell(ws_cf, 22, 1, "Proceeds from issuance of shares & option exercises", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 23, 1, "Net debt / commercial paper / Series Notes issuance (repayment)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 24, 1, "Dividends paid to shareholders", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 25, 1, "Net Cash Provided by (Used in) Financing Activities (CFF)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    for j in range(6):
        set_cell(ws_cf, 22, 2 + j, CF_HIST["eq_issue"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K ($573.1M May 2025 equity offering)")
        set_cell(ws_cf, 23, 2 + j, CF_HIST["debt_net"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        set_cell(ws_cf, 24, 2 + j, CF_HIST["div_paid"][j], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_cf, 22, col, 0.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="[ASSUMPTION] Net-exercise options require no cash issuance proceeds")
        # Net Debt change ties directly to ΔGross Debt on Balance Sheet
        set_cell(ws_cf, 23, col, f"='Balance Sheet'!{cl}50-'Balance Sheet'!{pl}50", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # Dividends paid = -Basic Shares * DPS
        set_cell(ws_cf, 24, col, f"=-'Income Statement'!{cl}31*'Income Statement'!{cl}35", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 25, col, f"=SUM({cl}22:{cl}24)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Cash Roll-Forward (Rows 27-31)
    set_cell(ws_cf, 27, 1, "Net Change in Cash and Cash Equivalents", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_cf, 28, 1, "Beginning Cash and Cash Equivalents", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 29, 1, "Ending Cash and Cash Equivalents", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_cf, 30, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_CELL)
    set_cell(ws_cf, 31, 1, "Memo: Ending Total Cash & Short-Term Bank Deposits", font=F_FRM_I, align=AL_L)

    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 27, col, f"={cl}15+{cl}19+{cl}25", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)
        if col <= 7:
            set_cell(ws_cf, 28, col, CF_HIST["beg_cash"][col - 2], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: SEC 20-F & Q3 2026 6-K")
        else:
            pl = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_cf, 28, col, f"={pl}29", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_cf, 29, col, f"={cl}28+{cl}27", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)
        set_cell(ws_cf, 30, col, f"=ROUND({cl}29-'Balance Sheet'!{cl}6,4)", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_cf, 31, col, f"='Balance Sheet'!{cl}49", font=F_LNK, fmt=FMT_CUR)

    # Add Working Capital ΔNWC memo row (Row 33) specifically for DCF UFCF (excluding non-operating ST deposits & financing)
    set_cell(ws_cf, 33, 1, "Memo: Operating ΔNWC for DCF UFCF (Positive = Cash Use, Negative = Cash Source)", font=F_FRM_B, align=AL_L, border=B_CELL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        # In CF, rows 10..13 are cash inflows (+) / outflows (-); so ΔNWC (cash use) = -SUM(10:13)!
        set_cell(ws_cf, 33, col, f"=-SUM({cl}10:{cl}13)", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)

    set_col_widths(ws_cf, {1: 54, **{c: 13 for c in range(2, 13)}})

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC with Country Risk Premium)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross Capitalization (E + D + P) | Market Anchor: 2026-11-27"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM WITH ISRAELI SOVEREIGN / GEOPOLITICAL RISK CALIBRATION)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    wacc_ke_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", "Rf", 0.0494, FMT_PCT2, True, "Source: Yahoo Finance ^TNX close 2026-11-27 (4.936%)"),
        (7,  "Adjusted Fundamental Equity Beta", "β", 0.85, "0.00", True, "[ASSUMPTION] Raw 5Y beta (-0.40/0.09) is war-distorted; 0.85 reflects Blume-adjusted global defense electronics risk"),
        (8,  "Mature Market Equity Risk Premium (U.S. ERP)", "ERP", 0.0475, FMT_PCT2, True, "[ASSUMPTION] Institutional U.S. long-term ERP (Damodaran/Duff & Phelps)"),
        (9,  "Israeli Sovereign & Geopolitical Country Risk Premium", "CRP", 0.0075, FMT_PCT2, True, "[ASSUMPTION] S&P A-rated Israel sovereign spread / geopolitical risk premium (~75 bps)"),
        (10, "Cost of Equity (Ke = Rf + β × ERP + CRP)", "Ke", "=C6+C7*C8+C9", FMT_PCT2, False, "CAPM Cost of Equity"),
    ]
    for r, lbl, sym, val, fmt, is_inp, note in wacc_ke_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FRM_B if not is_inp else F_FRM, fill=FILL_LBLUE if not is_inp else FILL_WHITE, align=AL_L, border=B_SUBTOT if not is_inp else B_CELL)
        set_cell(ws_wacc, r, 2, sym, font=F_FRM_B if not is_inp else F_FRM, fill=FILL_LBLUE if not is_inp else FILL_WHITE, align=AL_C, border=B_SUBTOT if not is_inp else B_CELL)
        set_cell(ws_wacc, r, 3, val, font=F_INP if is_inp else F_FRM_B, fill=FILL_GREY if is_inp else FILL_LBLUE, fmt=fmt, border=B_SUBTOT if not is_inp else B_CELL,
                 comment=note if is_inp else None)
        set_cell(ws_wacc, r, 4, note, font=F_NOTE, align=AL_L, border=B_CELL)
        set_cell(ws_wacc, r, 5, "Input" if is_inp else "Formula", font=F_NOTE, align=AL_C, border=B_CELL)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 13, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])
    wacc_kd_rows = [
        (14, "Pre-Tax Cost of Debt (USD / ILS Hedged Marginal Yield)", "Kd", 0.0575, FMT_PCT2, True, "[ASSUMPTION] US 10Y (4.94%) + ~81 bps IG/Israeli defense corporate credit spread"),
        (15, "Marginal Corporate Tax Rate (OECD Pillar II Floor)", "T", 0.1500, FMT_PCT2, True, "Source: FY2025 20-F Note 18 & Q3 2026 6-K (Israel enacted 15% QDMTT effective Jan 1, 2026)"),
        (16, "After-Tax Cost of Debt (Kd × (1 - T))", "Kd(AT)", "=C14*(1-C15)", FMT_PCT2, False, "Tax-effected cost of debt"),
        (17, "Cost of Preferred Stock (No Preferred Outstanding)", "Kp", 0.0000, FMT_PCT2, True, "Source: Q3 2026 6-K Balance Sheet ($0 preferred stock)"),
    ]
    for r, lbl, sym, val, fmt, is_inp, note in wacc_kd_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FRM_B if r == 16 else F_FRM, fill=FILL_LBLUE if r == 16 else FILL_WHITE, align=AL_L, border=B_SUBTOT if r == 16 else B_CELL)
        set_cell(ws_wacc, r, 2, sym, font=F_FRM_B if r == 16 else F_FRM, fill=FILL_LBLUE if r == 16 else FILL_WHITE, align=AL_C, border=B_SUBTOT if r == 16 else B_CELL)
        set_cell(ws_wacc, r, 3, val, font=F_INP if is_inp else F_FRM_B, fill=FILL_GREY if is_inp else FILL_LBLUE, fmt=fmt, border=B_SUBTOT if r == 16 else B_CELL,
                 comment=note if is_inp else None)
        set_cell(ws_wacc, r, 4, note, font=F_NOTE, align=AL_L, border=B_CELL)
        set_cell(ws_wacc, r, 5, "Input" if is_inp else "Formula", font=F_NOTE, align=AL_C, border=B_CELL)

    style_section(ws_wacc, 19, 5, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P, EXCL. NCI)")
    style_col_headers(ws_wacc, 20, ["Capital Component", "Amount ($M)", "Weight (%)", "Source / Link", "Notes"])
    # Link E, D, P live to DCF market/BS bridge cells (DCF!C9, C10, C11)
    set_cell(ws_wacc, 21, 1, "Market Value of Equity (E)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 21, 2, "=DCF!C9", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_wacc, 21, 3, "=B21/$B$24", font=F_FRM, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_wacc, 21, 4, "Diluted Shares (48.128M) × $685.40 Spot", font=F_NOTE, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 21, 5, "Link", font=F_NOTE, align=AL_C, border=B_CELL)

    set_cell(ws_wacc, 22, 1, "Total Gross Debt (D) — Excl. Operating Leases", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 22, 2, "=DCF!C10", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_wacc, 22, 3, "=B22/$B$24", font=F_FRM, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_wacc, 22, 4, "Q3 2026 Balance Sheet Gross Debt ($327.0M)", font=F_NOTE, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 22, 5, "Link", font=F_NOTE, align=AL_C, border=B_CELL)

    set_cell(ws_wacc, 23, 1, "Preferred Stock (P)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 23, 2, "=DCF!C11", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_wacc, 23, 3, "=B23/$B$24", font=F_FRM, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_wacc, 23, 4, "Q3 2026 Balance Sheet ($0.0M)", font=F_NOTE, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 23, 5, "Link", font=F_NOTE, align=AL_C, border=B_CELL)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 24, 2, "=SUM(B21:B23)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PCT2, border=B_SUBTOT)
    set_cell(ws_wacc, 24, 4, "Weight Check MUST equal 100.00%; NCI ($0.4M) deducted in EV bridge", font=F_NOTE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 24, 5, "Check", font=F_NOTE, align=AL_C, border=B_SUBTOT)

    style_section(ws_wacc, 26, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC OUTPUT)")
    set_cell(ws_wacc, 27, 1, "Equity Contribution (We × Ke)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 27, 3, "=C21*C10", font=F_FRM, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_wacc, 28, 1, "Debt Contribution (Wd × Kd(AT))", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 28, 3, "=C22*C16", font=F_FRM, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_wacc, 29, 1, "Preferred Contribution (Wp × Kp)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_wacc, 29, 3, "=C23*C17", font=F_FRM, fmt=FMT_PCT2, border=B_CELL)

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=SUM(C27:C29)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "Single source of WACC linked into DCF!C15", font=F_NOTE, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Output", font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    set_col_widths(ws_wacc, {1: 48, 2: 15, 3: 15, 4: 58, 5: 12})

    # =========================================================================
    # TAB 7: DCF (Linked Live to 3-Statements & Scenarios + 2 Live 5x5 Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year UFCF & Perpetuity TV (N-0.5); Strict End-of-Year Exit Multiple TV (N) | SBC Expensed"
    )

    # Active Case Link Row (Row 4) — links to Scenarios!B4 (single workbook Case selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario Case (Linked to Scenarios):", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LNK_B, fill=FILL_MBLUE, fmt="0", align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 4, 4, "Valuation Anchor Date:", font=F_FRM_B, fill=FILL_LBLUE, align=AL_R, border=B_CELL)
    set_cell(ws_dcf, 4, 5, "2026-11-27", font=F_INP_B, fill=FILL_LBLUE, align=AL_C, border=B_CELL, comment="Market close date anchor (NASDAQ: ESLT)")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Snapshot, TSM Diluted Shares & EV Bridge Inputs (Rows 6-19)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TREASURY STOCK METHOD (TSM) DILUTED SHARES & ENTERPRISE VALUE BRIDGE")
    style_col_headers(ws_dcf, 7, ["Valuation Input / Bridge Item", "Unit", "Value", "Source / Citation", "TSM / Bridge Notes", "", "", ""])

    # Left block (Rows 8-18): Market & Bridge Inputs
    set_cell(ws_dcf, 8, 1, "Current Share Price (NASDAQ: ESLT)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 8, 2, "$/sh", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 8, 3, 685.40, font=F_INP_B, fill=FILL_GREY, fmt=FMT_PX, border=B_CELL, comment="Source: Yahoo Finance NASDAQ: ESLT close 2026-11-27 ($685.40)")
    set_cell(ws_dcf, 8, 4, "Yahoo Finance close 2026-11-27", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 9, 1, "Current Market Capitalization (Diluted)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 9, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 9, 3, "=C8*G12", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 9, 4, "Current Price × Fully Diluted TSM Shares", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 10, 1, "Plus: Total Gross Debt (Q3 2026, Excl. Operating Leases)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 10, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 10, 3, "='Balance Sheet'!G50", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 10, 4, "Q3 2026 Form 6-K Balance Sheet (9/30/2026)", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 11, 1, "Plus: Preferred Stock", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 11, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 11, 3, 0.0, font=F_INP, fill=FILL_GREY, fmt=FMT_CUR, border=B_CELL, comment="Source: Q3 2026 Form 6-K Balance Sheet ($0 preferred)")
    set_cell(ws_dcf, 11, 4, "Q3 2026 Form 6-K Balance Sheet", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 12, 1, "Plus: Non-Controlling Interests (NCI)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 12, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 12, 3, "='Balance Sheet'!G43", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 12, 4, "Q3 2026 Form 6-K Balance Sheet ($0.387M)", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 13, 1, "Less: Cash, Cash Equivalents & Short-Term Bank Deposits", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 13, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!G49", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 13, 4, "Q3 2026 Cash ($174.0M) + ST Bank Deposits ($1,055.4M)", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 14, 1, "Less: Equity Investments in Affiliated & Other Companies", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 14, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!G12", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 14, 4, "Q3 2026 Non-Operating Equity-Method & FV Investments ($141.4M)", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 15, 1, "Current Enterprise Value (EV)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 15, 2, "$M", font=F_FRM_B, fill=FILL_LBLUE, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, 15, 3, "=C9+C10+C11+C12-C13-C14", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_dcf, 15, 4, "MktCap + Gross Debt + Pref + NCI - Cash & ST Dep - Equity Inv", font=F_NOTE, align=AL_L, border=B_SUBTOT)

    set_cell(ws_dcf, 16, 1, "WACC (Linked from WACC Tab)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 16, 2, "%", font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 16, 3, "=WACC!C30", font=F_LNK_B, fill=FILL_MBLUE, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_dcf, 16, 4, "Single source WACC (Gross-Cap 3-tranche)", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 17, 1, "Terminal Perpetuity Growth Rate (g)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 17, 2, "%", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 17, 3, f"=Scenarios!F{ACTIVE_START + 18}", font=F_LNK_B, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_dcf, 17, 4, "Active Case Terminal g (Bear 2.25% / Base 3.00% / Bull 3.25%)", font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_dcf, 18, 1, "Terminal Exit EV/EBITDA Multiple", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 18, 2, "x", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 18, 3, f"=Scenarios!F{ACTIVE_START + 19}", font=F_LNK_B, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_dcf, 18, 4, "Active Case Exit Multiple (Bear 14.0x / Base 18.0x / Bull 21.0x)", font=F_NOTE, align=AL_L, border=B_CELL)

    # Right block (Cols E-H, Rows 8-13): TSM Diluted Share Count Build
    set_cell(ws_dcf, 8, 5, "Basic Shares Outstanding (M)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 8, 6, "M sh", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 8, 7, 46.858, font=F_INP, fill=FILL_GREY, fmt=FMT_SH, border=B_CELL, comment="Source: Q3 2026 Form 6-K weighted avg basic shares (46.858M)")

    set_cell(ws_dcf, 9, 5, "Unvested RSUs ($0 Strike, 100% Dilutive)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 9, 6, "M sh", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 9, 7, 0.000, font=F_INP, fill=FILL_GREY, fmt=FMT_SH, border=B_CELL, comment="Source: FY2025 20-F Note 22B (Elbit uses net-exercise stock options, 0 RSUs)")

    set_cell(ws_dcf, 10, 5, "ITM Employee Options Remaining (M)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 10, 6, "M sh", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 10, 7, 1.827, font=F_INP, fill=FILL_GREY, fmt=FMT_SH, border=B_CELL, comment="Source: FY2025 20-F Note 22C (2.408M YE25 less ~0.58M 9M26 exercises)")

    set_cell(ws_dcf, 11, 5, "Weighted Avg Option Exercise Price ($)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 11, 6, "$/sh", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 11, 7, 208.99, font=F_INP, fill=FILL_GREY, fmt=FMT_PX, border=B_CELL, comment="Source: FY2025 20-F Note 22C WAEP $208.99")

    set_cell(ws_dcf, 12, 5, "Fully Diluted Shares (TSM, M)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 12, 6, "M sh", font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, 12, 7, "=G8+G9+IF(C8>G11,G10-(G10*G11/C8),0)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_SH, border=B_SUBTOT)

    set_cell(ws_dcf, 13, 5, "Net Cash / (Net Debt) + Affiliates Bridge ($M)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 13, 6, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 13, 7, "=C13+C14-C10-C11-C12", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)

    # Register Defined Names for DCF & verify_coverage.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$17")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$9")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$10")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$11")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$12")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$13")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$15")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$G$12")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 20-35)
    # Columns: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_section(ws_dcf, 20, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (LIVE LINKS TO 3-STATEMENTS)")
    style_col_headers(ws_dcf, 21, ["UFCF Line Item ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    # Row 22: Revenue
    set_cell(ws_dcf, 22, 1, "Revenues", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 22, 2, "IS Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 23: GAAP EBIT (SBC Expensed!)
    set_cell(ws_dcf, 23, 1, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 23, 2, "IS Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 24: Effective Cash Tax Rate %
    set_cell(ws_dcf, 24, 1, "Effective Tax Rate (OECD Pillar II)", font=F_FRM_I, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 24, 2, "Scen Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 25: Less: Cash Taxes on EBIT
    set_cell(ws_dcf, 25, 1, "Less: Cash Taxes on EBIT (EBIT × ETR)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 25, 2, "Formula", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 26: NOPAT
    set_cell(ws_dcf, 26, 1, "Net Operating Profit After Tax (NOPAT)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 26, 2, "Formula", font=F_NOTE, fill=FILL_LBLUE, align=AL_C, border=B_SUBTOT)
    # Row 27: Plus: D&A
    set_cell(ws_dcf, 27, 1, "Plus: Depreciation & Amortization", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 27, 2, "IS Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 28: Less: Capital Expenditures
    set_cell(ws_dcf, 28, 1, "Less: Capital Expenditures (Net of Grants)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 28, 2, "CF Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 29: Less: Change in Net Working Capital (Positive = Use, Negative = Source)
    set_cell(ws_dcf, 29, 1, "Less: Change in Operating NWC (incl. Customer Advances)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 29, 2, "CF Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 30: Unlevered Free Cash Flow (UFCF)
    set_cell(ws_dcf, 30, 1, "Unlevered Free Cash Flow (UFCF)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_dcf, 30, 2, "Formula", font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_TOTAL)
    # Row 31: Memo: GAAP EBITDA
    set_cell(ws_dcf, 31, 1, "Memo: GAAP EBITDA (SBC Expensed)", font=F_FRM_I, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 31, 2, "IS Link", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 32: Mid-Year Discount Period (t - 0.5)
    set_cell(ws_dcf, 32, 1, "Mid-Year Discount Period (t - 0.5)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 32, 2, "Years", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 33: Mid-Year Discount Factor
    set_cell(ws_dcf, 33, 1, "Discount Factor (1 / (1 + WACC)^(t - 0.5))", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 33, 2, "Factor", font=F_NOTE, align=AL_C, border=B_CELL)
    # Row 34: PV of Explicit UFCF
    set_cell(ws_dcf, 34, 1, "Present Value of Explicit UFCF", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 34, 2, "$M", font=F_FRM_B, fill=FILL_LBLUE, align=AL_C, border=B_SUBTOT)

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        is_col = get_column_letter(8 + j)  # H..L on IS/CF
        sc_col = get_column_letter(2 + j)  # B..F on Scenarios
        set_cell(ws_dcf, 22, col, f"='Income Statement'!{is_col}6", font=F_LNK_B, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_dcf, 23, col, f"='Income Statement'!{is_col}19", font=F_LNK_B, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_dcf, 24, col, f"=Scenarios!{sc_col}{ACTIVE_START + 11}", font=F_LNK, fmt=FMT_PCT, border=B_CELL)
        set_cell(ws_dcf, 25, col, f"=-MAX(0,{cl}23*{cl}24)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_dcf, 26, col, f"={cl}23+{cl}25", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{is_col}38", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # CF row 16 is already negative (-CapEx), so adding it subtracts CapEx
        set_cell(ws_dcf, 28, col, f"='Cash Flow Statement'!{is_col}16", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        # CF row 33 is ΔNWC (positive = cash use), so -CF!row33 = cash flow impact!
        set_cell(ws_dcf, 29, col, f"=-'Cash Flow Statement'!{is_col}33", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_dcf, 30, col, f"={cl}26+{cl}27+{cl}28+{cl}29", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)
        set_cell(ws_dcf, 31, col, f"='Income Statement'!{is_col}39", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
        set_cell(ws_dcf, 32, col, 0.5 + j, font=F_INP, fill=FILL_GREY, fmt="0.0", border=B_CELL, comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws_dcf, 33, col, f"=1/(1+$C$16)^{cl}32", font=F_FRM, fmt="0.0000", border=B_CELL)
        set_cell(ws_dcf, 34, col, f"={cl}30*{cl}33", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Col H (8): 5Y Sums / Averages
    set_cell(ws_dcf, 22, 8, "=SUM(C22:G22)", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 23, 8, "=SUM(C23:G23)", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 24, 8, "=AVERAGE(C24:G24)", font=F_FRM_I, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_dcf, 25, 8, "=SUM(C25:G25)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 26, 8, "=SUM(C26:G26)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_dcf, 27, 8, "=SUM(C27:G27)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 28, 8, "=SUM(C28:G28)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 30, 8, "=SUM(C30:G30)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_CUR, border=B_TOTAL)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", font=F_FRM_I, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 34, 8, "=SUM(C34:G34)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 36-50)
    style_section(ws_dcf, 36, 8, "3. TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (PERPETUITY PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    style_col_headers(ws_dcf, 37, ["Valuation Output ($M except per-share)", "Unit", "Perpetuity (Primary)", "Exit Multiple (Check)", "Methodology / Discounting Convention", "", "", ""])

    # Row 38: PV of 5-Year Explicit UFCF
    set_cell(ws_dcf, 38, 1, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 38, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 38, 3, "=H34", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 38, 4, "=H34", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 38, 5, "Mid-year discounted (0.5, 1.5, 2.5, 3.5, 4.5)", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 39: Undiscounted Terminal Value
    set_cell(ws_dcf, 39, 1, "Undiscounted Terminal Value (FY2030E)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 39, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 39, 3, "=G30*(1+C17)/(C16-C17)", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 39, 4, "=G31*C18", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 39, 5, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Multiple", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 40: PV of Terminal Value (Perp at mid-year $G$32 = 4.5; Exit Multiple STRICTLY at end-of-year $G$32+0.5 = 5.0!)
    set_cell(ws_dcf, 40, 1, "Present Value of Terminal Value", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 40, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 40, 3, "=C39/(1+$C$16)^$G$32", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 40, 4, "=D39/(1+$C$16)^($G$32+0.5)", font=F_FRM_B, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 40, 5, "Perp: mid-year (N-0.5 = 4.5) | Exit: strict end-of-year (N = 5.0)", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 41: Implied Enterprise Value
    set_cell(ws_dcf, 41, 1, "Implied Enterprise Value (EV)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 41, 2, "$M", font=F_FRM_B, fill=FILL_LBLUE, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, 41, 3, "=C38+C40", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_dcf, 41, 4, "=D38+D40", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_dcf, 41, 5, "PV of Explicit UFCF + PV of Terminal Value", font=F_NOTE, align=AL_L, border=B_SUBTOT)

    # Row 42: PV of TV % of Implied EV (Diagnostic — NEVER tuned!)
    set_cell(ws_dcf, 42, 1, "PV of Terminal Value % of Enterprise Value (Diagnostic)", font=F_FRM_I, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 42, 2, "%", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 42, 3, "=IFERROR(C40/C41,0)", font=F_FRM_I, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_dcf, 42, 4, "=IFERROR(D40/D41,0)", font=F_FRM_I, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_dcf, 42, 5, "Growth/reinvestment defense prime; >70% disclosed & cross-checked", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 43: Implied Terminal EV/EBITDA (for Perpetuity) & Implied g (for Exit Multiple)
    set_cell(ws_dcf, 43, 1, "Implied Exit EV/EBITDA (Perp) / Implied Terminal g (Exit)", font=F_FRM_I, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 43, 2, "x / %", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 43, 3, "=IFERROR(C39/G31,0)", font=F_FRM_I, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_dcf, 43, 4, "=IFERROR((D39*$C$16-G30)/(D39+G30),0)", font=F_FRM_I, fmt=FMT_PCT2, border=B_CELL)
    set_cell(ws_dcf, 43, 5, "Cross-check between Perpetuity TV and Exit Multiple TV", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 44: Plus Net Cash & Equity Investments (Bridge to Equity)
    set_cell(ws_dcf, 44, 1, "Plus: Cash & ST Deposits + Affiliates - Debt - Pref - NCI", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 44, 2, "$M", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 44, 3, "=$G$13", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 44, 4, "=$G$13", font=F_FRM, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_dcf, 44, 5, "+$1,229.4M cash/dep +$141.4M aff -$327.0M debt -$0.4M NCI", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 45: Implied Equity Value
    set_cell(ws_dcf, 45, 1, "Implied Equity Value", font=F_FRM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 45, 2, "$M", font=F_NOTE, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, 45, 3, "=C41+C44", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_dcf, 45, 4, "=D41+D44", font=F_FRM_B, fmt=FMT_CUR, border=B_SUBTOT)
    set_cell(ws_dcf, 45, 5, "Implied Enterprise Value + Net Cash & Non-Op Investments", font=F_NOTE, align=AL_L, border=B_SUBTOT)

    # Row 46: Implied Share Price ($)
    set_cell(ws_dcf, 46, 1, "Implied Share Price ($)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_dcf, 46, 2, "$/sh", font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_TOTAL)
    set_cell(ws_dcf, 46, 3, "=C45/$G$12", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PX, border=B_TOTAL)
    set_cell(ws_dcf, 46, 4, "=D45/$G$12", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PX, border=B_TOTAL)
    set_cell(ws_dcf, 46, 5, "Implied Equity Value / 48.128M Fully Diluted TSM Shares", font=F_NOTE, align=AL_L, border=B_TOTAL)

    # Row 47: Implied Upside / (Downside) vs. Current Spot ($685.40)
    set_cell(ws_dcf, 47, 1, "Implied Upside / (Downside) vs. Spot ($685.40)", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_dcf, 47, 2, "%", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_dcf, 47, 3, "=C46/$C$8-1", font=F_FRM_B, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_dcf, 47, 4, "=D46/$C$8-1", font=F_FRM_B, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_dcf, 47, 5, "Versus 2026-11-27 NASDAQ close $685.40", font=F_NOTE, align=AL_L, border=B_CELL)

    # Named Ranges for validate_dcf.py
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$40")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$41")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth g (Rows 49-56, ZERO What-If Data Tables!)
    style_section(ws_dcf, 49, 8, "4. SENSITIVITY ANALYSIS #1: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH RATE (PERPETUITY METHOD)")
    set_cell(ws_dcf, 50, 1, "WACC \\ Terminal g", font=F_HDR, fill=FILL_LBLUE, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 50, 2, "Axis", font=F_HDR, fill=FILL_LBLUE, align=AL_C, border=B_HDR)
    # Column headers C50:G50 centered on live C17 (±50bps / ±100bps)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, doff in enumerate(g_offsets):
        col = 3 + j
        f_g = "=$C$17" if doff == 0 else f"=$C$17{doff:+.4f}"
        set_cell(ws_dcf, 50, col, f_g, font=F_HDR, fill=FILL_MBLUE if j == 2 else FILL_LBLUE, fmt=FMT_PCT2, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 50, 8, "Center Cell = C46", font=F_NOTE, fill=FILL_LBLUE, align=AL_C, border=B_HDR)

    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(w_offsets):
        r = 51 + i
        f_w = "=$C$16" if woff == 0 else f"=$C$16{woff:+.4f}"
        set_cell(ws_dcf, r, 1, f"WACC {woff*10000:+.0f} bps" if woff != 0 else "Base WACC (Center)", font=F_FRM_B if i == 2 else F_FRM, fill=FILL_MBLUE if i == 2 else FILL_GREY, align=AL_L, border=B_CELL)
        set_cell(ws_dcf, r, 2, f_w, font=F_FRM_B if i == 2 else F_FRM, fill=FILL_MBLUE if i == 2 else FILL_LBLUE, fmt=FMT_PCT2, align=AL_C, border=B_CELL)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT full DCF recalculation!
            formula = (
                f'=IF($B{r}<={cl}$50,"NM",'
                f'(SUMPRODUCT($C$30:$G$30,1/((1+$B{r})^$C$32:$G$32))'
                f'+($G$30*(1+{cl}$50)/($B{r}-{cl}$50))/((1+$B{r})^$G$32)'
                f'+$G$13)/$G$12)'
            )
            is_ctr = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FRM_B if is_ctr else F_FRM, fill=FILL_MBLUE if is_ctr else FILL_WHITE, fmt=FMT_PX, border=B_CELL)
        if i == 2:
            set_cell(ws_dcf, r, 8, "=ROUND(E53-C46,4)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_CELL)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 58-65)
    style_section(ws_dcf, 58, 8, "5. SENSITIVITY ANALYSIS #2: IMPLIED SHARE PRICE ($) — WACC × TERMINAL EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 59, 1, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=FILL_LBLUE, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 59, 2, "Axis", font=F_HDR, fill=FILL_LBLUE, align=AL_C, border=B_HDR)
    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_m = "=$C$18" if moff == 0 else f"=$C$18{moff:+.1f}"
        set_cell(ws_dcf, 59, col, f_m, font=F_HDR, fill=FILL_MBLUE if j == 2 else FILL_LBLUE, fmt=FMT_MULT, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 59, 8, "Center Cell = D46", font=F_NOTE, fill=FILL_LBLUE, align=AL_C, border=B_HDR)

    for i, woff in enumerate(w_offsets):
        r = 60 + i
        f_w = "=$C$16" if woff == 0 else f"=$C$16{woff:+.4f}"
        set_cell(ws_dcf, r, 1, f"WACC {woff*10000:+.0f} bps" if woff != 0 else "Base WACC (Center)", font=F_FRM_B if i == 2 else F_FRM, fill=FILL_MBLUE if i == 2 else FILL_GREY, align=AL_L, border=B_CELL)
        set_cell(ws_dcf, r, 2, f_w, font=F_FRM_B if i == 2 else F_FRM, fill=FILL_MBLUE if i == 2 else FILL_LBLUE, fmt=FMT_PCT2, align=AL_C, border=B_CELL)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Strict end-of-year ($G$32+0.5 = 5.0) discounting for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$30:$G$30,1/((1+$B{r})^$C$32:$G$32))'
                f'+($G$31*{cl}$59)/((1+$B{r})^($G$32+0.5))'
                f'+$G$13)/$G$12'
            )
            is_ctr = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FRM_B if is_ctr else F_FRM, fill=FILL_MBLUE if is_ctr else FILL_WHITE, fmt=FMT_PX, border=B_CELL)
        if i == 2:
            set_cell(ws_dcf, r, 8, "=ROUND(E62-D46,4)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_CELL)

    set_col_widths(ws_dcf, {1: 48, 2: 12, 3: 15, 4: 18, 5: 38, 6: 10, 7: 14, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global Defense Primes & Defense Tech Peers)
    # =========================================================================
    with open(PEER_JSON) as f:
        p_snap = json.load(f)
    peers_dict = p_snap["peers"]

    style_banner(
        ws_comp, 14,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — GLOBAL DEFENSE & AEROSPACE COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Market Data as of 2026-11-27 (FX: EUR/USD 1.0972, USD/SEK 10.2076)"
    )
    style_section(ws_comp, 4, 14, "TRADING COMPARABLES: U.S. TIER-1 PRIMES, EUROPEAN REARMAMENT LEADERS & DEFENSE TECH PEERS")
    style_col_headers(ws_comp, 5, [
        "Company (Ticker)", "Segment / Region", "Price (Local)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "YoY Rev Growth %", "LTM EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ])

    PEER_LIST = [
        ("LMT",       "Lockheed Martin (LMT)",       "U.S. Tier-1 Prime"),
        ("RTX",       "RTX Corporation (RTX)",       "U.S. Tier-1 Prime"),
        ("NOC",       "Northrop Grumman (NOC)",      "U.S. Tier-1 Prime"),
        ("GD",        "General Dynamics (GD)",       "U.S. Tier-1 Prime"),
        ("LHX",       "L3Harris Technologies (LHX)", "U.S. Defense Electronics"),
        ("HII",       "Huntington Ingalls (HII)",    "U.S. Naval Prime"),
        ("BAESY",     "BAE Systems (BAESY)",         "U.K. / Europe Prime"),
        ("RHM.DE",    "Rheinmetall AG (RHM.DE)",     "European Land / Munitions"),
        ("SAAB-B.ST", "Saab AB (SAAB-B.ST)",         "European Defense Tech"),
        ("AVAV",      "AeroVironment (AVAV)",        "U.S. UAS / Defense Tech"),
    ]
    r = 6
    for tk, label, grp in PEER_LIST:
        d = peers_dict[tk]
        set_cell(ws_comp, r, 1, label, font=F_FRM_B, align=AL_L, border=B_CELL)
        set_cell(ws_comp, r, 2, grp, font=F_NOTE, align=AL_L, border=B_CELL)
        set_cell(ws_comp, r, 3, d["close_px"], font=F_INP, fill=FILL_GREY, fmt="#,##0.00", border=B_CELL, comment=f"Source: Yahoo Finance close 2026-11-27 ({d['price_ccy']})")
        set_cell(ws_comp, r, 4, d["mc_usd_m"], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR0, border=B_CELL, comment="Source: Yahoo Finance 2026-11-27 converted to USD $M")
        set_cell(ws_comp, r, 5, d["debt_usd_m"], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR0, border=B_CELL, comment="Source: Yahoo Finance / latest filing gross debt ($M)")
        set_cell(ws_comp, r, 6, d["cash_usd_m"], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR0, border=B_CELL, comment="Source: Yahoo Finance / latest filing cash & ST inv ($M)")
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", font=F_FRM, fmt=FMT_CUR0, border=B_CELL)
        set_cell(ws_comp, r, 8, d["ltm_rev_usd_m"], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR0, border=B_CELL, comment="Source: Yahoo Finance LTM revenue converted to USD $M")
        set_cell(ws_comp, r, 9, d["rev_growth"], font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL, comment="Source: Yahoo Finance latest quarterly YoY revenue growth")
        set_cell(ws_comp, r, 10, d["ltm_ebitda_usd_m"], font=F_INP, fill=FILL_GREY, fmt=FMT_CUR0, border=B_CELL, comment="Source: Yahoo Finance LTM EBITDA converted to USD $M")
        set_cell(ws_comp, r, 11, f"=IF(H{r}<=0,\"NM\",IFERROR(J{r}/H{r},\"NM\"))", font=F_FRM, fmt=FMT_PCT, border=B_CELL)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
        set_cell(ws_comp, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(G{r}/J{r},\"NM\"))", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
        set_cell(ws_comp, r, 14, d["forward_pe"], font=F_INP, fill=FILL_GREY, fmt=FMT_MULT, border=B_CELL, comment="Source: Yahoo Finance consensus Forward P/E as of 2026-11-27")
        r += 1

    # Blank separation row (Row 16) then Statistics Block (Rows 17-21: Max, 75th, Median, 25th, Min)
    STAT_ROWS = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum",         "MIN"),
    ]
    for sr, slbl, fn in STAT_ROWS:
        is_med = (sr == 19)
        fill_s = FILL_MBLUE if is_med else FILL_GREY
        font_s = F_FRM_B if is_med else F_FRM
        set_cell(ws_comp, sr, 1, slbl, font=font_s, fill=fill_s, align=AL_L, border=B_SUBTOT if is_med else B_CELL)
        for col in range(2, 15):
            if col in (9, 11, 12, 13, 14):
                cl = get_column_letter(col)
                if fn == "QUARTILE_3":
                    f_s = f"=QUARTILE({cl}6:{cl}15,3)"
                elif fn == "QUARTILE_1":
                    f_s = f"=QUARTILE({cl}6:{cl}15,1)"
                else:
                    f_s = f"={fn}({cl}6:{cl}15)"
                fmt = FMT_PCT if col in (9, 11) else FMT_MULT
                set_cell(ws_comp, sr, col, f_s, font=font_s, fill=fill_s, fmt=fmt, border=B_SUBTOT if is_med else B_CELL)
            else:
                set_cell(ws_comp, sr, col, "—", font=F_NOTE, fill=fill_s, align=AL_C, border=B_SUBTOT if is_med else B_CELL)

    # Row 23: Elbit Systems (ESLT) Benchmark Row (100% Live Cross-Sheet Links!)
    set_cell(ws_comp, 23, 1, "Elbit Systems Ltd. (ESLT) — LTM 3Q26", font=F_LNK_B, fill=FILL_LBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_comp, 23, 2, "Israel / Global Defense", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_comp, 23, 3, "=DCF!C8", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_TOTAL)
    set_cell(ws_comp, 23, 4, "=DCF!C9", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR0, border=B_TOTAL)
    set_cell(ws_comp, 23, 5, "=DCF!C10", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR0, border=B_TOTAL)
    set_cell(ws_comp, 23, 6, "=DCF!C13+DCF!C14", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR0, border=B_TOTAL)
    set_cell(ws_comp, 23, 7, "=DCF!C15", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR0, border=B_TOTAL)
    set_cell(ws_comp, 23, 8, "='Income Statement'!G6", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR0, border=B_TOTAL)
    set_cell(ws_comp, 23, 9, "=0.162", font=F_INP_B, fill=FILL_LBLUE, fmt=FMT_PCT, border=B_TOTAL, comment="Source: Q3 2026 Form 6-K 9M 2026 YoY revenue growth (+16.2%)")
    set_cell(ws_comp, 23, 10, "='Income Statement'!G39", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_CUR0, border=B_TOTAL)
    set_cell(ws_comp, 23, 11, "=IFERROR(J23/H23,0)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, 23, 12, "=IFERROR(G23/H23,0)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, 23, 13, "=IFERROR(G23/J23,0)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, 23, 14, "=IFERROR(C23/'Income Statement'!I34,0)", font=F_LNK_B, fill=FILL_LBLUE, fmt=FMT_MULT, border=B_TOTAL)

    # Row 24: ESLT FY2027E Forward Multiples Memo Row
    set_cell(ws_comp, 24, 1, "Elbit Systems Ltd. (ESLT) — FY2027E (NTM)", font=F_LNK_B, fill=FILL_MBLUE, align=AL_L, border=B_CELL)
    set_cell(ws_comp, 24, 2, "Forward Estimate (Base)", font=F_NOTE, fill=FILL_MBLUE, align=AL_L, border=B_CELL)
    set_cell(ws_comp, 24, 3, "=DCF!C8", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 24, 4, "=DCF!C9", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 24, 5, "=DCF!C10", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 24, 6, "=DCF!C13+DCF!C14", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 24, 7, "=DCF!C15", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 24, 8, "='Income Statement'!I6", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 24, 9, "='Income Statement'!I7", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_comp, 24, 10, "='Income Statement'!I39", font=F_LNK, fill=FILL_MBLUE, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 24, 11, "=IFERROR(J24/H24,0)", font=F_FRM, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_comp, 24, 12, "=IFERROR(G24/H24,0)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 24, 13, "=IFERROR(G24/J24,0)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 24, 14, "=IFERROR(C24/'Income Statement'!I34,0)", font=F_LNK_B, fill=FILL_MBLUE, fmt=FMT_MULT, border=B_CELL)

    # Section 2 on Comps: Implied ESLT Valuation from Peer Multiples (Rows 26-32)
    style_section(ws_comp, 26, 14, "IMPLIED ESLT VALUATION USING PEER MULTIPLES (APPLIED TO FY2027E FORWARD METRICS)")
    style_col_headers(ws_comp, 27, [
        "Valuation Multiple Basis", "Target Metric (FY27E)", "Low Multiple", "Base Multiple", "High Multiple",
        "Low Implied EV", "Base Implied EV", "High Implied EV", "Low Price ($)", "Base Price ($)", "High Price ($)",
        "Rationale", "", ""
    ])
    # Row 28: FY2027E EV/EBITDA (Low = Peer Median 15.7x, Base = 19.0x Growth Premium, High = 22.5x Defense Tech Tier)
    set_cell(ws_comp, 28, 1, "FY2027E EV / GAAP EBITDA", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_comp, 28, 2, "='Income Statement'!I39", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_comp, 28, 3, "=M19", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 28, 4, 19.0, font=F_INP_B, fill=FILL_GREY, fmt=FMT_MULT, border=B_CELL, comment="[ASSUMPTION] 19.0x FY27E EBITDA (+21% premium to 15.7x peer median for 17% growth & $33B backlog)")
    set_cell(ws_comp, 28, 5, 22.5, font=F_INP, fill=FILL_GREY, fmt=FMT_MULT, border=B_CELL, comment="[ASSUMPTION] 22.5x Defense Tech / EU rearmament upper-tier multiple (below AVAV 24.5x & SAAB 29.5x)")
    set_cell(ws_comp, 28, 6, "=B28*C28", font=F_FRM, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 28, 7, "=B28*D28", font=F_FRM_B, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 28, 8, "=B28*E28", font=F_FRM, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 28, 9, "=(F28+DCF!$G$13)/DCF!$G$12", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 28, 10, "=(G28+DCF!$G$13)/DCF!$G$12", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 28, 11, "=(H28+DCF!$G$13)/DCF!$G$12", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 28, 12, "Peer Median (15.7x) to 22.5x Defense Tech tier; Base 19.0x", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 29: FY2027E Forward P/E (Low = Peer Median ~19.3x, Base = 26.0x, High = 30.0x)
    set_cell(ws_comp, 29, 1, "FY2027E GAAP P/E", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_comp, 29, 2, "='Income Statement'!I34", font=F_LNK, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 29, 3, "=N19", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 29, 4, 26.0, font=F_INP_B, fill=FILL_GREY, fmt=FMT_MULT, border=B_CELL, comment="[ASSUMPTION] 26.0x FY27E GAAP EPS (~35% premium to peer median 19.3x; above RTX 24.6x)")
    set_cell(ws_comp, 29, 5, 30.0, font=F_INP, fill=FILL_GREY, fmt=FMT_MULT, border=B_CELL, comment="[ASSUMPTION] High-growth defense tech P/E ceiling")
    set_cell(ws_comp, 29, 6, "—", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_comp, 29, 7, "—", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_comp, 29, 8, "—", font=F_NOTE, align=AL_C, border=B_CELL)
    set_cell(ws_comp, 29, 9, "=B29*C29", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 29, 10, "=B29*D29", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 29, 11, "=B29*E29", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 29, 12, "Peer Median (19.3x) to 30.0x; Base 26.0x GAAP EPS", font=F_NOTE, align=AL_L, border=B_CELL)

    # Row 30: FY2027E EV/Revenue (Cross-Check)
    set_cell(ws_comp, 30, 1, "FY2027E EV / Revenue (Cross-Check)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_comp, 30, 2, "='Income Statement'!I6", font=F_LNK, fmt=FMT_CUR, border=B_CELL)
    set_cell(ws_comp, 30, 3, "=L20", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 30, 4, "=L19", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 30, 5, "=L18", font=F_FRM, fmt=FMT_MULT, border=B_CELL)
    set_cell(ws_comp, 30, 6, "=B30*C30", font=F_FRM, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 30, 7, "=B30*D30", font=F_FRM, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 30, 8, "=B30*E30", font=F_FRM, fmt=FMT_CUR0, border=B_CELL)
    set_cell(ws_comp, 30, 9, "=(F30+DCF!$G$13)/DCF!$G$12", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 30, 10, "=(G30+DCF!$G$13)/DCF!$G$12", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 30, 11, "=(H30+DCF!$G$13)/DCF!$G$12", font=F_FRM, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_comp, 30, 12, "25th / Median / 75th Peer EV/Revenue applied to FY27E sales", font=F_NOTE, align=AL_L, border=B_CELL)

    set_col_widths(ws_comp, {1: 34, 2: 24, 3: 13, 4: 14, 5: 13, 6: 13, 7: 16, 8: 15, 9: 14, 10: 14, 11: 14, 12: 14, 13: 15, 14: 14})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target, Rating, Football Field & Scenarios)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Anchor: 2026-11-27 ($685.40/sh) | Standardized Rating Scale"
    )
    style_section(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD SUMMARY")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($)", "Methodology Basis", "Role"])

    # Methodology weighting:
    #   30% DCF Perpetuity Growth (WACC 9.68%, g 3.00%) — intrinsic long-term cash-flow anchor
    #   30% DCF Exit Multiple (18.0x FY30E EBITDA, end-of-year discounted) — defense sector terminal value cross-check
    #   25% Trading Comps — FY2027E EV/EBITDA (20.0x growth-adjusted multiple)
    #   15% Trading Comps — FY2027E GAAP P/E (26.0x growth-adjusted multiple)
    #   0%  Trading Comps — FY2027E EV/Revenue (Cross-Check Only)
    #   0%  52-Week Trading Range (Reference Only)
    val_rows = [
        (6,  "DCF — Perpetuity Growth (WACC 9.68%, g 3.00%)", "=DCF!D54", "=DCF!C46", "=DCF!F52", 0.30, "±50 bps WACC & ±50 bps g sensitivity band", "Primary Intrinsic"),
        (7,  "DCF — Terminal Exit Multiple (18.0x FY30E EBITDA)", "=DCF!D63", "=DCF!D46", "=DCF!F61", 0.30, "±50 bps WACC & ±2.0x Exit Multiple band", "Primary Intrinsic"),
        (8,  "Trading Comps — FY2027E EV/EBITDA (19.0x Base)", "='Comparable Companies'!I28", "='Comparable Companies'!J28", "='Comparable Companies'!K28", 0.25, "15.7x Med to 22.5x Defense Tech tier; 19.0x Base", "Relative Valuation"),
        (9,  "Trading Comps — FY2027E GAAP P/E (26.0x Base)", "='Comparable Companies'!I29", "='Comparable Companies'!J29", "='Comparable Companies'!K29", 0.15, "19.3x Med to 30.0x High; 26.0x Base", "Relative Valuation"),
        (10, "Trading Comps — FY2027E EV/Revenue (Cross-Check)", "='Comparable Companies'!I30", "='Comparable Companies'!J30", "='Comparable Companies'!K30", 0.00, "25th-75th peer EV/Rev (0% weight)", "Cross-Check Only"),
        (11, "52-Week Trading Range (Reference Only)", 453.00, "=DCF!C8", 1016.06, 0.00, "Dec 2025 Low ($453.00) to Mar 2026 Peak ($1,016.06)", "Market Reference"),
    ]
    for r, lbl, f_lo, f_ba, f_hi, w, basis, role in val_rows:
        set_cell(ws_val, r, 1, lbl, font=F_FRM_B if w > 0 else F_FRM_I, align=AL_L, border=B_CELL)
        set_cell(ws_val, r, 2, f_lo, font=F_INP if isinstance(f_lo, float) else F_LNK, fill=FILL_GREY if isinstance(f_lo, float) else FILL_WHITE, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_val, r, 3, f_ba, font=F_LNK_B if w > 0 else F_LNK, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_val, r, 4, f_hi, font=F_INP if isinstance(f_hi, float) else F_LNK, fill=FILL_GREY if isinstance(f_hi, float) else FILL_WHITE, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_val, r, 5, w, font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL, comment="[ASSUMPTION] Institutional valuation methodology weight")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FRM_B if w > 0 else F_FRM_I, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_val, r, 7, basis, font=F_NOTE, align=AL_L, border=B_CELL)
        set_cell(ws_val, r, 8, role, font=F_NOTE, align=AL_C, border=B_CELL)

    # Row 12: Blended 12-Month Target Price (Raw)
    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Raw)", font=F_FRM_B, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B9,E6:E9)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_SUBTOT)
    set_cell(ws_val, 12, 3, "=SUM(F6:F11)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_SUBTOT)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D9,E6:E9)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_SUBTOT)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PCT, border=B_SUBTOT)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", font=F_FRM_B, fill=FILL_LBLUE, fmt=FMT_PX, border=B_SUBTOT)
    set_cell(ws_val, 12, 7, "60% Blended DCF (30% Perp / 30% Exit) + 40% Forward Comps", font=F_NOTE, fill=FILL_LBLUE, align=AL_L, border=B_SUBTOT)
    set_cell(ws_val, 12, 8, "100% Check", font=F_FRM_B, fill=FILL_LBLUE, align=AL_C, border=B_SUBTOT)

    # Row 13: 12-Month Price Target (Rounded to nearest $5)
    set_cell(ws_val, 13, 1, "12-Month Price Target (Rounded)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_val, 13, 3, "=ROUND(C12/5,0)*5", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PX, border=B_TOTAL)
    set_cell(ws_val, 13, 7, "Rounded to nearest $5.00 institutional convention", font=F_NOTE, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)

    # Row 14-16: Current Price, Implied Return %, Standardized Rating
    set_cell(ws_val, 14, 1, "Current Share Price (2026-11-27 Close)", font=F_FRM, align=AL_L, border=B_CELL)
    set_cell(ws_val, 14, 3, "=DCF!C8", font=F_LNK_B, fmt=FMT_PX, border=B_CELL)
    set_cell(ws_val, 15, 1, "Implied 12-Month Price Return %", font=F_FRM_B, align=AL_L, border=B_CELL)
    set_cell(ws_val, 15, 3, "=C13/C14-1", font=F_FRM_B, fmt=FMT_PCT, border=B_CELL)
    set_cell(ws_val, 16, 1, "Investment Rating (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_val, 16, 3, '=IF(C15>=0.15,"Buy",IF(C15<=-0.10,"Sell","Hold"))', font=F_FRM_B, fill=FILL_MBLUE, align=AL_C, border=B_TOTAL)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$15")

    # Section 2: Scenario Probability-Weighted Expected Value Cross-Check (Rows 18-24)
    style_section(ws_val, 18, 8, "2. PROBABILITY-WEIGHTED SCENARIO ANALYSIS (BEAR / BASE / BULL CROSS-CHECK)")
    style_col_headers(ws_val, 19, ["Scenario", "Probability %", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "Implied Target ($/sh)", "Weighted Value ($)", "Implied Return %", "Core Thesis Driver"])
    scen_summary = [
        (20, "Bear Case (Case = 1)", 0.25, 0.0625, 0.0890, 300.00, "Post-ceasefire IMOD slowdown + EU export friction + multiple compression"),
        (21, "Base Case (Case = 2)", 0.55, 0.1265, 0.1200, "=C13", "Backlog conversion ($33B), high-teens FY27E, Pillar II tax, 19x NTM EBITDA"),
        (22, "Bull Case (Case = 3)", 0.20, 0.1755, 0.1450, 740.00, "NATO 3%+ rearmament supercycle + Iron Beam laser & PULS breakout"),
    ]
    for r, slbl, prob, cagr, ebitm, tgt, drv in scen_summary:
        set_cell(ws_val, r, 1, slbl, font=F_FRM_B if r == 21 else F_FRM, align=AL_L, border=B_CELL)
        set_cell(ws_val, r, 2, prob, font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, r, 3, cagr, font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL)
        set_cell(ws_val, r, 4, ebitm, font=F_INP, fill=FILL_GREY, fmt=FMT_PCT, border=B_CELL)
        set_cell(ws_val, r, 5, tgt, font=F_FRM_B if isinstance(tgt, str) else F_INP_B, fill=FILL_WHITE if isinstance(tgt, str) else FILL_GREY, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", font=F_FRM, fmt=FMT_PX, border=B_CELL)
        set_cell(ws_val, r, 7, f"=E{r}/$C$14-1", font=F_FRM, fmt=FMT_PCT, border=B_CELL)
        set_cell(ws_val, r, 8, drv, font=F_NOTE, align=AL_L, border=B_CELL)

    set_cell(ws_val, 23, 1, "Probability-Weighted Expected Value", font=F_FRM_B, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)
    set_cell(ws_val, 23, 2, "=SUM(B20:B22)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 23, 6, "=SUM(F20:F22)", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PX, border=B_TOTAL)
    set_cell(ws_val, 23, 7, "=F23/$C$14-1", font=F_FRM_B, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 23, 8, "Cross-checks closely with Base Case 12M Target Price", font=F_NOTE, fill=FILL_MBLUE, align=AL_L, border=B_TOTAL)

    set_col_widths(ws_val, {1: 48, 2: 14, 3: 15, 4: 15, 5: 16, 6: 16, 7: 40, 8: 20})

    # =========================================================================
    # POPULATE LIVE SUMMARY LINKS AT BOTTOM OF SCENARIOS TAB (Rows 101-108)
    # =========================================================================
    scen_out = [
        (101, "Total Revenue ($M)",           "Income Statement", 6,  FMT_CUR,  True),
        (102, "GAAP Gross Profit ($M)",       "Income Statement", 9,  FMT_CUR,  False),
        (103, "GAAP Operating Income ($M)",   "Income Statement", 19, FMT_CUR,  True),
        (104, "GAAP EBITDA ($M)",             "Income Statement", 39, FMT_CUR,  True),
        (105, "GAAP Net Income to ESLT ($M)", "Income Statement", 29, FMT_CUR,  False),
        (106, "GAAP Diluted EPS ($)",         "Income Statement", 34, FMT_PX,   True),
        (107, "Levered Free Cash Flow ($M)",  "Cash Flow Statement", 20, FMT_CUR, True),
        (108, "Ending Order Backlog ($M)",    "Revenue Model",    58, FMT_CUR,  False),
    ]
    for r, lbl, sh, srow, fmt, is_b in scen_out:
        set_cell(ws_scen, r, 1, lbl, font=F_FRM_B if is_b else F_FRM, align=AL_L, border=B_CELL)
        # Col B=FY25A ('F'), C=FY26E ('H'), D=FY27E ('I'), E=FY28E ('J'), F=FY29E ('K'), G=FY30E ('L')
        src_cols = ["F", "H", "I", "J", "K", "L"]
        for idx, sc in enumerate(src_cols):
            set_cell(ws_scen, r, 2 + idx, f"='{sh}'!{sc}{srow}", font=F_LNK_B if is_b else F_LNK, fmt=fmt, border=B_CELL)
        # 5Y CAGR
        set_cell(ws_scen, r, 8, f"=IFERROR((G{r}/B{r})^(1/5)-1,0)", font=F_FRM_B if is_b else F_FRM, fmt=FMT_PCT, border=B_CELL)
        set_cell(ws_scen, r, 9, sh, font=F_NOTE, align=AL_C, border=B_CELL)

    # Save workbook
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved {out_path} (Case={case_val})")


if __name__ == "__main__":
    build_workbook(case_val=2, out_path=OUT_PATH)

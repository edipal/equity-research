#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial Model & Valuation Generator
Company: Tractor Supply Company (NASDAQ: TSCO, SEC CIK 0000916365)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs (Canonical 9-Tab Initiating Coverage Architecture):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary
"""

from __future__ import annotations

import json
import subprocess
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
TSCO_DIR = REPO_ROOT / "research" / "companies" / "TSCO"
OUT_XLSX = TSCO_DIR / "models" / "TSCO_Financial_Model_2026-11-30.xlsx"
DATA_DIR = TSCO_DIR / "data"

# Institutional Color Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1F4E79")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORM_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITAL = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_LABEL_B = Font(name="Calibri", size=10, bold=True, color="000000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_TOP = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=DARK_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_TOP, bottom=DARK_TOP, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_INT = "#,##0;(#,##0);\"-\""

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

# 10 Data Columns (C..L):
# C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM Q3 26A (or Q3 FY26A on BS),
# H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
PERIOD_HEADERS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
BS_HEADERS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 FY26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
PERIOD_DATES = [
    "53W Dec 31, 2022", "52W Dec 30, 2023", "52W Dec 28, 2024", "52W Dec 27, 2025", "Ended Sep 26, 2026",
    "Est. Dec 26, 2026", "Est. Dec 25, 2027", "Est. Dec 30, 2028", "Est. Dec 29, 2029", "Est. Dec 28, 2030",
]
DATA_COLS = list(range(3, 13))   # C(3)..L(12)
HIST_COLS = [3, 4, 5, 6, 7]      # C..G
PROJ_COLS = [8, 9, 10, 11, 12]   # H..L


def load_market_data() -> dict:
    return json.loads((DATA_DIR / "market_data.json").read_text())


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Analyst")
    c.width = 330
    c.height = 75
    cell.comment = c


def add_defined_name(wb: openpyxl.Workbook, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19


def style_section_hdr(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 21


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 1, sub_labels: list[str] | None = None) -> None:
    ws.row_dimensions[row].height = 21
    for idx, lbl in enumerate(labels):
        c = ws.cell(row, start_col + idx, lbl)
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = ALIGN_L if idx < 2 and start_col == 1 else ALIGN_C
        c.border = BORDER_SUBTOTAL
    if sub_labels:
        ws.row_dimensions[row + 1].height = 16
        for idx, lbl in enumerate(sub_labels):
            c = ws.cell(row + 1, start_col + idx, lbl)
            c.font = FONT_ITAL
            c.fill = INPUT_FILL
            c.alignment = ALIGN_L if idx < 2 and start_col == 1 else ALIGN_C
            c.border = BORDER_DATA


def set_cell(
    ws, row: int, col: int, val,
    font=FONT_FORM, fill=WHITE_FILL, fmt=FMT_USD,
    border=BORDER_DATA, align=ALIGN_R, comment: str | None = None,
):
    c = ws.cell(row, col, val)
    c.font = font
    c.fill = fill
    if fmt:
        c.number_format = fmt
    c.border = border
    c.alignment = align
    if comment:
        add_comment(c, comment)
    return c


def set_label(ws, row: int, label: str, unit: str = "$M", bold: bool = False, indent: int = 0, fill=WHITE_FILL, border=BORDER_DATA):
    c1 = ws.cell(row, 1, label)
    c1.font = FONT_LABEL_B if bold else FONT_LABEL
    c1.fill = fill
    c1.border = border
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=indent)

    c2 = ws.cell(row, 2, unit)
    c2.font = FONT_ITAL
    c2.fill = fill
    c2.border = border
    c2.alignment = ALIGN_C
    ws.row_dimensions[row].height = 19


# ==============================================================================
# VERIFIED AUDITED HISTORICAL DATA (USD Millions, Post-5-for-1 Split Shares in M)
# Primary Sources: TSCO FY2025 10-K (filed 2026-02-19), FY2024 10-K (filed 2025-02-20),
#                  Q3 FY2026 10-Q (filed 2026-11-05), Q3 FY2026 Release (2026-10-22)
# ==============================================================================

# 9M 2025 & 9M 2026 exact actuals ($M) for LTM Q3 26A = FY25A + 9M26A - 9M25A
NINE_M_25 = {
    "rev": 11625.726, "cogs": 7341.097, "gp": 4284.629, "sga": 2748.723, "da": 366.248,
    "impair": 0.0, "ebit": 1169.658, "int_net": 52.291, "ebt": 1117.367, "tax": 248.687,
    "ni": 868.680, "sbc": 41.290, "cfo": 1310.425, "capex": 629.213, "slb_proc": 92.238,
    "acq": 139.895, "cfi": -676.870, "cff": -700.407, "buybacks": 244.010, "div": 366.244,
    "gain_ppe": -66.046, "def_tax_cf": 16.756,
    "debt_borr": 2190.000, "debt_repay": -2280.000, "debt_costs": 0.0,
    "fin_lease_prin": -3.048, "tax_withhold": -15.696, "eq_iss": 18.591,
}
NINE_M_26 = {
    "rev": 12043.815, "cogs": 7635.076, "gp": 4408.739, "sga": 2947.340, "da": 390.377,
    "impair": 62.747, "ebit": 1008.275, "int_net": 55.598, "ebt": 952.677, "tax": 202.767,
    "ni": 749.910, "sbc": 48.782, "cfo": 882.618, "capex": 651.637, "slb_proc": 160.098,
    "acq": 129.838, "cfi": -621.377, "cff": -256.474, "buybacks": 342.704, "div": 376.957,
    "gain_ppe": -81.839, "def_tax_cf": 7.223,
    "debt_borr": 4860.000, "debt_repay": -4390.000, "debt_costs": -7.010,
    "fin_lease_prin": -2.185, "tax_withhold": -14.980, "eq_iss": 17.362,
}

# Annual Historicals: [FY2022A, FY2023A, FY2024A, FY2025A, LTM Q3 26A]
def ltm(fy25_val, key):
    return round(fy25_val + NINE_M_26[key] - NINE_M_25[key], 3)

HIST_IS = {
    "rev":          [14204.717, 14555.741, 14883.231, 15524.046, ltm(15524.046, "rev")],
    "cogs":         [9232.513,  9327.522,  9486.674,  9869.538,  ltm(9869.538, "cogs")],
    "sga":          [3194.199,  3356.258,  3481.863,  3693.108,  ltm(3693.108, "sga")],
    "da":           [343.062,   393.049,   447.162,   494.011,   ltm(494.011, "da")],
    "impair":       [0.0,       0.0,       0.0,       0.0,       62.747],
    "int_net":      [30.633,    46.510,    54.592,    69.144,    ltm(69.144, "int_net")],
    "tax":          [315.598,   325.176,   311.700,   302.158,   ltm(302.158, "tax")],
    "sbc":          [53.832,    57.015,    48.367,    57.063,    ltm(57.063, "sbc")],
    # Non-GAAP adjustments (Q2 2026: Petsense impairment $62.747M + $5.926M inv impair + $3.000M restruct + $9.544M VIP Petcare acq costs = $81.217M pre-tax)
    "nongaap_adj":  [0.0,       0.0,       0.0,       0.0,       81.217],
    "basic_sh":     [556.681,   545.480,   536.949,   529.957,   523.667],
    "dil_sh":       [560.743,   548.729,   539.652,   532.178,   524.858],
    "dps":          [0.74,      0.82,      0.88,      0.92,      0.95],  # Split-adjusted DPS (FY22 $3.68/5, FY23 $4.12/5, FY24 $4.40/5, FY25 $0.92, LTM $0.95)
}

# Exact GAAP Cash Flow Historicals ($M)
HIST_CF = {
    "gain_ppe":     [2.158,    -48.013,   -62.500,   -93.058,   ltm(-93.058, "gain_ppe")],
    "def_tax_cf":   [51.693,   6.172,     -22.602,   61.267,    ltm(61.267, "def_tax_cf")],
    "cfo":          [1356.979, 1334.033,  1420.835,  1635.259,  ltm(1635.259, "cfo")],
    "capex":        [-773.369, -753.883,  -784.047,  -894.770,  -ltm(894.770, "capex")],
    "slb_proc":     [1.044,    86.504,    140.129,   256.087,   ltm(256.087, "slb_proc")],
    "acq":          [-390.765, 0.0,       0.0,       -139.895,  -129.838],  # LTM: VIP Petcare $129.838M (Allivet was Dec 30, 2024 = Q1 2025, fell out of LTM!)
    "other_cfi":    [69.364,   14.310,    0.0,       0.0,       0.0],
    "cfi":          [-1093.726,-653.069,  -643.918,  -778.578,  ltm(-778.578, "cfi")],
    "debt_net":     [178.000,  572.000,   100.000,   -70.000,   490.000],  # FY25(-70) + 9M26(+470) - 9M25(-90) = +490M
    "debt_costs":   [0.0,      -9.729,    0.0,       0.0,       -7.010],
    "fin_lease_p":  [-4.058,   -4.808,    -4.787,    -2.819,    ltm(-2.819, "fin_lease_prin")],
    "buybacks":     [-700.063, -594.390,  -560.634,  -361.261,  -ltm(361.261, "buybacks")],
    "tax_withhold": [-28.592,  -24.245,   -23.941,   -15.877,   ltm(-15.877, "tax_withhold")],
    "eq_iss":       [25.535,   24.397,    39.357,    23.563,    ltm(23.563, "eq_iss")],
    "div":          [-409.603, -449.620,  -472.492,  -487.669,  -ltm(487.669, "div")],
    "cff":          [-938.781, -486.395,  -922.497,  -914.063,  ltm(-914.063, "cff")],
    "beg_cash":     [878.030,  202.502,   397.071,   251.491,   184.639],
    "end_cash":     [202.502,  397.071,   251.491,   194.109,   198.876],
}
# Exact historical WC & Other Operating CF = CFO - NI - D&A - Impair - GainPPE - SBC - DefTax
HIST_CF["wc_other"] = [
    round(
        HIST_CF["cfo"][i]
        - (HIST_IS["rev"][i] - HIST_IS["cogs"][i] - HIST_IS["sga"][i] - HIST_IS["da"][i] - HIST_IS["impair"][i] - HIST_IS["int_net"][i] - HIST_IS["tax"][i])
        - HIST_IS["da"][i]
        - HIST_IS["impair"][i]
        - HIST_CF["gain_ppe"][i]
        - HIST_IS["sbc"][i]
        - HIST_CF["def_tax_cf"][i],
        3,
    )
    for i in range(5)
]

# Exact GAAP Balance Sheet Historicals ($M): [FY2022A, FY2023A, FY2024A, FY2025A, Q3 FY26A]
HIST_BS = {
    "cash":          [202.502,   397.071,   251.491,   194.109,   198.876],
    "inv":           [2709.597,  2645.854,  2840.177,  3084.086,  3618.755],
    "prepaids":      [245.676,   218.553,   196.614,   202.557,   218.284],
    "tax_rec":       [0.000,     2.461,     21.635,    27.045,    195.592],
    "ppe_net":       [2083.616,  2437.184,  2727.436,  3026.544,  3227.503],
    "rou_assets":    [2953.801,  3141.971,  3415.444,  3938.427,  4220.106],
    "gw_intang":     [253.261,   269.520,   269.520,   398.755,   501.399],
    "other_nca":     [41.537,    75.537,    83.168,    62.156,    71.128],
    # Liabilities
    "ap":            [1398.288,  1179.803,  1236.177,  1390.833,  1659.871],
    "accr_comp":     [120.302,   91.478,    100.853,   114.841,   55.948],
    "other_accr":    [498.575,   533.029,   581.971,   653.482,   874.794],
    "tax_pay":       [9.471,     0.000,     0.000,     0.000,     0.000],
    "curr_fin_l":    [3.179,     3.311,     3.300,     5.426,     10.643],
    "curr_op_l":     [346.397,   369.461,   396.892,   449.867,   468.427],
    "lt_debt":       [1164.056,  1728.964,  1831.969,  1764.974,  2230.324],
    "lt_fin_l":      [34.651,    31.388,    27.983,    30.722,    47.350],
    "lt_op_l":       [2721.877,  2902.858,  3164.273,  3691.880,  3963.390],
    "def_tax_l":     [30.775,    60.032,    44.320,    95.042,    110.479],
    "other_ltl":     [120.003,   138.065,   147.413,   155.319,   169.886],
    # Equity
    "common_apic":   [1262.698,  1319.865,  1383.648,  1448.397,  1499.561],  # Common Stock + APIC
    "treasury":      [-4855.909, -5458.855, -6025.238, -6386.229, -6731.108],
    "aoci":          [11.275,    6.793,     1.217,     0.000,     0.000],
    "ret_earn":      [5624.352,  6281.959,  6910.707,  7519.125,  7892.078],
}

# Verify historical BS balance to $0.001M before building!
for idx in range(5):
    tot_a = sum(HIST_BS[k][idx] for k in ["cash", "inv", "prepaids", "tax_rec", "ppe_net", "rou_assets", "gw_intang", "other_nca"])
    tot_l = sum(HIST_BS[k][idx] for k in ["ap", "accr_comp", "other_accr", "tax_pay", "curr_fin_l", "curr_op_l", "lt_debt", "lt_fin_l", "lt_op_l", "def_tax_l", "other_ltl"])
    tot_e = sum(HIST_BS[k][idx] for k in ["common_apic", "treasury", "aoci", "ret_earn"])
    assert abs(tot_a - (tot_l + tot_e)) < 0.005, f"Hist BS imbalance col {idx}: A={tot_a}, L+E={tot_l+tot_e}"

# Historical Store Counts & Comp Sales (FY2022A, FY2023A, FY2024A, FY2025A, LTM Q3 26A)
# Source: FY25 10-K, FY24 10-K, Q3 FY26 10-Q
HIST_STORES = {
    "tsc_end":      [2147, 2216, 2296, 2395, 2486],
    "tsc_open":     [144,  70,   80,   99,   122],   # FY22 incl. 81 Orscheln; LTM Q3 26 = 31 Q4'25 + 91 9M'26
    "petsense_end": [186,  198,  206,  207,  135],
    "comp_traffic": [0.005, -0.004, 0.008, 0.014, -0.006],
    "comp_ticket":  [0.058, 0.004, -0.006, -0.002, 0.006],
    "comp_total":   [0.063, 0.000, 0.002,  0.012,  0.000],  # FY22 +6.3%, FY23 0.0%, FY24 +0.2%, FY25 +1.2%, LTM ~0.0%
}

# 5 Product Categories (% of Net Sales from FY25 10-K, FY24 10-K, Q3 FY26 10-Q)
# Livestock, Equine & Agriculture | Companion Animal | Seasonal & Recreation | Truck, Tool & Hardware | Clothing, Gift & Decor
HIST_CAT_PCT = {
    "livestock": [0.27, 0.27, 0.26, 0.27, 0.28],
    "companion": [0.25, 0.25, 0.24, 0.24, 0.24],
    "seasonal":  [0.22, 0.22, 0.24, 0.24, 0.24],
    "hardware":  [0.16, 0.16, 0.16, 0.15, 0.15],
    "clothing":  [0.10, 0.10, 0.10, 0.10, 0.09],
}


# ==============================================================================
# TAB 5: SCENARIOS (Built early so Row Coordinates are Locked!)
# ==============================================================================
# Row coordinates on 'Scenarios' tab:
#   B4  = Case selector (1=Bear, 2=Base, 3=Bull), DefinedName "Case"
#   C4  = Active Case Label =CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")
#   Active Driver Rows (Cols C..G = FY2026E..FY2030E):
#     Row 8  : Net New Tractor Supply Stores (units)
#     Row 9  : Comp Store Sales Growth - Traffic (%)
#     Row 10 : Comp Store Sales Growth - Ticket (%)
#     Row 11 : Comparable Store Sales Growth Total (%) = Traffic + Ticket
#     Row 12 : New Store & M&A Net Sales Growth Contribution (%)
#     Row 13 : Total Revenue Growth (%) = Comp + New Store/M&A Contrib
#     Row 14 : Gross Margin (%)
#     Row 15 : SG&A Expense % of Revenue (excl. D&A & Impairment)
#     Row 16 : D&A % of Revenue
#     Row 17 : Gross Capital Expenditures % of Revenue
#     Row 18 : Sale-Leaseback Proceeds % of Revenue
#     Row 19 : Effective Tax Rate (%)
#     Row 20 : Annual Share Repurchases ($M)
#     Row 21 : Dividend Per Share Growth (%)
#   Terminal Parameters (Col C = Bear, Col D = Base, Col E = Bull, Col F = Active):
#     Row 24 : Terminal Growth Rate (g)  -> Active in F24 (DefinedName "TerminalGrowth")
#     Row 25 : Terminal Exit EV/EBITDA Multiple (x) -> Active in F25
#
#   Bear Block Rows 29..42 | Base Block Rows 46..59 | Bull Block Rows 63..76
#   (Uniform 17-row stride: Bear starts 29, Base starts 46, Bull starts 63)

SCEN_DRIVERS = {
    # [FY2026E, FY2027E, FY2028E, FY2029E, FY2030E]
    "bear": {
        "new_stores":   [105,    75,     70,     70,     65],
        "comp_traffic": [-0.010, -0.005, 0.002,  0.005,  0.005],
        "comp_ticket":  [0.002,  0.005,  0.008,  0.010,  0.010],
        "new_store_g":  [0.033,  0.028,  0.025,  0.023,  0.021],
        "gm":           [0.361,  0.358,  0.358,  0.359,  0.360],
        "sga_pct":      [0.246,  0.245,  0.244,  0.243,  0.242],
        "da_pct":       [0.0335, 0.0345, 0.0345, 0.0345, 0.0340],
        "capex_pct":    [0.054,  0.048,  0.046,  0.045,  0.044],
        "slb_pct":      [0.012,  0.008,  0.007,  0.007,  0.007],
        "etr":          [0.215,  0.222,  0.225,  0.225,  0.225],
        "buybacks":     [400.0,  350.0,  350.0,  400.0,  450.0],
        "dps_g":        [0.043,  0.030,  0.030,  0.035,  0.035],
    },
    "base": {
        "new_stores":   [110,    90,     90,     90,     90],
        "comp_traffic": [-0.007, 0.010,  0.014,  0.015,  0.014],
        "comp_ticket":  [0.005,  0.012,  0.016,  0.017,  0.016],
        "new_store_g":  [0.034,  0.036,  0.034,  0.030,  0.028],
        "gm":           [0.363,  0.364,  0.366,  0.368,  0.369],
        "sga_pct":      [0.244,  0.239,  0.237,  0.236,  0.235],
        "da_pct":       [0.0330, 0.0340, 0.0340, 0.0335, 0.0330],
        "capex_pct":    [0.053,  0.046,  0.044,  0.042,  0.041],
        "slb_pct":      [0.013,  0.010,  0.009,  0.008,  0.008],
        "etr":          [0.214,  0.220,  0.222,  0.222,  0.222],
        "buybacks":     [450.0,  550.0,  625.0,  700.0,  750.0],
        "dps_g":        [0.043,  0.055,  0.060,  0.060,  0.060],
    },
    "bull": {
        "new_stores":   [112,    100,    105,    105,    105],
        "comp_traffic": [-0.004, 0.018,  0.022,  0.022,  0.020],
        "comp_ticket":  [0.007,  0.018,  0.022,  0.022,  0.020],
        "new_store_g":  [0.035,  0.040,  0.038,  0.036,  0.034],
        "gm":           [0.365,  0.368,  0.371,  0.373,  0.375],
        "sga_pct":      [0.242,  0.235,  0.232,  0.230,  0.228],
        "da_pct":       [0.0325, 0.0330, 0.0330, 0.0325, 0.0320],
        "capex_pct":    [0.052,  0.045,  0.043,  0.041,  0.040],
        "slb_pct":      [0.014,  0.011,  0.010,  0.009,  0.009],
        "etr":          [0.213,  0.218,  0.220,  0.220,  0.220],
        "buybacks":     [500.0,  700.0,  850.0,  950.0,  1050.0],
        "dps_g":        [0.043,  0.070,  0.080,  0.080,  0.080],
    },
}

DRIVER_META = [
    ("Net New Tractor Supply Stores", "Stores", "new_stores", FMT_INT, "Life Out Here 2030 target: 3,200 stores; FY26E ~110, FY27E 85-90 per Q3 2026 call [ASSUMPTION]"),
    ("Comp Store Sales — Traffic Growth", "%", "comp_traffic", FMT_PCT, "Comparable average transaction count growth; Q3 2026 -0.3%, Oct 2026 positive [ASSUMPTION]"),
    ("Comp Store Sales — Ticket Growth", "%", "comp_ticket", FMT_PCT, "Comparable average ticket growth; feed inflation normalization + Direct Sales [ASSUMPTION]"),
    ("Comparable Store Sales Growth (Total)", "%", None, FMT_PCT, "Sum of Comparable Traffic + Ticket growth (Formula)"),
    ("New Stores, Allivet & VIP Petcare Contrib.", "%", "new_store_g", FMT_PCT, "Incremental sales from new stores (<1 yr), VIP Petcare (May 2026), Direct Sales [ASSUMPTION]"),
    ("Total Net Sales Growth", "%", None, FMT_PCT, "Comparable Store Sales + New Store / M&A contribution (Formula)"),
    ("Gross Margin (% of Net Sales)", "%", "gm", FMT_PCT, "Nampa DC freight leverage, >$50M vendor renegotiations, Exclusive Brands & Retail Media [ASSUMPTION]"),
    ("SG&A Expense (% of Net Sales, ex-D&A)", "%", "sga_pct", FMT_PCT, "Includes SBC; reflects >$75M SG&A cuts through FY28 & fixed-cost comp leverage [ASSUMPTION]"),
    ("Depreciation & Amortization (% of Sales)", "%", "da_pct", FMT_PCT, "Reflects Nampa DC opening Q4 2026 & Project Fusion/Garden Center CapEx [ASSUMPTION]"),
    ("Gross Capital Expenditures (% of Sales)", "%", "capex_pct", FMT_PCT, "Moderates from FY25A 5.8% peak post-Nampa DC toward ~4.1% gross / ~3.3% net [ASSUMPTION]"),
    ("Sale-Leaseback Proceeds (% of Sales)", "%", "slb_pct", FMT_PCT, "Proceeds from sale of owned store development properties under SLB program [ASSUMPTION]"),
    ("Effective Income Tax Rate (%)", "%", "etr", FMT_PCT, "FY25A 21.6%, 9M 26A 21.3% (transferable tax credits); normalizes to ~22.2% [ASSUMPTION]"),
    ("Annual Share Repurchases ($M)", "$M", "buybacks", FMT_USD, "Capital return targeting 1.5%-2.5% annual float reduction [ASSUMPTION]"),
    ("Dividend Per Share Growth (%)", "%", "dps_g", FMT_PCT, "FY26E $0.96/sh (+4.3% YoY per Q1-Q4 2026 $0.24 quarterly declarations) [ASSUMPTION]"),
]


def build_revenue_model_tab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Revenue Model")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 12,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — REVENUE & UNIT-ECONOMICS MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | USD Millions, except Store Counts & Per-Store Metrics | As of 2026-11-30",
    )
    style_col_headers(ws, 4, ["Line Item / Operating KPI", "Units"] + PERIOD_HEADERS, sub_labels=["", ""] + PERIOD_DATES)

    # Section A: Store Footprint & "Life Out Here 2030" Expansion Engine (3,200 U.S. Store TAM)
    style_section_hdr(ws, 7, 12, "A. STORE FOOTPRINT & 'LIFE OUT HERE 2030' ROLLOUT ENGINE (3,200 U.S. STORE TAM)")

    # Row 8: Tractor Supply Beginning Stores
    set_label(ws, 8, "Tractor Supply — Beginning Stores", "Stores")
    # Row 9: Net New Tractor Supply Stores
    set_label(ws, 9, "Net New Tractor Supply Stores Opened", "Stores")
    # Row 10: Tractor Supply Ending Stores
    set_label(ws, 10, "Tractor Supply — Ending Stores", "Stores", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    # Row 11: Remaining Runway to 3,200 Store TAM
    set_label(ws, 11, "Remaining Runway to 3,200 U.S. Store TAM", "Stores", indent=1)
    # Row 12: Petsense by Tractor Supply Ending Stores
    set_label(ws, 12, "Petsense by Tractor Supply — Ending Stores", "Stores")
    # Row 13: Total Consolidated Ending Stores
    set_label(ws, 13, "Total Consolidated Ending Stores", "Stores", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    # Row 14: Average Consolidated Stores
    set_label(ws, 14, "Average Consolidated Stores", "Stores")
    # Row 15: Avg. Net Sales per Consolidated Store ($M)
    set_label(ws, 15, "Implied Net Sales per Avg. Consolidated Store", "$M")

    petsense_proj = [135, 135, 135, 135, 135]  # Post-Q3 2026 74-store restructuring; footprint stabilized
    for idx, col in enumerate(DATA_COLS):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        if col in HIST_COLS:
            beg_tsc = [2003, 2147, 2216, 2296, 2364][idx]
            set_cell(ws, 8, col, beg_tsc, FONT_INPUT, INPUT_FILL, FMT_INT, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q Store Count table")
            set_cell(ws, 9, col, HIST_STORES["tsc_open"][idx], FONT_INPUT, INPUT_FILL, FMT_INT, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q (FY22 incl. 81 Orscheln stores)")
            set_cell(ws, 10, col, HIST_STORES["tsc_end"][idx], FONT_INPUT_B, TOTAL_FILL, FMT_INT, BORDER_SUBTOTAL, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q Ending Tractor Supply stores")
            set_cell(ws, 11, col, f"=3200-{cl}10", FONT_FORM, WHITE_FILL, FMT_INT)
            set_cell(ws, 12, col, HIST_STORES["petsense_end"][idx], FONT_INPUT, INPUT_FILL, FMT_INT, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q (74 Petsense closed in Q3 FY26)")
            set_cell(ws, 13, col, f"={cl}10+{cl}12", FONT_FORM_B, TOTAL_FILL, FMT_INT, BORDER_TOTAL)
            if idx == 0:
                set_cell(ws, 14, col, 2260, FONT_INPUT, INPUT_FILL, FMT_INT, comment="Average FY22 stores (FY21 end 2,181 + FY22 end 2,333)/2")
            else:
                set_cell(ws, 14, col, f"=({prev_cl}13+{cl}13)/2", FONT_FORM, WHITE_FILL, FMT_INT)
            set_cell(ws, 15, col, f"={cl}23/{cl}14", FONT_FORM, WHITE_FILL, FMT_DEC2)
        else:
            p_idx = col - 8  # 0..4
            sc_col = get_column_letter(3 + p_idx)  # C..G on Scenarios
            # FY26E begins from FY25A (col F = col 6), FY27E..FY30E begin from prior year col
            base_cl = "F" if p_idx == 0 else prev_cl
            set_cell(ws, 8, col, f"={base_cl}10", FONT_FORM, WHITE_FILL, FMT_INT)
            set_cell(ws, 9, col, f"=Scenarios!{sc_col}8", FONT_LINK, WHITE_FILL, FMT_INT)
            set_cell(ws, 10, col, f"={cl}8+{cl}9", FONT_FORM_B, TOTAL_FILL, FMT_INT, BORDER_SUBTOTAL)
            set_cell(ws, 11, col, f"=3200-{cl}10", FONT_FORM, WHITE_FILL, FMT_INT)
            set_cell(ws, 12, col, petsense_proj[p_idx], FONT_INPUT, INPUT_FILL, FMT_INT, comment="[ASSUMPTION] Petsense footprint stabilized at 135 stores post-Q3 2026 restructuring")
            set_cell(ws, 13, col, f"={cl}10+{cl}12", FONT_FORM_B, TOTAL_FILL, FMT_INT, BORDER_TOTAL)
            set_cell(ws, 14, col, f"=({base_cl}13+{cl}13)/2", FONT_FORM, WHITE_FILL, FMT_INT)
            set_cell(ws, 15, col, f"={cl}23/{cl}14", FONT_FORM, WHITE_FILL, FMT_DEC2)

    # Section B: Comparable Store Sales & Consolidated Revenue Build
    style_section_hdr(ws, 17, 12, "B. COMPARABLE STORE SALES DECOMPOSITION & CONSOLIDATED NET SALES BUILD")
    set_label(ws, 18, "Comparable Store Sales — Traffic (Transactions)", "%")
    set_label(ws, 19, "Comparable Store Sales — Average Ticket", "%")
    set_label(ws, 20, "Comparable Store Sales Growth (Total)", "%", bold=True, fill=SUBHDR_FILL)
    set_label(ws, 21, "New Stores, Allivet & VIP Petcare Contribution", "%")
    set_label(ws, 22, "Total Consolidated Net Sales YoY Growth", "%", bold=True)
    set_label(ws, 23, "Total Consolidated Net Sales", "$M", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    for idx, col in enumerate(DATA_COLS):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        if col in HIST_COLS:
            set_cell(ws, 18, col, HIST_STORES["comp_traffic"][idx], FONT_INPUT, INPUT_FILL, FMT_PCT, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q MD&A")
            set_cell(ws, 19, col, HIST_STORES["comp_ticket"][idx], FONT_INPUT, INPUT_FILL, FMT_PCT, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q MD&A")
            set_cell(ws, 20, col, f"={cl}18+{cl}19", FONT_FORM_B, SUBHDR_FILL, FMT_PCT)
            if idx == 0:
                set_cell(ws, 21, col, 0.053, FONT_INPUT, INPUT_FILL, FMT_PCT, comment="FY22 new store, 53rd week & Orscheln contribution (FY22 total +11.6% vs FY21)")
                set_cell(ws, 22, col, 0.116, FONT_INPUT_B, INPUT_FILL, FMT_PCT, comment="FY22 vs FY21 ($12,731.1M) = +11.6% (53-week fiscal year)")
            elif idx == 4:
                set_cell(ws, 21, col, f"={cl}22-{cl}20", FONT_FORM, WHITE_FILL, FMT_PCT)
                set_cell(ws, 22, col, f"=({cl}23/F23)-1", FONT_FORM_B, WHITE_FILL, FMT_PCT)
            else:
                set_cell(ws, 21, col, f"={cl}22-{cl}20", FONT_FORM, WHITE_FILL, FMT_PCT)
                set_cell(ws, 22, col, f"=({cl}23/{prev_cl}23)-1", FONT_FORM_B, WHITE_FILL, FMT_PCT)
            set_cell(ws, 23, col, HIST_IS["rev"][idx], FONT_INPUT_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Consolidated Statements of Income")
        else:
            p_idx = col - 8
            sc_col = get_column_letter(3 + p_idx)
            base_cl = "F" if p_idx == 0 else prev_cl  # FY26E grows off FY25A (col F)
            set_cell(ws, 18, col, f"=Scenarios!{sc_col}9", FONT_LINK, WHITE_FILL, FMT_PCT)
            set_cell(ws, 19, col, f"=Scenarios!{sc_col}10", FONT_LINK, WHITE_FILL, FMT_PCT)
            set_cell(ws, 20, col, f"=Scenarios!{sc_col}11", FONT_LINK_B, SUBHDR_FILL, FMT_PCT)
            set_cell(ws, 21, col, f"=Scenarios!{sc_col}12", FONT_LINK, WHITE_FILL, FMT_PCT)
            set_cell(ws, 22, col, f"=Scenarios!{sc_col}13", FONT_LINK_B, WHITE_FILL, FMT_PCT)
            set_cell(ws, 23, col, f"={base_cl}23*(1+{cl}22)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)

    # Section C: Disaggregated Net Sales by 5 Major Product Categories (10-K Item 1 & 10-Q MD&A)
    style_section_hdr(ws, 25, 12, "C. NET SALES BY MAJOR PRODUCT CATEGORY (5 DISCLOSED CATEGORIES — 10-K ITEM 1 / 10-Q MD&A)")
    cats = [
        ("Livestock, Equine & Agriculture", "livestock", [0.275, 0.275, 0.275, 0.272, 0.270]),
        ("Companion Animal (incl. Allivet & VIP Petcare)", "companion", [0.245, 0.252, 0.258, 0.264, 0.270]),
        ("Seasonal & Recreation (incl. Garden Centers)", "seasonal", [0.235, 0.233, 0.232, 0.232, 0.232]),
        ("Truck, Tool & Hardware", "hardware", [0.155, 0.152, 0.148, 0.146, 0.144]),
        ("Clothing, Gift & Décor", "clothing", [0.090, 0.088, 0.087, 0.086, 0.084]),
    ]
    # Mix % rows: 26..30, Mix Check: 31; Dollar rows: 32..36, Total: 37
    for c_i, (cname, ckey, proj_mix) in enumerate(cats):
        r_pct = 26 + c_i
        r_usd = 32 + c_i
        set_label(ws, r_pct, f"{cname} — Mix %", "%", indent=1)
        set_label(ws, r_usd, f"{cname} — Net Sales", "$M")
        for idx, col in enumerate(DATA_COLS):
            cl = get_column_letter(col)
            if col in HIST_COLS:
                set_cell(ws, r_pct, col, HIST_CAT_PCT[ckey][idx], FONT_INPUT, INPUT_FILL, FMT_PCT, comment="Source: TSCO FY25/FY24 10-K Item 1 & Q3 FY26 10-Q MD&A product category mix")
            else:
                p_idx = col - 8
                if c_i < 4:
                    set_cell(ws, r_pct, col, proj_mix[p_idx], FONT_INPUT, INPUT_FILL, FMT_PCT, comment="[ASSUMPTION] Mix shift toward Companion Animal (Allivet Pet Rx + VIP Petcare) & C.U.E.")
                else:
                    set_cell(ws, r_pct, col, f"=1-SUM({cl}26:{cl}29)", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, r_usd, col, f"={cl}23*{cl}{r_pct}", FONT_FORM, WHITE_FILL, FMT_USD)

    set_label(ws, 31, "Total Product Category Mix Check (Must Equal 100%)", "%", bold=True, fill=SUBHDR_FILL)
    set_label(ws, 37, "Total Net Sales by Product Category", "$M", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws, 31, col, f"=SUM({cl}26:{cl}30)", FONT_FORM_B, SUBHDR_FILL, FMT_PCT)
        set_cell(ws, 37, col, f"=SUM({cl}32:{cl}36)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)

    # Section D: Geographic Revenue Breakdown (100% United States per Note 13) & Reconciliation Check
    style_section_hdr(ws, 39, 12, "D. GEOGRAPHIC REVENUE DISAGGREGATION (100% U.S. — FY25 10-K NOTE 13) & RECONCILIATION")
    set_label(ws, 40, "United States (49 States — 100% of Net Sales)", "$M")
    set_label(ws, 41, "International", "$M")
    set_label(ws, 42, "Total Net Sales by Geography", "$M", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, 43, "Reconciliation Check: Product Total - Geography Total", "$M", bold=True, fill=SUBHDR_FILL)
    for col in DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws, 40, col, f"={cl}23", FONT_FORM, WHITE_FILL, FMT_USD)
        set_cell(ws, 41, col, 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: FY25 10-K Item 1 & Note 13 — TSCO operates exclusively in the United States")
        set_cell(ws, 42, col, f"=SUM({cl}40:{cl}41)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 43, col, f"={cl}37-{cl}42", FONT_FORM_B, SUBHDR_FILL, FMT_USD)

    # Section E: Key Omnichannel & Loyalty KPIs (Memo)
    style_section_hdr(ws, 45, 12, "E. MEMO: C.U.E., NEIGHBOR'S CLUB & STRATEGIC GROWTH KPIs (DISCLOSED BENCHMARKS)")
    memo_notes = [
        (46, "Neighbor's Club Loyalty Members (M, Est. / Disclosed)", "M", [28.0, 34.0, 38.0, 41.0, 42.0, 43.0, 45.5, 48.0, 50.5, 53.0], FMT_DEC1),
        (47, "C.U.E. (Consumable, Usable, Edible) Est. Share of Sales", "%", [0.40, 0.41, 0.42, 0.43, 0.44, 0.44, 0.45, 0.46, 0.46, 0.47], FMT_PCT),
    ]
    for r, lbl, u, vals, fmt in memo_notes:
        set_label(ws, r, lbl, u)
        for idx, col in enumerate(DATA_COLS):
            c_txt = "Source: TSCO IR / Investor Day / News Releases (2024: >38M; 2025: >41M); forward [ASSUMPTION]" if r == 46 else "Source: TSCO FY25 10-K / Earnings Calls (~40%+ of net sales); forward [ASSUMPTION]"
            set_cell(ws, r, col, vals[idx], FONT_INPUT, INPUT_FILL, fmt, comment=c_txt)

    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 9
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "C6"


def build_income_statement_tab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Income Statement")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 12,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY + NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except Per-Share Data & Ratios | Post-5-for-1 Split Basis | SBC Expensed in SG&A",
    )
    style_col_headers(ws, 4, ["Consolidated Income Statement (GAAP)", "Units"] + PERIOD_HEADERS, sub_labels=["", ""] + PERIOD_DATES)

    # Locked Row Coordinates on Income Statement:
    # 7  : Net Sales (=Revenue Model!23)
    # 8  : YoY Net Sales Growth (%)
    # 9  : Cost of Merchandise Sold
    # 10 : Gross Profit
    # 11 : Gross Margin (%)
    # 12 : Selling, General & Administrative Expenses (excl. D&A & Impairment; incl. SBC)
    # 13 : SG&A % of Net Sales
    # 14 : Depreciation & Amortization
    # 15 : D&A % of Net Sales
    # 16 : Impairment Expense (Petsense Q2 FY26 Restructuring)
    # 17 : Total Operating Expenses (SG&A + D&A + Impairment)
    # 18 : Operating Income (GAAP EBIT)
    # 19 : Operating Margin (GAAP EBIT %)
    # 20 : Interest Expense, Net
    # 21 : Income Before Income Taxes (EBT)
    # 22 : Income Tax Expense
    # 23 : Effective Tax Rate (%)
    # 24 : Net Income (GAAP)
    # 25 : Net Margin (GAAP %)
    # 26 : Weighted-Average Basic Shares (M)
    # 27 : Weighted-Average Diluted Shares (M)
    # 28 : Basic EPS (GAAP, $)
    # 29 : Diluted EPS (GAAP, $)
    # 30 : Dividends Declared per Common Share ($)
    # 32 : MEMO HEADER
    # 33 : Stock-Based Compensation (Embedded in SG&A — NOT Added Back to EBIT/UFCF)
    # 34 : GAAP EBITDA (= EBIT + D&A)
    # 35 : GAAP EBITDA Margin (%)
    # 36 : Non-GAAP Pre-Tax Adjustments (Q2 FY26 Petsense Impairment & VIP Petcare Acq Costs)
    # 37 : Adjusted Operating Income (Non-GAAP)
    # 38 : Adjusted Operating Margin (Non-GAAP %)
    # 39 : Adjusted EBITDA (Non-GAAP)
    # 40 : Adjusted Net Income (Non-GAAP)
    # 41 : Adjusted Diluted EPS (Non-GAAP, $)

    rows_spec = [
        (7,  "Net Sales", "$M", True, 0, TOTAL_FILL, BORDER_SUBTOTAL),
        (8,  "Net Sales YoY Growth (%)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (9,  "Cost of Merchandise Sold", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (10, "Gross Profit", "$M", True, 0, SUBHDR_FILL, BORDER_SUBTOTAL),
        (11, "Gross Margin (%)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (12, "Selling, General & Administrative Expenses (excl. D&A; incl. SBC)", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (13, "SG&A (% of Net Sales)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (14, "Depreciation & Amortization", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (15, "D&A (% of Net Sales)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (16, "Impairment Expense (Petsense Restructuring)", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (17, "Total Operating Expenses", "$M", True, 0, WHITE_FILL, BORDER_SUBTOTAL),
        (18, "Operating Income (GAAP EBIT)", "$M", True, 0, TOTAL_FILL, BORDER_SUBTOTAL),
        (19, "Operating Margin (GAAP EBIT %)", "%", True, 1, WHITE_FILL, BORDER_DATA),
        (20, "Interest Expense, Net", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (21, "Income Before Income Taxes (EBT)", "$M", True, 0, WHITE_FILL, BORDER_SUBTOTAL),
        (22, "Income Tax Expense", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (23, "Effective Income Tax Rate (%)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (24, "Net Income (GAAP)", "$M", True, 0, TOTAL_FILL, BORDER_TOTAL),
        (25, "Net Profit Margin (GAAP %)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (26, "Weighted-Average Basic Shares Outstanding", "M", False, 0, WHITE_FILL, BORDER_DATA),
        (27, "Weighted-Average Diluted Shares Outstanding", "M", True, 0, WHITE_FILL, BORDER_DATA),
        (28, "Basic Earnings Per Share (GAAP)", "$", False, 0, WHITE_FILL, BORDER_DATA),
        (29, "Diluted Earnings Per Share (GAAP)", "$", True, 0, TOTAL_FILL, BORDER_TOTAL),
        (30, "Dividends Declared Per Share", "$", False, 0, WHITE_FILL, BORDER_DATA),
    ]
    for r, lbl, u, bld, ind, fl, brd in rows_spec:
        set_label(ws, r, lbl, u, bold=bld, indent=ind, fill=fl, border=brd)

    style_section_hdr(ws, 32, 12, "MEMO: GAAP EBITDA, STOCK-BASED COMPENSATION & EXPLICIT NON-GAAP RECONCILIATION")
    memo_spec = [
        (33, "Stock-Based Compensation Expense (Embedded in SG&A)", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (34, "GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)", "$M", True, 0, SUBHDR_FILL, BORDER_SUBTOTAL),
        (35, "GAAP EBITDA Margin (%)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (36, "Non-GAAP Pre-Tax Adjustments (Petsense Impair./Restruct. + VIP Acq.)", "$M", False, 0, WHITE_FILL, BORDER_DATA),
        (37, "Adjusted Operating Income (Non-GAAP)", "$M", True, 0, WHITE_FILL, BORDER_SUBTOTAL),
        (38, "Adjusted Operating Margin (Non-GAAP %)", "%", False, 1, WHITE_FILL, BORDER_DATA),
        (39, "Adjusted EBITDA (Non-GAAP; SBC Expensed)", "$M", True, 0, WHITE_FILL, BORDER_SUBTOTAL),
        (40, "Adjusted Net Income (Non-GAAP)", "$M", True, 0, WHITE_FILL, BORDER_SUBTOTAL),
        (41, "Adjusted Diluted EPS (Non-GAAP)", "$", True, 0, SUBHDR_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, ind, fl, brd in memo_spec:
        set_label(ws, r, lbl, u, bold=bld, indent=ind, fill=fl, border=brd)

    for idx, col in enumerate(DATA_COLS):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        if col in HIST_COLS:
            # Link Revenue from Revenue Model
            set_cell(ws, 7, col, f"='Revenue Model'!{cl}23", FONT_LINK_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
            if idx == 0:
                set_cell(ws, 8, col, 0.116, FONT_INPUT, INPUT_FILL, FMT_PCT, comment="FY22 vs FY21 ($12,731.1M) = +11.6% (53-week fiscal year)")
            elif idx == 4:
                set_cell(ws, 8, col, f"=({cl}7/F7)-1", FONT_FORM, WHITE_FILL, FMT_PCT)
            else:
                set_cell(ws, 8, col, f"=({cl}7/{prev_cl}7)-1", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 9, col, HIST_IS["cogs"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q")
            set_cell(ws, 10, col, f"={cl}7-{cl}9", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 11, col, f"={cl}10/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 12, col, HIST_IS["sga"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q (incl. SBC; excl. D&A)")
            set_cell(ws, 13, col, f"={cl}12/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 14, col, HIST_IS["da"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q")
            set_cell(ws, 15, col, f"={cl}14/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 16, col, HIST_IS["impair"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Q3 FY26 10-Q Note 11 — Q2 2026 Petsense impairment ($62.747M)")
            set_cell(ws, 17, col, f"=SUM({cl}12,{cl}14,{cl}16)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 18, col, f"={cl}10-{cl}17", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 19, col, f"={cl}18/{cl}7", FONT_FORM_B, WHITE_FILL, FMT_PCT)
            set_cell(ws, 20, col, HIST_IS["int_net"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Interest expense, net")
            set_cell(ws, 21, col, f"={cl}18-{cl}20", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 22, col, HIST_IS["tax"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Income tax expense")
            set_cell(ws, 23, col, f"={cl}22/{cl}21", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 24, col, f"={cl}21-{cl}22", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
            set_cell(ws, 25, col, f"={cl}24/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 26, col, HIST_IS["basic_sh"][idx], FONT_INPUT, INPUT_FILL, FMT_DEC1, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q (post-5-for-1 split basis)")
            set_cell(ws, 27, col, HIST_IS["dil_sh"][idx], FONT_INPUT_B, INPUT_FILL, FMT_DEC1, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q (post-5-for-1 split basis)")
            set_cell(ws, 28, col, f"={cl}24/{cl}26", FONT_FORM, WHITE_FILL, FMT_USD2)
            set_cell(ws, 29, col, f"={cl}24/{cl}27", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
            set_cell(ws, 30, col, HIST_IS["dps"][idx], FONT_INPUT, INPUT_FILL, FMT_USD2, comment="Source: FY25/FY24 10-K & Q3 FY26 10-Q (split-adjusted quarterly dividends)")
            # Memo lines
            set_cell(ws, 33, col, HIST_IS["sbc"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Cash Flow Statement SBC expense (embedded in SG&A above)")
            set_cell(ws, 34, col, f"={cl}18+{cl}14", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 35, col, f"={cl}34/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 36, col, HIST_IS["nongaap_adj"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Q3 FY26 10-Q MD&A Non-GAAP Reconciliation ($71.67M Petsense + $9.54M VIP Petcare)")
            set_cell(ws, 37, col, f"={cl}18+{cl}36", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 38, col, f"={cl}37/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 39, col, f"={cl}37+{cl}14", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            # Tax effect on Non-GAAP adjustment: exact $18.433M in 9M 26 (22.7% effective tax rate on adjustment)
            set_cell(ws, 40, col, f"={cl}24+{cl}36*(1-0.227)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 41, col, f"={cl}40/{cl}27", FONT_FORM_B, SUBHDR_FILL, FMT_USD2, BORDER_SUBTOTAL)
        else:
            p_idx = col - 8  # 0..4 (FY26E..FY30E)
            sc_col = get_column_letter(3 + p_idx)
            base_cl = "F" if p_idx == 0 else prev_cl  # FY26E compares to FY25A (col F)
            set_cell(ws, 7, col, f"='Revenue Model'!{cl}23", FONT_LINK_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 8, col, f"=({cl}7/{base_cl}7)-1", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 9, col, f"={cl}7*(1-Scenarios!{sc_col}14)", FONT_FORM, WHITE_FILL, FMT_USD)
            set_cell(ws, 10, col, f"={cl}7-{cl}9", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 11, col, f"={cl}10/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 12, col, f"={cl}7*Scenarios!{sc_col}15", FONT_FORM, WHITE_FILL, FMT_USD)
            set_cell(ws, 13, col, f"={cl}12/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 14, col, f"={cl}7*Scenarios!{sc_col}16", FONT_FORM, WHITE_FILL, FMT_USD)
            set_cell(ws, 15, col, f"={cl}14/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            # Impairment: $62.747M recorded in Q2 2026 (in FY26E), $0 thereafter
            imp_val = 62.747 if p_idx == 0 else 0.0
            set_cell(ws, 16, col, imp_val, FONT_INPUT, INPUT_FILL, FMT_USD, comment="FY26E reflects actual Q2 2026 Petsense impairment ($62.747M); $0 assumed FY27E-FY30E [ASSUMPTION]")
            set_cell(ws, 17, col, f"=SUM({cl}12,{cl}14,{cl}16)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 18, col, f"={cl}10-{cl}17", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 19, col, f"={cl}18/{cl}7", FONT_FORM_B, WHITE_FILL, FMT_PCT)
            # Interest Expense, Net (non-circular: linked to prior-period ending debt & cash!)
            # Blended interest rate ~4.35% on carrying corporate debt (weighted avg of 1.75%/$650M, 3.70%/$150M, 5.20%/$500M, 5.25%/$750M, ~4.7% revolver = ~4.15% + unused fees + fin lease int - cash yield 3.5%)
            # For FY26E: 9M actual $55.6M + Q4 ~$25.4M (full quarter of Aug 2026 $500M 5.20% notes) = ~$81.0M -> formula using Q3 BS debt (col G) or FY25 BS
            if p_idx == 0:
                set_cell(ws, 20, col, "='Balance Sheet'!G29*0.0365", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] FY26E net interest (~$81.4M) = 9M actual $55.6M + Q4 run-rate incl. Aug 2026 $500M 5.20% Senior Notes")
            else:
                set_cell(ws, 20, col, f"=('Balance Sheet'!{prev_cl}29+'Balance Sheet'!{prev_cl}26+'Balance Sheet'!{prev_cl}30)*0.0435-'Balance Sheet'!{prev_cl}7*0.035", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Beginning-of-period debt × 4.35% blended coupon less beginning cash × 3.5% yield (non-circular)")
            set_cell(ws, 21, col, f"={cl}18-{cl}20", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 22, col, f"=MAX(0,{cl}21*Scenarios!{sc_col}19)", FONT_FORM, WHITE_FILL, FMT_USD)
            set_cell(ws, 23, col, f"={cl}22/{cl}21", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 24, col, f"={cl}21-{cl}22", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
            set_cell(ws, 25, col, f"={cl}24/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            # Shares: driven by buybacks (at assumed rising repurchase price) + modest RSU issuance (~1.8M/yr)
            # FY26E weighted avg diluted shares: 9M actual 524.9M, Q4 ~519M -> FY26E avg ~522.5M
            if p_idx == 0:
                set_cell(ws, 26, col, 521.3, FONT_INPUT, INPUT_FILL, FMT_DEC1, comment="[ASSUMPTION] FY26E weighted-avg basic shares (9M actual 523.7M; Q3 end 518.6M)")
                set_cell(ws, 27, col, 522.5, FONT_INPUT_B, INPUT_FILL, FMT_DEC1, comment="[ASSUMPTION] FY26E weighted-avg diluted shares (9M actual 524.9M; Q3 521.5M)")
            else:
                # Repurchase price escalates gently from $43 (FY27E) to $55 (FY30E) -> shares retired = buybacks / avg price, net of 1.6M RSU vesting
                rep_px = [43.0, 47.0, 51.0, 55.0][p_idx - 1]
                set_cell(ws, 26, col, f"={prev_cl}26-Scenarios!{sc_col}20/{rep_px}+1.6", FONT_FORM, WHITE_FILL, FMT_DEC1)
                set_cell(ws, 27, col, f"={cl}26+2.0", FONT_FORM_B, WHITE_FILL, FMT_DEC1)
            set_cell(ws, 28, col, f"={cl}24/{cl}26", FONT_FORM, WHITE_FILL, FMT_USD2)
            set_cell(ws, 29, col, f"={cl}24/{cl}27", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
            # DPS grows from FY25A ($0.92) via Scenarios!dps_g
            set_cell(ws, 30, col, f"={base_cl}30*(1+Scenarios!{sc_col}21)", FONT_FORM, WHITE_FILL, FMT_USD2)
            # Memo lines
            set_cell(ws, 33, col, f"={cl}7*0.0040", FONT_FORM, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] SBC ~0.40% of Net Sales (~$64M-$81M/yr, in line with 9M 26 run-rate $65M); expensed in SG&A")
            set_cell(ws, 34, col, f"={cl}18+{cl}14", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 35, col, f"={cl}34/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            ng_adj = 81.217 if p_idx == 0 else 0.0
            set_cell(ws, 36, col, ng_adj, FONT_INPUT, INPUT_FILL, FMT_USD, comment="FY26E actual 9M Petsense impairment/restructuring ($71.67M) + VIP Petcare acq costs ($9.54M); $0 FY27E-FY30E")
            set_cell(ws, 37, col, f"={cl}18+{cl}36", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 38, col, f"={cl}37/{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
            set_cell(ws, 39, col, f"={cl}37+{cl}14", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 40, col, f"={cl}24+{cl}36*(1-0.227)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 41, col, f"={cl}40/{cl}27", FONT_FORM_B, SUBHDR_FILL, FMT_USD2, BORDER_SUBTOTAL)

    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 9
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "C6"


def build_cash_flow_tab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Cash Flow Statement")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 12,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Explicit Separation of Gross CapEx, Sale-Leaseback Proceeds & Net CapEx",
    )
    style_col_headers(ws, 4, ["Consolidated Statement of Cash Flows", "Units"] + PERIOD_HEADERS, sub_labels=["", ""] + PERIOD_DATES)

    # Locked Row Coordinates on Cash Flow Statement:
    # 7  : Section A Header (Operating)
    # 8  : Net Income (GAAP)
    # 9  : Depreciation & Amortization
    # 10 : Impairment Expense (Non-Cash)
    # 11 : (Gain) / Loss on Disposition of PP&E (Sale-Leaseback Non-Cash Gain)
    # 12 : Stock-Based Compensation Expense
    # 13 : Deferred Income Taxes
    # 14 : Changes in Operating Working Capital & Other Assets/Liabilities
    # 15 : Cash Flows from Operating Activities (CFO)
    # 17 : Section B Header (Investing)
    # 18 : Gross Capital Expenditures
    # 19 : Proceeds from Sale of PP&E (Sale-Leaseback Program)
    # 20 : Business Acquisitions, Net of Cash (Orscheln / Allivet / VIP Petcare)
    # 21 : Other Investing Cash Flows
    # 22 : Cash Flows from Investing Activities (CFI)
    # 24 : Section C Header (Financing)
    # 25 : Net Borrowings / (Repayments) under Debt Facilities
    # 26 : Debt Issuance Costs & Principal Payments under Finance Leases
    # 27 : Repurchase of Common Stock (Open Market Buybacks)
    # 28 : Tax Withholding on Share-Based Awards & Proceeds from Stock Issuance, Net
    # 29 : Cash Dividends Paid to Stockholders
    # 30 : Cash Flows from Financing Activities (CFF)
    # 32 : Net Change in Cash & Cash Equivalents
    # 33 : Beginning Cash & Cash Equivalents
    # 34 : Ending Cash & Cash Equivalents
    # 35 : Cash Tie-Out Check (CF Ending Cash - BS Cash; Must Equal 0.0)
    # 37 : Section D Header (Free Cash Flow Summary)
    # 38 : Levered Free Cash Flow (Standard: CFO - Gross CapEx)
    # 39 : Standard FCF Margin (% of Net Sales)
    # 40 : Levered Free Cash Flow (Net of Sale-Leaseback Proceeds: CFO - Net CapEx)
    # 41 : FCF Conversion (% of GAAP Net Income, Net of SLB)
    # 42 : Net Capital Expenditures (Gross CapEx Less Sale-Leaseback Proceeds)

    style_section_hdr(ws, 7, 12, "A. OPERATING ACTIVITIES")
    op_rows = [
        (8,  "Net Income (GAAP)", "$M", True, WHITE_FILL, BORDER_DATA),
        (9,  "Depreciation & Amortization", "$M", False, WHITE_FILL, BORDER_DATA),
        (10, "Impairment Expense (Non-Cash)", "$M", False, WHITE_FILL, BORDER_DATA),
        (11, "(Gain) / Loss on Disposition of Property & Equipment (SLB)", "$M", False, WHITE_FILL, BORDER_DATA),
        (12, "Stock-Based Compensation Expense", "$M", False, WHITE_FILL, BORDER_DATA),
        (13, "Deferred Income Taxes", "$M", False, WHITE_FILL, BORDER_DATA),
        (14, "Changes in Operating Working Capital & Other", "$M", False, WHITE_FILL, BORDER_DATA),
        (15, "Net Cash Provided by Operating Activities (CFO)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, fl, brd in op_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    style_section_hdr(ws, 17, 12, "B. INVESTING ACTIVITIES")
    inv_rows = [
        (18, "Capital Expenditures (Gross)", "$M", False, WHITE_FILL, BORDER_DATA),
        (19, "Proceeds from Sale of Property & Equipment (Sale-Leasebacks)", "$M", False, WHITE_FILL, BORDER_DATA),
        (20, "Acquisitions, Net of Cash (Orscheln / Allivet / VIP Petcare)", "$M", False, WHITE_FILL, BORDER_DATA),
        (21, "Proceeds from Sale of Business Assets / Other Investing", "$M", False, WHITE_FILL, BORDER_DATA),
        (22, "Net Cash Used in Investing Activities (CFI)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, fl, brd in inv_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    style_section_hdr(ws, 24, 12, "C. FINANCING ACTIVITIES")
    fin_rows = [
        (25, "Net Borrowings / (Repayments) under Debt Facilities", "$M", False, WHITE_FILL, BORDER_DATA),
        (26, "Debt Issuance Costs & Finance Lease Principal Payments", "$M", False, WHITE_FILL, BORDER_DATA),
        (27, "Repurchase of Common Stock (Share Buybacks)", "$M", False, WHITE_FILL, BORDER_DATA),
        (28, "Net Equity Issuance Less Tax Withholding on Share Awards", "$M", False, WHITE_FILL, BORDER_DATA),
        (29, "Cash Dividends Paid to Stockholders", "$M", False, WHITE_FILL, BORDER_DATA),
        (30, "Net Cash Used in Financing Activities (CFF)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, fl, brd in fin_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    set_label(ws, 32, "Net Increase / (Decrease) in Cash & Cash Equivalents", "$M", bold=True, fill=WHITE_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, 33, "Cash & Cash Equivalents at Beginning of Period", "$M", bold=False)
    set_label(ws, 34, "Cash & Cash Equivalents at End of Period", "$M", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws, 35, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", "$M", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    style_section_hdr(ws, 37, 12, "D. FREE CASH FLOW & CAPITAL INTENSITY METRICS (MEMO)")
    fcf_rows = [
        (38, "Levered Free Cash Flow (Standard: CFO - Gross CapEx)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (39, "Standard Levered FCF Margin (% of Net Sales)", "%", False, WHITE_FILL, BORDER_DATA),
        (40, "Levered FCF incl. Sale-Leaseback Proceeds (CFO - Net CapEx)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
        (41, "FCF Conversion (% of GAAP Net Income, Net of SLB)", "%", False, WHITE_FILL, BORDER_DATA),
        (42, "Net Capital Expenditures (Gross CapEx - SLB Proceeds)", "$M", False, WHITE_FILL, BORDER_DATA),
    ]
    for r, lbl, u, bld, fl, brd in fcf_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    for idx, col in enumerate(DATA_COLS):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        if col in HIST_COLS:
            set_cell(ws, 8,  col, f"='Income Statement'!{cl}24", FONT_LINK_B, WHITE_FILL, FMT_USD)
            set_cell(ws, 9,  col, f"='Income Statement'!{cl}14", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 10, col, f"='Income Statement'!{cl}16", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 11, col, HIST_CF["gain_ppe"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Statement of Cash Flows")
            set_cell(ws, 12, col, f"='Income Statement'!{cl}33", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 13, col, HIST_CF["def_tax_cf"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q")
            set_cell(ws, 14, col, HIST_CF["wc_other"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q (sum of ΔWorking Capital & Other operating)")
            set_cell(ws, 15, col, f"=SUM({cl}8:{cl}14)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 18, col, HIST_CF["capex"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Capital expenditures")
            set_cell(ws, 19, col, HIST_CF["slb_proc"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Proceeds from sale of PP&E (SLB)")
            set_cell(ws, 20, col, HIST_CF["acq"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Orscheln FY22 ($390.8M), Allivet FY25 ($139.9M), VIP Petcare Q2 26 ($129.8M)")
            set_cell(ws, 21, col, HIST_CF["other_cfi"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: FY24 10-K Proceeds from sale of business assets")
            set_cell(ws, 22, col, f"=SUM({cl}18:{cl}21)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 25, col, HIST_CF["debt_net"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Borrowings less Repayments under debt facilities (10-K / 10-Q)")
            set_cell(ws, 26, col, round(HIST_CF["debt_costs"][idx] + HIST_CF["fin_lease_p"][idx], 3), FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Debt issuance costs + Finance lease principal payments")
            set_cell(ws, 27, col, HIST_CF["buybacks"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Repurchase of common stock (10-K / 10-Q)")
            set_cell(ws, 28, col, round(HIST_CF["tax_withhold"][idx] + HIST_CF["eq_iss"][idx], 3), FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Net proceeds from stock issuance less tax withholding on vested awards")
            set_cell(ws, 29, col, HIST_CF["div"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Cash dividends paid to stockholders (10-K / 10-Q)")
            set_cell(ws, 30, col, f"=SUM({cl}25:{cl}29)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 32, col, f"={cl}15+{cl}22+{cl}30", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 33, col, HIST_CF["beg_cash"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="Source: Beginning cash per Consolidated Statement of Cash Flows")
            set_cell(ws, 34, col, f"={cl}33+{cl}32", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
            set_cell(ws, 35, col, f"={cl}34-'Balance Sheet'!{cl}7", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
        else:
            p_idx = col - 8  # 0..4 (FY26E..FY30E)
            sc_col = get_column_letter(3 + p_idx)
            base_cl = "F" if p_idx == 0 else prev_cl  # FY26E rolls forward from FY25A (col F)!!

            set_cell(ws, 8,  col, f"='Income Statement'!{cl}24", FONT_LINK_B, WHITE_FILL, FMT_USD)
            set_cell(ws, 9,  col, f"='Income Statement'!{cl}14", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 10, col, f"='Income Statement'!{cl}16", FONT_LINK, WHITE_FILL, FMT_USD)
            # Non-cash SLB gain (~35% of SLB proceeds in FY26E, tapering to ~25% in FY27E-FY30E, matching BS PP&E book value disposal!)
            slb_gain_ratio = 0.38 if p_idx == 0 else 0.25
            set_cell(ws, 11, col, f"=-{cl}19*{slb_gain_ratio}", FONT_FORM, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Non-cash gain on SLB disposals (~25%-38% of proceeds; reduces PP&E book value consistently on BS)")
            set_cell(ws, 12, col, f"='Income Statement'!{cl}33", FONT_LINK, WHITE_FILL, FMT_USD)
            # Deferred tax liability change ties directly to BS Deferred Income Taxes (Row 32)
            set_cell(ws, 13, col, f"='Balance Sheet'!{cl}32-'Balance Sheet'!{base_cl}32", FONT_LINK, WHITE_FILL, FMT_USD)
            # Working Capital & Other Operating CF ties EXACTLY to BS operating asset/liability changes!
            # ΔWC = -(ΔInv + ΔPrepaids + ΔTaxRec + ΔOtherNCA + ΔROU) + (ΔAP + ΔAccrComp + ΔOtherAccr + ΔTaxPay + ΔCurrOpL + ΔLTOpL + ΔOtherLTL)
            # Notice: Operating lease ROU Assets (row 13) and Operating Lease Liabilities (rows 27 + 31) move together, plus net non-cash rent accrual!
            # Also note: in FY26E, VIP Petcare acquisition added ~$102.6M Goodwill/Intangibles (and Petsense wrote off $33.2M goodwill/intangibles, net +$69.4M);
            # plus net cash acq -$129.8M already in CFI! Let's link BS Goodwill/Intangibles directly so CFO WC reflects pure operating WC!
            wc_formula = (
                f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{base_cl}8)"
                f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{base_cl}9)"
                f"-('Balance Sheet'!{cl}10-'Balance Sheet'!{base_cl}10)"
                f"-('Balance Sheet'!{cl}15-'Balance Sheet'!{base_cl}15)"
                f"+('Balance Sheet'!{cl}21-'Balance Sheet'!{base_cl}21)"
                f"+('Balance Sheet'!{cl}22-'Balance Sheet'!{base_cl}22)"
                f"+('Balance Sheet'!{cl}23-'Balance Sheet'!{base_cl}23)"
                f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{base_cl}24)"
                f"+('Balance Sheet'!{cl}33-'Balance Sheet'!{base_cl}33)"
                f"+(('Balance Sheet'!{cl}27+'Balance Sheet'!{cl}31-'Balance Sheet'!{cl}13)"
                f"-('Balance Sheet'!{base_cl}27+'Balance Sheet'!{base_cl}31-'Balance Sheet'!{base_cl}13))"
            )
            set_cell(ws, 14, col, wc_formula, FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 15, col, f"=SUM({cl}8:{cl}14)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            # Investing
            set_cell(ws, 18, col, f"=-'Income Statement'!{cl}7*Scenarios!{sc_col}17", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 19, col, f"='Income Statement'!{cl}7*Scenarios!{sc_col}18", FONT_LINK, WHITE_FILL, FMT_USD)
            # FY26E includes actual VIP Petcare acquisition ($129.838M net of cash); $0 thereafter
            acq_val = -129.838 if p_idx == 0 else 0.0
            set_cell(ws, 20, col, acq_val, FONT_INPUT, INPUT_FILL, FMT_USD, comment="FY26E actual VIP Petcare acquisition ($129.838M net of cash, Q3 10-Q); $0 assumed FY27E-FY30E [ASSUMPTION]")
            set_cell(ws, 21, col, 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="[ASSUMPTION] No unannounced business asset disposals modeled")
            set_cell(ws, 22, col, f"=SUM({cl}18:{cl}21)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            # Financing
            # Debt net borrowings tie directly to BS Long-Term Debt change (Row 29)
            set_cell(ws, 25, col, f"='Balance Sheet'!{cl}29-'Balance Sheet'!{base_cl}29", FONT_LINK, WHITE_FILL, FMT_USD)
            # Finance lease principal + debt issuance costs tie directly to BS Finance Leases (Rows 26+30)
            set_cell(ws, 26, col, f"=('Balance Sheet'!{cl}26+'Balance Sheet'!{cl}30)-('Balance Sheet'!{base_cl}26+'Balance Sheet'!{base_cl}30)", FONT_LINK, WHITE_FILL, FMT_USD)
            # Share Repurchases driven by Scenarios!20
            set_cell(ws, 27, col, f"=-Scenarios!{sc_col}20", FONT_LINK, WHITE_FILL, FMT_USD)
            # Net equity issuance less tax withholding (small +$5M/yr net ESPP/options)
            set_cell(ws, 28, col, 5.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="[ASSUMPTION] Net ESPP & option exercise proceeds less employee RSU tax withholding (+$5.0M/yr)")
            # Cash Dividends Paid = -(DPS × Basic Shares)
            set_cell(ws, 29, col, f"=-'Income Statement'!{cl}30*'Income Statement'!{cl}26", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 30, col, f"=SUM({cl}25:{cl}29)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 32, col, f"={cl}15+{cl}22+{cl}30", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 33, col, f"={base_cl}34", FONT_FORM, WHITE_FILL, FMT_USD)
            set_cell(ws, 34, col, f"={cl}33+{cl}32", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
            set_cell(ws, 35, col, f"={cl}34-'Balance Sheet'!{cl}7", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)

        # FCF Memo Section (All 10 columns)
        set_cell(ws, 38, col, f"={cl}15+{cl}18", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 39, col, f"={cl}38/'Income Statement'!{cl}7", FONT_FORM, WHITE_FILL, FMT_PCT)
        set_cell(ws, 40, col, f"={cl}15+{cl}18+{cl}19", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 41, col, f"={cl}40/'Income Statement'!{cl}24", FONT_FORM, WHITE_FILL, FMT_PCT)
        set_cell(ws, 42, col, f"=-({cl}18+{cl}19)", FONT_FORM, WHITE_FILL, FMT_USD)

    ws.column_dimensions["A"].width = 54
    ws.column_dimensions["B"].width = 9
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "C6"


def build_balance_sheet_tab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Balance Sheet")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 12,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Corporate Financial Debt Explicitly Separated from ASC 842 Operating Lease Liabilities",
    )
    style_col_headers(ws, 4, ["Consolidated Balance Sheet", "Units"] + BS_HEADERS, sub_labels=["", ""] + PERIOD_DATES)

    # Locked Row Coordinates on Balance Sheet:
    # 6  : Section A Header (Current Assets)
    # 7  : Cash & Cash Equivalents (=CF!34 in proj)
    # 8  : Inventories
    # 9  : Prepaid Expenses & Other Current Assets
    # 10 : Income Taxes Receivable
    # 11 : Total Current Assets
    # 12 : Property & Equipment, Net
    # 13 : Operating Lease Right-of-Use Assets (ASC 842)
    # 14 : Goodwill & Other Intangible Assets
    # 15 : Other Non-Current Assets
    # 16 : Total Non-Current Assets
    # 17 : TOTAL ASSETS
    # 19 : Section B Header (Liabilities)
    # 21 : Accounts Payable
    # 22 : Accrued Employee Compensation
    # 23 : Other Accrued Expenses
    # 24 : Income Taxes Payable
    # 25 : Current Portion of Long-Term Debt
    # 26 : Current Portion of Finance Lease Liabilities
    # 27 : Current Portion of Operating Lease Liabilities (ASC 842)
    # 28 : Total Current Liabilities
    # 29 : Long-Term Debt (Corporate Senior Notes + Revolver)
    # 30 : Finance Lease Liabilities, Less Current Portion
    # 31 : Operating Lease Liabilities, Less Current Portion (ASC 842)
    # 32 : Deferred Income Taxes
    # 33 : Other Long-Term Liabilities
    # 34 : Total Non-Current Liabilities
    # 35 : TOTAL LIABILITIES
    # 37 : Section C Header (Stockholders' Equity)
    # 38 : Common Stock & Additional Paid-In Capital
    # 39 : Treasury Stock
    # 40 : Accumulated Other Comprehensive Income
    # 41 : Retained Earnings
    # 42 : TOTAL STOCKHOLDERS' EQUITY
    # 43 : TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 44 : BALANCE SHEET CHECK (Assets - Liab - Equity; MUST EQUAL 0.00)
    # 46 : Section D Header (Credit, Debt & Working Capital Memo)
    # 47 : Total Corporate Financial Debt (excl. ASC 842 Operating Leases)
    # 48 : Net Corporate Financial Debt (excl. ASC 842 Operating Leases)
    # 49 : Total ASC 842 Operating Lease Liabilities (Current + LT)
    # 50 : Net Corporate Debt / GAAP EBITDA (x)
    # 51 : Inventory Days (DIO)
    # 52 : Accounts Payable Days (DPO)

    style_section_hdr(ws, 6, 12, "A. ASSETS")
    asset_rows = [
        (7,  "Cash & Cash Equivalents", "$M", False, WHITE_FILL, BORDER_DATA),
        (8,  "Inventories", "$M", False, WHITE_FILL, BORDER_DATA),
        (9,  "Prepaid Expenses & Other Current Assets", "$M", False, WHITE_FILL, BORDER_DATA),
        (10, "Income Taxes Receivable", "$M", False, WHITE_FILL, BORDER_DATA),
        (11, "Total Current Assets", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (12, "Property & Equipment, Net", "$M", False, WHITE_FILL, BORDER_DATA),
        (13, "Operating Lease Right-of-Use Assets (ASC 842)", "$M", False, WHITE_FILL, BORDER_DATA),
        (14, "Goodwill & Other Intangible Assets", "$M", False, WHITE_FILL, BORDER_DATA),
        (15, "Other Non-Current Assets", "$M", False, WHITE_FILL, BORDER_DATA),
        (16, "Total Non-Current Assets", "$M", True, WHITE_FILL, BORDER_SUBTOTAL),
        (17, "TOTAL ASSETS", "$M", True, TOTAL_FILL, BORDER_TOTAL),
    ]
    for r, lbl, u, bld, fl, brd in asset_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    style_section_hdr(ws, 19, 12, "B. LIABILITIES")
    liab_rows = [
        (21, "Accounts Payable", "$M", False, WHITE_FILL, BORDER_DATA),
        (22, "Accrued Employee Compensation", "$M", False, WHITE_FILL, BORDER_DATA),
        (23, "Other Accrued Expenses", "$M", False, WHITE_FILL, BORDER_DATA),
        (24, "Income Taxes Payable", "$M", False, WHITE_FILL, BORDER_DATA),
        (25, "Current Portion of Long-Term Debt", "$M", False, WHITE_FILL, BORDER_DATA),
        (26, "Current Portion of Finance Lease Liabilities", "$M", False, WHITE_FILL, BORDER_DATA),
        (27, "Current Portion of Operating Lease Liabilities (ASC 842)", "$M", False, WHITE_FILL, BORDER_DATA),
        (28, "Total Current Liabilities", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (29, "Long-Term Debt (Senior Notes & Revolving Credit Facility)", "$M", False, WHITE_FILL, BORDER_DATA),
        (30, "Finance Lease Liabilities, Less Current Portion", "$M", False, WHITE_FILL, BORDER_DATA),
        (31, "Operating Lease Liabilities, Less Current Portion (ASC 842)", "$M", False, WHITE_FILL, BORDER_DATA),
        (32, "Deferred Income Taxes", "$M", False, WHITE_FILL, BORDER_DATA),
        (33, "Other Long-Term Liabilities", "$M", False, WHITE_FILL, BORDER_DATA),
        (34, "Total Non-Current Liabilities", "$M", True, WHITE_FILL, BORDER_SUBTOTAL),
        (35, "TOTAL LIABILITIES", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, fl, brd in liab_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    style_section_hdr(ws, 37, 12, "C. STOCKHOLDERS' EQUITY")
    eq_rows = [
        (38, "Common Stock & Additional Paid-In Capital", "$M", False, WHITE_FILL, BORDER_DATA),
        (39, "Treasury Stock", "$M", False, WHITE_FILL, BORDER_DATA),
        (40, "Accumulated Other Comprehensive Income (AOCI)", "$M", False, WHITE_FILL, BORDER_DATA),
        (41, "Retained Earnings", "$M", False, WHITE_FILL, BORDER_DATA),
        (42, "TOTAL STOCKHOLDERS' EQUITY", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (43, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", "$M", True, TOTAL_FILL, BORDER_TOTAL),
        (44, "BALANCE SHEET CHECK (Assets - Liabilities - Equity)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, fl, brd in eq_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    style_section_hdr(ws, 46, 12, "D. DEBT, ASC 842 LEASE SEPARATION & WORKING CAPITAL EFFICIENCY MEMO")
    memo_bs = [
        (47, "Total Corporate Financial Debt (LT Debt + Finance Leases, ex-Op. Leases)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (48, "Net Corporate Financial Debt (ex-ASC 842 Operating Leases)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
        (49, "Total ASC 842 Operating Lease Liabilities (Current + Non-Current)", "$M", False, WHITE_FILL, BORDER_DATA),
        (50, "Net Corporate Debt / GAAP EBITDA", "x", True, WHITE_FILL, BORDER_DATA),
        (51, "Inventory Days (DIO = Inventory / COGS × 365)", "Days", False, WHITE_FILL, BORDER_DATA),
        (52, "Accounts Payable Days (DPO = AP / COGS × 365)", "Days", False, WHITE_FILL, BORDER_DATA),
    ]
    for r, lbl, u, bld, fl, brd in memo_bs:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    # Projected Corporate Long-Term Debt trajectory ($M):
    # FY26E: $2,230.3M (reflects Aug 2026 $500M 5.20% Senior Notes; revolver trimmed to ~$150M by YE -> $2,180.3M)
    # FY27E-FY30E: Steady modest debt ($2,180M -> $2,130M -> $2,080M -> $2,080M) keeping Net Debt/EBITDA ~0.8x-1.0x and Cash >= $200M!
    proj_lt_debt = [2180.3, 2180.3, 2130.3, 2080.3, 2080.3]
    proj_dio = [115.0, 113.0, 111.5, 110.0, 109.0]  # FY25A 114.1 days; gradual supply-chain turn improvement
    proj_dpo = [52.0,  52.5,  53.0,  53.0,  53.0]   # FY25A 51.4 days

    for idx, col in enumerate(DATA_COLS):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        if col in HIST_COLS:
            src_c = "Source: TSCO FY25/FY24 10-K & Q3 FY26 10-Q Consolidated Balance Sheets"
            set_cell(ws, 7,  col, HIST_BS["cash"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 8,  col, HIST_BS["inv"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 9,  col, HIST_BS["prepaids"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 10, col, HIST_BS["tax_rec"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 11, col, f"=SUM({cl}7:{cl}10)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 12, col, HIST_BS["ppe_net"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 13, col, HIST_BS["rou_assets"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 14, col, HIST_BS["gw_intang"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 15, col, HIST_BS["other_nca"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 16, col, f"=SUM({cl}12:{cl}15)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 17, col, f"={cl}11+{cl}16", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)

            set_cell(ws, 21, col, HIST_BS["ap"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 22, col, HIST_BS["accr_comp"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 23, col, HIST_BS["other_accr"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 24, col, HIST_BS["tax_pay"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 25, col, 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="No current portion of LT debt per 10-K/10-Q")
            set_cell(ws, 26, col, HIST_BS["curr_fin_l"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 27, col, HIST_BS["curr_op_l"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 28, col, f"=SUM({cl}21:{cl}27)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 29, col, HIST_BS["lt_debt"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 30, col, HIST_BS["lt_fin_l"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 31, col, HIST_BS["lt_op_l"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 32, col, HIST_BS["def_tax_l"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 33, col, HIST_BS["other_ltl"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 34, col, f"=SUM({cl}29:{cl}33)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 35, col, f"={cl}28+{cl}34", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 38, col, HIST_BS["common_apic"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 39, col, HIST_BS["treasury"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 40, col, HIST_BS["aoci"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 41, col, HIST_BS["ret_earn"][idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment=src_c)
            set_cell(ws, 42, col, f"=SUM({cl}38:{cl}41)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 43, col, f"={cl}35+{cl}42", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
            set_cell(ws, 44, col, f"={cl}17-{cl}43", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
        else:
            p_idx = col - 8  # 0..4 (FY26E..FY30E)
            base_cl = "F" if p_idx == 0 else prev_cl  # FY26E rolls forward from FY25A (col F)!

            # Cash links directly from Cash Flow Statement Ending Cash!
            set_cell(ws, 7, col, f"='Cash Flow Statement'!{cl}34", FONT_LINK, WHITE_FILL, FMT_USD)
            # Working capital assets driven by COGS/Revenue
            set_cell(ws, 8, col, f"='Income Statement'!{cl}9*{proj_dio[p_idx]}/365", FONT_LINK, WHITE_FILL, FMT_USD, comment=f"[ASSUMPTION] DIO = {proj_dio[p_idx]:.1f} days")
            set_cell(ws, 9, col, f"='Income Statement'!{cl}7*0.0135", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Prepaids = 1.35% of Net Sales (FY25A 1.30%)")
            set_cell(ws, 10, col, 30.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="[ASSUMPTION] Normalized YE income taxes receivable ($30M vs FY25A $27M)")
            set_cell(ws, 11, col, f"=SUM({cl}7:{cl}10)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)

            # PP&E Net Roll-Forward (EXACT accounting tie-out to Cash Flow Statement!):
            # Ending PP&E = Prior PP&E + Gross CapEx (-CF!18) - Book Value of SLB Assets Sold (CF!19 + CF!11) - D&A (IS!14) - Fixed-Asset Impairment (in FY26E: $62.747M - $33.161M GW/Intang impair = $29.586M)
            if p_idx == 0:
                # Note: FY26E VIP Petcare acquisition ($129.838M) allocated: $129.838M to Goodwill/Intangibles net of Petsense $33.161M goodwill/intang impairment ->
                # Exact accounting conservation: ΔPPE + ΔGW_Intang = (-CapEx) - (SLB_Proc + Gain_SLB) - D&A - Impair - (-Acq_Cash)
                # Let's make sure the split between Row 12 (PP&E) and Row 14 (Goodwill & Intangibles) sums EXACTLY to total investing + non-cash asset changes!
                # Row 14 (GW & Intang) in FY26E = FY25A ($398.755M) + VIP Petcare ($129.838M) - Petsense GW/Intang Impairment ($33.161M) = $495.432M (matches Q3 actual $501.4M within $6M!)
                # Then Row 12 (PP&E) in FY26E = Prior PP&E - CF!18 - (CF!19 + CF!11) - IS!14 - (IS!16 - 33.161)!!
                set_cell(ws, 12, col, f"={base_cl}12-'Cash Flow Statement'!{cl}18-('Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}11)-'Income Statement'!{cl}14-('Income Statement'!{cl}16-33.161)", FONT_LINK, WHITE_FILL, FMT_USD, comment="Exact PP&E roll-forward: Prior + Gross CapEx - NBV of SLB Disposals - D&A - Petsense Long-Lived Impairment ($29.586M)")
                set_cell(ws, 14, col, f"={base_cl}14-'Cash Flow Statement'!{cl}20-33.161", FONT_LINK, WHITE_FILL, FMT_USD, comment="FY25A ($398.8M) + VIP Petcare Acq ($129.8M) - Petsense GW/Intang Impairment ($33.2M)")
            else:
                set_cell(ws, 12, col, f"={base_cl}12-'Cash Flow Statement'!{cl}18-('Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}11)-'Income Statement'!{cl}14", FONT_LINK, WHITE_FILL, FMT_USD, comment="Exact PP&E roll-forward: Prior + Gross CapEx - NBV of SLB Disposals - D&A")
                set_cell(ws, 14, col, f"={base_cl}14-'Cash Flow Statement'!{cl}20", FONT_LINK, WHITE_FILL, FMT_USD)

            # Operating Lease ROU Assets scale with Tractor Supply store count (~$1.65M per ending store -> grows with new leased/SLB stores)
            set_cell(ws, 13, col, f"='Revenue Model'!{cl}10*1.70", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] ASC 842 ROU assets scale with Tractor Supply store count (~$1.70M/store)")
            set_cell(ws, 15, col, f"='Income Statement'!{cl}7*0.0045", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Other non-current assets ~0.45% of Net Sales")
            set_cell(ws, 16, col, f"=SUM({cl}12:{cl}15)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 17, col, f"={cl}11+{cl}16", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)

            # Liabilities
            set_cell(ws, 21, col, f"='Income Statement'!{cl}9*{proj_dpo[p_idx]}/365", FONT_LINK, WHITE_FILL, FMT_USD, comment=f"[ASSUMPTION] DPO = {proj_dpo[p_idx]:.1f} days")
            set_cell(ws, 22, col, f"='Income Statement'!{cl}7*0.0072", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Accrued employee comp ~0.72% of Net Sales")
            set_cell(ws, 23, col, f"='Income Statement'!{cl}7*0.0430", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Other accrued expenses ~4.30% of Net Sales")
            set_cell(ws, 24, col, 0.0, FONT_INPUT, INPUT_FILL, FMT_USD)
            set_cell(ws, 25, col, 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="No near-term debt maturities until 2029 ($150M 3.70% Senior Notes)")
            set_cell(ws, 26, col, 10.6 if p_idx == 0 else 10.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="[ASSUMPTION] Current portion of finance leases (~$10M)")
            # ASC 842 Operating Lease Liabilities (~105.2% of ROU assets, matching FY25A 4141.7/3938.4 = 105.16% & Q3 26 4431.8/4220.1 = 105.02%)
            set_cell(ws, 27, col, f"={cl}13*0.112", FONT_FORM, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Current operating lease liabilities ~11.2% of ROU assets")
            set_cell(ws, 28, col, f"=SUM({cl}21:{cl}27)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)

            set_cell(ws, 29, col, proj_lt_debt[p_idx], FONT_INPUT, INPUT_FILL, FMT_USD, comment="[ASSUMPTION] Corporate LT debt (incl. Aug 2026 $500M 5.20% Senior Notes; gradual revolver paydown)")
            set_cell(ws, 30, col, 47.4 if p_idx == 0 else 45.0, FONT_INPUT, INPUT_FILL, FMT_USD, comment="[ASSUMPTION] Long-term finance lease liabilities (~$45M)")
            set_cell(ws, 31, col, f"={cl}13*0.939", FONT_FORM, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] LT operating lease liabilities ~93.9% of ROU assets (Total Op. Leases = 105.1% of ROU)")
            set_cell(ws, 32, col, f"={base_cl}32+8.0", FONT_FORM, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Modest deferred tax liability growth (+$8M/yr)")
            set_cell(ws, 33, col, f"='Income Statement'!{cl}7*0.0102", FONT_LINK, WHITE_FILL, FMT_USD, comment="[ASSUMPTION] Other LT liabilities (self-insurance, etc.) ~1.02% of Net Sales")
            set_cell(ws, 34, col, f"=SUM({cl}29:{cl}33)", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 35, col, f"={cl}28+{cl}34", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

            # Equity Roll-Forward (100% Exact Reconciliation to IS & CF!)
            # Common Stock & APIC = Prior + SBC (IS!33) + Net Equity Issuance/Withholding (CF!28)
            set_cell(ws, 38, col, f"={base_cl}38+'Income Statement'!{cl}33+'Cash Flow Statement'!{cl}28", FONT_LINK, WHITE_FILL, FMT_USD)
            # Treasury Stock = Prior + Share Repurchases (CF!27, which is negative!)
            set_cell(ws, 39, col, f"={base_cl}39+'Cash Flow Statement'!{cl}27", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 40, col, f"={base_cl}40", FONT_FORM, WHITE_FILL, FMT_USD)
            # Retained Earnings = Prior + GAAP Net Income (IS!24) + Dividends Paid (CF!29, negative!)
            set_cell(ws, 41, col, f"={base_cl}41+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}29", FONT_LINK, WHITE_FILL, FMT_USD)
            set_cell(ws, 42, col, f"=SUM({cl}38:{cl}41)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
            set_cell(ws, 43, col, f"={cl}35+{cl}42", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
            set_cell(ws, 44, col, f"={cl}17-{cl}43", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)

        # Credit & Working Capital Memo (All 10 columns)
        set_cell(ws, 47, col, f"={cl}25+{cl}26+{cl}29+{cl}30", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 48, col, f"={cl}47-{cl}7", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 49, col, f"={cl}27+{cl}31", FONT_FORM, WHITE_FILL, FMT_USD)
        set_cell(ws, 50, col, f"={cl}48/'Income Statement'!{cl}34", FONT_FORM_B, WHITE_FILL, FMT_MULT2)
        set_cell(ws, 51, col, f"={cl}8/'Income Statement'!{cl}9*365", FONT_FORM, WHITE_FILL, FMT_DEC1)
        set_cell(ws, 52, col, f"={cl}21/'Income Statement'!{cl}9*365", FONT_FORM, WHITE_FILL, FMT_DEC1)

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 9
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "C6"


def build_scenarios_tab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 8,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — SCENARIO MANAGER & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) Driving Statements & DCF",
    )

    # Row 4: Single Case Selector
    set_label(ws, 4, "ACTIVE SCENARIO SELECTOR (1 = Bear, 2 = Base, 3 = Bull)", "Switch", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    c_case = set_cell(ws, 4, 2, 2, FONT_INPUT_B, TOTAL_FILL, FMT_INT, BORDER_TOTAL, ALIGN_C, comment="Single workbook-wide scenario switch: 1=Bear Case, 2=Base Case, 3=Bull Case")
    # Put Unit/Switch label in Col A, selector in B4, label in C4 (matching canonical Case at Scenarios!B4)
    ws.cell(4, 1, "ACTIVE SCENARIO SELECTOR (1=Bear, 2=Base, 3=Bull)").font = FONT_LABEL_B
    ws.cell(4, 1).fill = TOTAL_FILL
    ws.cell(4, 1).border = BORDER_TOTAL
    set_cell(ws, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', FONT_FORM_B, TOTAL_FILL, None, BORDER_TOTAL, ALIGN_C)
    ws.merge_cells("D4:H4")
    c_note = ws.cell(4, 4, "Toggle cell B4 between 1, 2, and 3 to dynamically recalculate all 9 tabs (IS, BS, CF, Revenue, DCF, Valuation Summary).")
    c_note.font = FONT_ITAL
    c_note.fill = SUBHDR_FILL
    c_note.alignment = ALIGN_L
    ws.row_dimensions[4].height = 22

    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Case"
    ws.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios!$B$4")

    # Section A: Active Case Drivers (Rows 7..21)
    style_section_hdr(ws, 6, 8, "A. ACTIVE CASE OPERATING DRIVERS (DYNAMICALLY SELECTED VIA INDEX FROM BLOCKS BELOW)")
    style_col_headers(ws, 7, ["Operating Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Tag"])

    for d_idx, (lbl, unit, key, fmt, note) in enumerate(DRIVER_META):
        r = 8 + d_idx
        is_tot = key is None
        set_label(ws, r, lbl, unit, bold=is_tot, fill=SUBHDR_FILL if is_tot else WHITE_FILL)
        for p_idx in range(5):
            col = 3 + p_idx
            cl = get_column_letter(col)
            if key == None and d_idx == 3:  # Total Comp = Traffic + Ticket
                set_cell(ws, r, col, f"={cl}9+{cl}10", FONT_FORM_B, SUBHDR_FILL, fmt)
            elif key == None and d_idx == 5:  # Total Rev Growth = Comp + New Store/M&A
                set_cell(ws, r, col, f"={cl}11+{cl}12", FONT_FORM_B, SUBHDR_FILL, fmt)
            else:
                # Pull from Bear(row 29+d_idx), Base(row 46+d_idx), Bull(row 63+d_idx) via CHOOSE
                r_bear = 29 + d_idx
                r_base = 46 + d_idx
                r_bull = 63 + d_idx
                set_cell(ws, r, col, f"=CHOOSE(INT($B$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})", FONT_FORM, WHITE_FILL, fmt)
        c_n = ws.cell(r, 8, note)
        c_n.font = FONT_ITAL
        c_n.alignment = ALIGN_L
        c_n.border = BORDER_DATA

    # Section B: Terminal Valuation Parameters (Rows 23..25)
    style_section_hdr(ws, 23, 8, "B. TERMINAL VALUATION PARAMETERS BY SCENARIO")
    # Row 24: Terminal Growth Rate (g) | Col C=Bear, Col D=Base, Col E=Bull, Col F=Active
    set_label(ws, 24, "Terminal Perpetuity Growth Rate (g)", "%", bold=True, fill=SUBHDR_FILL)
    set_cell(ws, 24, 3, 0.0200, FONT_INPUT, INPUT_FILL, FMT_PCT2, comment="[ASSUMPTION] Bear Case terminal g = 2.00% (<= long-run inflation)")
    set_cell(ws, 24, 4, 0.0250, FONT_INPUT, INPUT_FILL, FMT_PCT2, comment="[ASSUMPTION] Base Case terminal g = 2.50% (in line with U.S. long-run nominal GDP/rural population growth; < 4.94% Rf)")
    set_cell(ws, 24, 5, 0.0275, FONT_INPUT, INPUT_FILL, FMT_PCT2, comment="[ASSUMPTION] Bull Case terminal g = 2.75% (durable store/B2B/Pet Rx expansion)")
    set_cell(ws, 24, 6, "=CHOOSE(INT($B$4),C24,D24,E24)", FONT_FORM_B, TOTAL_FILL, FMT_PCT2, BORDER_SUBTOTAL)
    ws.cell(24, 7, "Bear | Base | Bull | Active").font = FONT_ITAL
    ws.cell(24, 8, "Strictly < WACC and <= 3.5% [ASSUMPTION]").font = FONT_ITAL

    set_label(ws, 25, "Terminal Exit EV / EBITDA Multiple", "x", bold=True, fill=SUBHDR_FILL)
    set_cell(ws, 25, 3, 10.5, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Bear Case exit EV/EBITDA = 10.5x (trough hardlines multiple)")
    set_cell(ws, 25, 4, 12.5, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Base Case exit EV/EBITDA = 12.5x (discount to 15.8x core hardlines peer median ex-leases)")
    set_cell(ws, 25, 5, 14.0, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Bull Case exit EV/EBITDA = 14.0x (rerating toward LOW/AZO/HD historical range)")
    set_cell(ws, 25, 6, "=CHOOSE(INT($B$4),C25,D25,E25)", FONT_FORM_B, TOTAL_FILL, FMT_MULT, BORDER_SUBTOTAL)
    ws.cell(25, 7, "Bear | Base | Bull | Active").font = FONT_ITAL
    ws.cell(25, 8, "Cross-checked vs. Comparable Companies ex-leases").font = FONT_ITAL

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$24")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$24")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$24")
    add_defined_name(wb, "TerminalGrowth", "Scenarios!$F$24")

    # Stacked Bear / Base / Bull Input Blocks (Uniform 17-Row Stride)
    blocks = [
        ("C. BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged Rural Consumer Pressure, Comp Stagnation & Tariff Margin Drag", "bear", 27),
        ("D. BASE CASE ASSUMPTIONS (Case = 2) — Reaffirmed FY26 Guidance, Self-Help Margin Recovery to 9.8% & 90 Stores/Yr", "base", 44),
        ("E. BULL CASE ASSUMPTIONS (Case = 3) — Life Out Here 2030 Execution: Direct Sales, Pet Rx & 10.7% EBIT Margin", "bull", 61),
    ]
    for title, bkey, hdr_row in blocks:
        style_section_hdr(ws, hdr_row, 8, title)
        style_col_headers(ws, hdr_row + 1, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes"])
        start_r = hdr_row + 2
        for d_idx, (lbl, unit, key, fmt, note) in enumerate(DRIVER_META):
            r = start_r + d_idx
            is_tot = key is None
            set_label(ws, r, lbl, unit, bold=is_tot, fill=SUBHDR_FILL if is_tot else WHITE_FILL)
            for p_idx in range(5):
                col = 3 + p_idx
                cl = get_column_letter(col)
                if key is None and d_idx == 3:
                    set_cell(ws, r, col, f"={cl}{start_r+1}+{cl}{start_r+2}", FONT_FORM_B, SUBHDR_FILL, fmt)
                elif key is None and d_idx == 5:
                    set_cell(ws, r, col, f"={cl}{start_r+3}+{cl}{start_r+4}", FONT_FORM_B, SUBHDR_FILL, fmt)
                else:
                    val = SCEN_DRIVERS[bkey][key][p_idx]
                    set_cell(ws, r, col, val, FONT_INPUT, INPUT_FILL, fmt, comment=f"{bkey.upper()} Case driver: {note}")
            c_n = ws.cell(r, 8, note)
            c_n.font = FONT_ITAL
            c_n.border = BORDER_DATA

    # Section F: Live Active Scenario Output Dashboard (Rows 78..85)
    style_section_hdr(ws, 78, 8, "F. LIVE ACTIVE SCENARIO FINANCIAL OUTPUTS (LINKED TO STATEMENTS)")
    style_col_headers(ws, 79, ["Active Case Output Metric", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25A-30E CAGR / Avg"])
    out_rows = [
        (80, "Total Net Sales", "$M", "='Income Statement'!{cl}7", FMT_USD, "=(G80/'Income Statement'!F7)^(1/5)-1", FMT_PCT),
        (81, "Operating Income (GAAP EBIT)", "$M", "='Income Statement'!{cl}18", FMT_USD, "=(G81/'Income Statement'!F18)^(1/5)-1", FMT_PCT),
        (82, "GAAP Operating Margin (%)", "%", "='Income Statement'!{cl}19", FMT_PCT, "=AVERAGE(C82:G82)", FMT_PCT),
        (83, "GAAP EBITDA", "$M", "='Income Statement'!{cl}34", FMT_USD, "=(G83/'Income Statement'!F34)^(1/5)-1", FMT_PCT),
        (84, "GAAP Diluted EPS", "$", "='Income Statement'!{cl}29", FMT_USD2, "=(G84/'Income Statement'!F29)^(1/5)-1", FMT_PCT),
        (85, "Levered FCF (Net of Sale-Leasebacks)", "$M", "='Cash Flow Statement'!{cl}40", FMT_USD, "=SUM(C85:G85)", FMT_USD),
    ]
    for r, lbl, u, form_t, fmt, sum_f, sum_fmt in out_rows:
        set_label(ws, r, lbl, u, bold=(r in (80, 81, 84, 85)))
        for p_idx in range(5):
            col = 3 + p_idx
            st_cl = get_column_letter(8 + p_idx)  # H..L on IS/CF
            set_cell(ws, r, col, form_t.format(cl=st_cl), FONT_LINK, WHITE_FILL, fmt)
        set_cell(ws, r, 8, sum_f, FONT_FORM_B, SUBHDR_FILL, sum_fmt)

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 10
    for c in range(3, 8):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.column_dimensions["H"].width = 48
    ws.freeze_panes = "C8"


def build_wacc_tab(wb: openpyxl.Workbook, md: dict) -> None:
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 5,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27",
    )

    rf = round(md["tnx_close_2026_11_27"] / 100.0, 4)  # 4.936% -> 0.0494

    # Section A: Cost of Equity (CAPM)
    style_section_hdr(ws, 4, 5, "A. COST OF EQUITY (CAPM)")
    style_col_headers(ws, 5, ["Component", "Units", "Value", "Source / Basis", "Notes"])
    wacc_eq = [
        (6,  "Risk-Free Rate (US 10-Year Treasury Yield, ^TNX)", "%", rf, FONT_INPUT, INPUT_FILL, FMT_PCT2, "Yahoo Finance (^TNX close 2026-11-27 = 4.936%)", "Matches market close date 2026-11-27"),
        (7,  "Raw 5-Year Monthly Equity Beta (vs. S&P 500)", "x", 0.484, FONT_INPUT, INPUT_FILL, FMT_DEC2, "Yahoo Finance 5Y Monthly Beta (2026-11-27)", "Defensive rural consumables profile (OLS 0.41x)"),
        (8,  "Blume-Adjusted Equity Beta (Forward Applied)", "x", 0.70, FONT_INPUT, INPUT_FILL, FMT_DEC2, "[ASSUMPTION] Blume-adjusted (0.67×0.484 + 0.33×1.0 = 0.65 -> 0.70)", "Conservative forward adjustment vs. HD 0.95 / LOW 0.81 / ORLY 0.55"),
        (9,  "Equity Risk Premium (U.S. ERP)", "%", 0.0500, FONT_INPUT, INPUT_FILL, FMT_PCT2, "[ASSUMPTION] Damodaran / Kroll U.S. Implied ERP", "Institutional U.S. large-cap equity risk premium"),
        (10, "Cost of Equity (Ke = Rf + Beta × ERP)", "%", "=C6+C8*C9", FONT_FORM_B, SUBHDR_FILL, FMT_PCT2, "CAPM Formula", "Required return on TSCO common equity"),
    ]
    for r, lbl, u, val, fnt, fl, fmt, src, note in wacc_eq:
        set_label(ws, r, lbl, u, bold=(r == 10), fill=fl if r == 10 else WHITE_FILL)
        set_cell(ws, r, 3, val, fnt, fl, fmt, BORDER_SUBTOTAL if r == 10 else BORDER_DATA, comment=src if fnt == FONT_INPUT else None)
        ws.cell(r, 4, src).font = FONT_ITAL
        ws.cell(r, 4).border = BORDER_DATA
        ws.cell(r, 5, note).font = FONT_ITAL
        ws.cell(r, 5).border = BORDER_DATA

    # Section B: Cost of Debt & Preferred Stock
    style_section_hdr(ws, 12, 5, "B. COST OF DEBT (CORPORATE FINANCIAL DEBT) & PREFERRED STOCK")
    wacc_debt = [
        (13, "Pre-Tax Cost of Debt (Kd)", "%", 0.0525, FONT_INPUT, INPUT_FILL, FMT_PCT2, "Q3 FY26 10-Q Note 5 (Aug 2026 5.20% Notes & 5.25% Notes)", "Investment Grade Baa1 / BBB marginal borrowing cost"),
        (14, "Marginal Statutory Tax Rate (Federal + State)", "%", 0.2400, FONT_INPUT, INPUT_FILL, FMT_PCT2, "FY25 10-K Note 10 (21% Fed + ~3% State net)", "Marginal tax shield on interest expense"),
        (15, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", "%", "=C13*(1-C14)", FONT_FORM_B, SUBHDR_FILL, FMT_PCT2, "Formula", "After-tax cost of corporate debt"),
        (16, "Cost of Preferred Stock (Kp)", "%", 0.0000, FONT_INPUT, INPUT_FILL, FMT_PCT2, "Q3 FY26 10-Q Balance Sheet ($0 Preferred issued)", "No preferred stock outstanding"),
    ]
    for r, lbl, u, val, fnt, fl, fmt, src, note in wacc_debt:
        set_label(ws, r, lbl, u, bold=(r == 15), fill=fl if r == 15 else WHITE_FILL)
        set_cell(ws, r, 3, val, fnt, fl, fmt, BORDER_SUBTOTAL if r == 15 else BORDER_DATA, comment=src if fnt == FONT_INPUT else None)
        ws.cell(r, 4, src).font = FONT_ITAL
        ws.cell(r, 4).border = BORDER_DATA
        ws.cell(r, 5, note).font = FONT_ITAL
        ws.cell(r, 5).border = BORDER_DATA

    # Section C: 3-Tranche Gross Capitalization Structure (E + D + P; Excludes ASC 842 Operating Leases)
    style_section_hdr(ws, 18, 5, "C. GROSS CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES ASC 842 OPERATING LEASES)")
    style_col_headers(ws, 19, ["Capital Component", "Units", "Market / Carrying ($M)", "Weight (%)", "Source / Link"])
    cap_rows = [
        (20, "Market Value of Equity (Diluted Market Cap, E)", "$M", "=DCF!C14", "=C20/$C$23", "Linked to DCF!C14 (Price × TSM Diluted Shares)"),
        (21, "Total Corporate Gross Debt (D, ex-ASC 842 Op. Leases)", "$M", "=DCF!C15", "=C21/$C$23", "Linked to DCF!C15 (Q3 26 LT Debt $2,230.3M + Fin. Leases $58.0M)"),
        (22, "Preferred Stock (P)", "$M", "=DCF!C16", "=C22/$C$23", "Linked to DCF!C16 ($0.0M)"),
        (23, "Total Gross Capitalization (E + D + P)", "$M", "=SUM(C20:C22)", "=SUM(D20:D22)", "Weights strictly bounded 0%-100%, sum = 100.00%"),
    ]
    for r, lbl, u, v_f, w_f, note in cap_rows:
        is_tot = (r == 23)
        set_label(ws, r, lbl, u, bold=is_tot, fill=TOTAL_FILL if is_tot else WHITE_FILL)
        set_cell(ws, r, 3, v_f, FONT_FORM_B if is_tot else FONT_LINK, TOTAL_FILL if is_tot else WHITE_FILL, FMT_USD, BORDER_SUBTOTAL if is_tot else BORDER_DATA)
        set_cell(ws, r, 4, w_f, FONT_FORM_B if is_tot else FONT_FORM, TOTAL_FILL if is_tot else WHITE_FILL, FMT_PCT2, BORDER_SUBTOTAL if is_tot else BORDER_DATA)
        ws.cell(r, 5, note).font = FONT_ITAL
        ws.cell(r, 5).border = BORDER_DATA

    # Section D: WACC Calculation (Output at C30 per canonical dcf-model convention)
    style_section_hdr(ws, 25, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD")
    style_col_headers(ws, 26, ["WACC Component", "Units", "Weighted Contribution", "Component Rate × Weight", "Notes"])
    wacc_out = [
        (27, "Weighted Cost of Equity (We × Ke)", "%", "=D20*C10", "=C10", "Equity Weight × CAPM Cost of Equity"),
        (28, "Weighted After-Tax Cost of Debt (Wd × Kd × (1 - t))", "%", "=D21*C15", "=C15", "Corporate Debt Weight × After-Tax Kd"),
        (29, "Weighted Cost of Preferred Stock (Wp × Kp)", "%", "=D22*C16", "=C16", "Preferred Weight × Kp"),
        (30, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", "%", "=SUM(C27:C29)", "", "Active Discount Rate Linked to DCF!C21 (DefinedName: DCF_WACC)"),
    ]
    for r, lbl, u, v_f, rate_f, note in wacc_out:
        is_tot = (r == 30)
        set_label(ws, r, lbl, u, bold=is_tot, fill=TOTAL_FILL if is_tot else WHITE_FILL, border=BORDER_TOTAL if is_tot else BORDER_DATA)
        set_cell(ws, r, 3, v_f, FONT_FORM_B if is_tot else FONT_FORM, TOTAL_FILL if is_tot else WHITE_FILL, FMT_PCT2, BORDER_TOTAL if is_tot else BORDER_DATA)
        set_cell(ws, r, 4, rate_f, FONT_FORM, TOTAL_FILL if is_tot else WHITE_FILL, FMT_PCT2 if rate_f else None, BORDER_TOTAL if is_tot else BORDER_DATA)
        ws.cell(r, 5, note).font = FONT_ITAL
        ws.cell(r, 5).border = BORDER_TOTAL if is_tot else BORDER_DATA

    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$6")

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 9
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 36
    ws.column_dimensions["E"].width = 44


def build_dcf_tab(wb: openpyxl.Workbook, md: dict) -> None:
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 8,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Cross-Sheet Link to 3-Statement Model | Gross-Debt WACC | EOY Discounting (t = 1..5, TV at t = 5.0) | SBC Expensed",
    )

    # Row 4: Link to Single Workbook Case Selector on Scenarios
    set_label(ws, 4, "Active Scenario (Linked to Scenarios!B4)", "Case", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 4, 3, "=Scenarios!B4", FONT_LINK_B, TOTAL_FILL, FMT_INT, BORDER_SUBTOTAL, ALIGN_C)
    set_cell(ws, 4, 4, "=Scenarios!C4", FONT_LINK_B, TOTAL_FILL, None, BORDER_SUBTOTAL, ALIGN_C)
    ws.merge_cells("E4:H4")
    ws.cell(4, 5, "Single workbook scenario switch on Scenarios tab; zero duplicated operating driver blocks.").font = FONT_ITAL

    # Section A: Market Snapshot, Equity Bridge Inputs & TSM Diluted Shares (Rows 6..23)
    style_section_hdr(ws, 6, 8, "A. MARKET SNAPSHOT, TSM DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws, 7, ["Valuation Input / Bridge Item", "Units", "Value", "Source / Basis", "", "", "", ""])
    ws.merge_cells("D7:H7")

    px = round(md["tsco_close_2026_11_27"], 2)  # $40.01
    # TSM Diluted Shares:
    # Basic Shares (Oct 24, 2026, Q3 10-Q cover): 518.574M
    # Unvested RSUs (FY25 10-K Note 2, $0 strike): 2.187M (PSUs excluded as performance criteria not yet satisfied per Q3 10-Q Note 4)
    # Stock Options Outstanding (FY25 10-K Note 2): 2.947M at WAEP $29.66 -> TSM Net Dilution = IF(Price>29.66, 2.947-(2.947*29.66/Price), 0) = 0.762M
    # Total TSM Diluted Shares = 521.523M (matches Q3 2026 GAAP weighted-avg diluted shares 521.502M within 0.004%!)
    inputs_a = [
        (8,  "Current Share Price (NASDAQ: TSCO, 2026-11-27 Close)", "$", px, FONT_INPUT_B, INPUT_FILL, FMT_USD2, "Yahoo Finance unadjusted close on 2026-11-27 ($40.01); 52W range $28.36-$56.28"),
        (9,  "Basic Common Shares Outstanding (Oct 24, 2026)", "M", 518.574, FONT_INPUT, INPUT_FILL, FMT_DEC2, "Q3 FY2026 Form 10-Q cover page (518,573,690 shares as of Oct 24, 2026)"),
        (10, "Unvested Restricted Stock Units ($0 Strike)", "M", 2.187, FONT_INPUT, INPUT_FILL, FMT_DEC2, "FY2025 Form 10-K Note 2 (2,186,605 unvested RSUs; PSUs excluded per Note 4)"),
        (11, "Stock Options Outstanding (WAEP = $29.66)", "M", 2.947, FONT_INPUT, INPUT_FILL, FMT_DEC2, "FY2025 Form 10-K Note 2 (2,946,516 options at $29.66 WAEP; post-5-for-1 split)"),
        (12, "Option Weighted-Average Exercise Price (WAEP)", "$", 29.66, FONT_INPUT, INPUT_FILL, FMT_USD2, "FY2025 Form 10-K Note 2"),
        (13, "Fully Diluted Shares Outstanding (Treasury Stock Method)", "M", "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FONT_FORM_B, SUBHDR_FILL, FMT_DEC2, "Formula: Basic + RSUs + ITM Option TSM Net Dilution (matches Q3 26 diluted 521.50M)"),
        (14, "Diluted Market Capitalization (E)", "$M", "=C8*C13", FONT_FORM_B, TOTAL_FILL, FMT_USD, "Current Share Price × TSM Diluted Shares"),
        (15, "Total Corporate Gross Debt (D, ex-ASC 842 Operating Leases)", "$M", "='Balance Sheet'!G47", FONT_LINK, WHITE_FILL, FMT_USD, "Q3 FY26 Balance Sheet: LT Debt $2,230.3M + Finance Leases $58.0M = $2,288.3M"),
        (16, "Preferred Stock (P)", "$M", 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, "Q3 FY26 Balance Sheet ($0 preferred stock issued)"),
        (17, "Non-Controlling Interest (NCI)", "$M", 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, "Q3 FY26 Balance Sheet ($0 NCI)"),
        (18, "Less: Cash & Cash Equivalents", "$M", "='Balance Sheet'!G7", FONT_LINK, WHITE_FILL, FMT_USD, "Q3 FY26 Balance Sheet ($198.9M)"),
        (19, "Less: Unconsolidated Equity Investments", "$M", 0.0, FONT_INPUT, INPUT_FILL, FMT_USD, "Q3 FY26 Balance Sheet ($0 unconsolidated equity investments)"),
        (20, "Current Enterprise Value (Excl. ASC 842 Operating Leases)", "$M", "=C14+C15+C16+C17-C18-C19", FONT_FORM_B, TOTAL_FILL, FMT_USD, "Market Cap + Gross Corp Debt - Cash (Operating lease rent expensed in EBIT/UFCF)"),
        (21, "Active WACC (Linked to WACC!C30)", "%", "=WACC!C30", FONT_LINK_B, TOTAL_FILL, FMT_PCT2, "Gross-capitalization 3-tranche WACC"),
        (22, "Active Terminal Growth Rate (g)", "%", "=Scenarios!F24", FONT_LINK_B, SUBHDR_FILL, FMT_PCT2, "Linked to Scenarios!F24 (Bear 2.00% / Base 2.50% / Bull 2.75%)"),
        (23, "Active Terminal Exit EV/EBITDA Multiple", "x", "=Scenarios!F25", FONT_LINK_B, SUBHDR_FILL, FMT_MULT, "Linked to Scenarios!F25 (Bear 10.5x / Base 12.5x / Bull 14.0x)"),
    ]
    for r, lbl, u, val, fnt, fl, fmt, src in inputs_a:
        is_key = r in (13, 14, 20, 21)
        set_label(ws, r, lbl, u, bold=is_key, fill=fl if is_key else WHITE_FILL)
        set_cell(ws, r, 3, val, fnt, fl, fmt, BORDER_SUBTOTAL if is_key else BORDER_DATA, comment=src if fnt in (FONT_INPUT, FONT_INPUT_B) else None)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        c_s = ws.cell(r, 4, src)
        c_s.font = FONT_ITAL
        c_s.border = BORDER_DATA

    # Section B: 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Rows 25..41)
    # Cols C..G = FY2026E..FY2030E (linked live to IS/CF/BS Cols H..L)
    style_section_hdr(ws, 25, 8, "B. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION & EOY DISCOUNTING (SBC EXPENSED)")
    style_col_headers(ws, 26, ["UFCF Line Item (Linked Live to Statements)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Notes"])

    ufcf_rows = [
        (27, "Total Net Sales", "$M", False, WHITE_FILL, BORDER_DATA),
        (28, "Operating Income (GAAP EBIT; SBC & Lease Rent Expensed)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (29, "Effective Cash Tax Rate (%)", "%", False, WHITE_FILL, BORDER_DATA),
        (30, "Less: Cash Taxes on EBIT", "$M", False, WHITE_FILL, BORDER_DATA),
        (31, "Net Operating Profit After Tax (NOPAT)", "$M", True, WHITE_FILL, BORDER_SUBTOTAL),
        (32, "Plus: Depreciation & Amortization", "$M", False, WHITE_FILL, BORDER_DATA),
        (33, "Plus: Non-Cash Impairment Expense (FY26E Petsense)", "$M", False, WHITE_FILL, BORDER_DATA),
        (34, "Less: Net Capital Expenditures (Gross CapEx Less SLB Proceeds)", "$M", False, WHITE_FILL, BORDER_DATA),
        (35, "Less: Increase / (Decrease) in Net Working Capital & Other", "$M", False, WHITE_FILL, BORDER_DATA),
        (36, "UNLEVERED FREE CASH FLOW (UFCF)", "$M", True, TOTAL_FILL, BORDER_TOTAL),
        (37, "UFCF Margin (% of Net Sales)", "%", False, WHITE_FILL, BORDER_DATA),
        (38, "Memo: GAAP EBITDA (for Exit Multiple Cross-Check)", "$M", False, WHITE_FILL, BORDER_DATA),
        (39, "Discount Period (t — End-of-Year Convention)", "Yrs", False, INPUT_FILL, BORDER_DATA),
        (40, "Discount Factor = 1 / (1 + WACC)^t", "x", False, WHITE_FILL, BORDER_DATA),
        (41, "Present Value of Explicit UFCF", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, bld, fl, brd in ufcf_rows:
        set_label(ws, r, lbl, u, bold=bld, fill=fl, border=brd)

    for p_idx in range(5):
        col = 3 + p_idx          # C..G
        cl = get_column_letter(col)
        st_cl = get_column_letter(8 + p_idx)  # H..L on IS / CF / BS
        set_cell(ws, 27, col, f"='Income Statement'!{st_cl}7", FONT_LINK, WHITE_FILL, FMT_USD)
        set_cell(ws, 28, col, f"='Income Statement'!{st_cl}18", FONT_LINK_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 29, col, f"='Income Statement'!{st_cl}23", FONT_LINK, WHITE_FILL, FMT_PCT)
        set_cell(ws, 30, col, f"=-MAX(0,{cl}28*{cl}29)", FONT_FORM, WHITE_FILL, FMT_USD)
        set_cell(ws, 31, col, f"={cl}28+{cl}30", FONT_FORM_B, WHITE_FILL, FMT_USD, BORDER_SUBTOTAL)
        set_cell(ws, 32, col, f"='Income Statement'!{st_cl}14", FONT_LINK, WHITE_FILL, FMT_USD)
        set_cell(ws, 33, col, f"='Income Statement'!{st_cl}16", FONT_LINK, WHITE_FILL, FMT_USD)
        # Net CapEx = -(Gross CapEx + SLB Proceeds) from Cash Flow Statement! (CF!18 is negative, CF!19 is positive -> CF!18+CF!19 is negative cash outflow!)
        # Note: Net CapEx avoids double-counting owned-store construction costs alongside expensed sale-leaseback operating rent.
        set_cell(ws, 34, col, f"='Cash Flow Statement'!{st_cl}18+'Cash Flow Statement'!{st_cl}19", FONT_LINK, WHITE_FILL, FMT_USD)
        # Working Capital Cash Flow from CF Statement Row 14 (already signed: negative = cash outflow for WC increase)
        set_cell(ws, 35, col, f"='Cash Flow Statement'!{st_cl}14", FONT_LINK, WHITE_FILL, FMT_USD)
        set_cell(ws, 36, col, f"=SUM({cl}31:{cl}35)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
        set_cell(ws, 37, col, f"={cl}36/{cl}27", FONT_FORM, WHITE_FILL, FMT_PCT)
        set_cell(ws, 38, col, f"='Income Statement'!{st_cl}34", FONT_LINK, WHITE_FILL, FMT_USD)
        set_cell(ws, 39, col, float(p_idx + 1), FONT_INPUT, INPUT_FILL, FMT_DEC1, comment="End-of-Year (EOY) discounting convention (t = 1.0..5.0; TV at t = 5.0)")
        set_cell(ws, 40, col, f"=1/(1+$C$21)^{cl}39", FONT_FORM, WHITE_FILL, "0.0000")
        set_cell(ws, 41, col, f"={cl}36*{cl}40", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)

    # Col H summaries
    set_cell(ws, 27, 8, "=SUM(C27:G27)", FONT_FORM, WHITE_FILL, FMT_USD)
    set_cell(ws, 28, 8, "=SUM(C28:G28)", FONT_FORM_B, SUBHDR_FILL, FMT_USD)
    set_cell(ws, 31, 8, "=SUM(C31:G31)", FONT_FORM_B, WHITE_FILL, FMT_USD)
    set_cell(ws, 36, 8, "=SUM(C36:G36)", FONT_FORM_B, TOTAL_FILL, FMT_USD, BORDER_TOTAL)
    set_cell(ws, 41, 8, "=SUM(C41:G41)", FONT_FORM_B, SUBHDR_FILL, FMT_USD, BORDER_SUBTOTAL)

    # Section C: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 43..59)
    # Col C = Primary: Perpetuity Growth Method (EOY t = 5.0)
    # Col D = Cross-Check: Exit Multiple Method (EOY t = 5.0)
    style_section_hdr(ws, 43, 8, "C. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY t = 5.0 DISCOUNTING)")
    style_col_headers(ws, 44, ["Valuation Bridge Line Item", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Notes", "", "", ""])
    ws.merge_cells("E44:H44")

    bridge_rows = [
        (45, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "$M", "=SUM(C41:G41)", "=C45", "Sum of discounted FY26E–FY30E UFCFs (t = 1.0..5.0)", False),
        (46, "Undiscounted Terminal Value (at End of FY30E)", "$M", "=G36*(1+C22)/(C21-C22)", "=G38*C23", "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Mult.", False),
        (47, "Terminal Value Discount Factor (EOY t = 5.0)", "x", "=1/(1+C21)^G39", "=1/(1+C21)^G39", "Strict End-of-Year discounting: 1 / (1 + WACC)^5.0", False),
        (48, "Present Value of Terminal Value (PV of TV)", "$M", "=C46*C47", "=D46*D47", "DefinedName: PV_TerminalValue (C48)", True),
        (49, "IMPLIED ENTERPRISE VALUE (EV)", "$M", "=C45+C48", "=D45+D48", "DefinedName: EnterpriseValue (C49)", True),
        (50, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C48/C49", "=D48/D49", "Mature-company diagnostic benchmark 50%-70%; disclosed transparently without tuning", False),
        (51, "Implied Exit EV / FY30E EBITDA (Perp.) / Implied g (Exit)", "x / %", "=C46/G38", "=(D46*C21-G36)/(D46+G36)", "Cross-check: Implied exit multiple vs. implied perpetuity growth rate", False),
        (52, "Less: Total Corporate Gross Debt (ex-ASC 842 Op. Leases)", "$M", "=-C15", "=-C15", "Q3 FY26 LT Debt ($2,230.3M) + Finance Leases ($58.0M)", False),
        (53, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-(C16+C17)", "=-(C16+C17)", "$0.0M Preferred + $0.0M NCI", False),
        (54, "Plus: Cash & Cash Equivalents & Equity Investments", "$M", "=C18+C19", "=C18+C19", "Q3 FY26 Cash ($198.9M) + $0.0M Equity Inv.", False),
        (55, "IMPLIED EQUITY VALUE", "$M", "=C49+C52+C53+C54", "=D49+D52+D53+D54", "Enterprise Value - Net Corporate Debt", True),
        (56, "Fully Diluted Shares Outstanding (TSM)", "M", "=C13", "=C13", "518.57M Basic + 2.19M RSUs + 0.76M ITM Option TSM", False),
        (57, "IMPLIED INTRINSIC SHARE PRICE ($)", "$", "=C55/C56", "=D55/D56", "Intrinsic Value per Diluted Share", True),
        (58, "Implied Upside / (Downside) vs. Current Price ($40.01)", "%", "=C57/$C$8-1", "=D57/$C$8-1", "vs. 2026-11-27 closing price", True),
    ]
    for r, lbl, u, c_f, d_f, note, is_key in bridge_rows:
        fl = TOTAL_FILL if r in (49, 55, 57) else (SUBHDR_FILL if is_key else WHITE_FILL)
        brd = BORDER_TOTAL if r in (49, 57) else (BORDER_SUBTOTAL if is_key else BORDER_DATA)
        set_label(ws, r, lbl, u, bold=is_key, fill=fl, border=brd)
        fmt_c = FMT_USD2 if r == 57 else (FMT_PCT if r in (50, 58) else ("0.0000" if r == 47 else (FMT_MULT if r == 51 else (FMT_DEC2 if r == 56 else FMT_USD))))
        fmt_d = FMT_PCT2 if r == 51 else fmt_c
        set_cell(ws, r, 3, c_f, FONT_FORM_B if is_key else FONT_FORM, fl, fmt_c, brd)
        set_cell(ws, r, 4, d_f, FONT_FORM_B if is_key else FONT_FORM, fl, fmt_d, brd)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        c_n = ws.cell(r, 5, note)
        c_n.font = FONT_ITAL
        c_n.border = BORDER_DATA

    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$48")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$49")

    # Section D: Centered 5x5 Live-Formula Sensitivity Table #1 — WACC × Terminal Growth (g) (Rows 61..68)
    # Axes centered on live WACC ($C$21, step ±0.50%) and live Terminal Growth ($C$22, step ±0.25%)
    style_section_hdr(ws, 61, 8, "D. DCF SENSITIVITY ANALYSIS (5×5 LIVE SUMPRODUCT): WACC vs. TERMINAL GROWTH RATE (g) — IMPLIED SHARE PRICE ($)")
    ws.cell(62, 2, "WACC \\ g").font = FONT_COLHDR
    ws.cell(62, 2).fill = SUBHDR_FILL
    ws.cell(62, 2).alignment = ALIGN_C
    ws.cell(62, 2).border = BORDER_SUBTOTAL

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = 3 + j  # C..G
        f_g = "=$C$22" if goff == 0 else (f"=$C$22{goff:+.4f}")
        set_cell(ws, 62, col, f_g, FONT_FORM_B, SUBHDR_FILL, FMT_PCT2, BORDER_SUBTOTAL, ALIGN_C)

    for i, woff in enumerate(w_offsets):
        row = 63 + i  # 63..67 (center row = 65, center col = E(5) -> E65!)
        f_w = "=$C$21" if woff == 0 else (f"=$C$21{woff:+.4f}")
        set_cell(ws, row, 2, f_w, FONT_FORM_B, SUBHDR_FILL, FMT_PCT2, BORDER_SUBTOTAL, ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full live SUMPRODUCT DCF recalculation (EOY discounting matching rows 39 & 47 exactly!)
            sens_f = (
                f'=IF($B{row}<={cl}$62,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/(1+$B{row})^$C$39:$G$39)'
                f'+($G$36*(1+{cl}$62)/($B{row}-{cl}$62))/(1+$B{row})^$G$39'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            set_cell(
                ws, row, col, sens_f,
                FONT_FORM_B if is_center else FONT_FORM,
                TOTAL_FILL if is_center else WHITE_FILL,
                FMT_USD2,
                BORDER_SUBTOTAL if is_center else BORDER_DATA,
                ALIGN_R,
            )

    # Center Cell Cross-Check Row 68
    set_label(ws, 68, "Sensitivity Center Cell Check (E65 - C57; Must Equal $0.00)", "$", bold=True, fill=SUBHDR_FILL)
    set_cell(ws, 68, 3, "=E65-C57", FONT_FORM_B, SUBHDR_FILL, FMT_USD2, BORDER_SUBTOTAL)

    # Section E: Centered 5x5 Live-Formula Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 70..77)
    style_section_hdr(ws, 70, 8, "E. DCF SENSITIVITY ANALYSIS (5×5 LIVE SUMPRODUCT): WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE — IMPLIED SHARE PRICE ($)")
    ws.cell(71, 2, "WACC \\ Exit x").font = FONT_COLHDR
    ws.cell(71, 2).fill = SUBHDR_FILL
    ws.cell(71, 2).alignment = ALIGN_C
    ws.cell(71, 2).border = BORDER_SUBTOTAL

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_m = "=$C$23" if moff == 0 else (f"=$C$23{moff:+.1f}")
        set_cell(ws, 71, col, f_m, FONT_FORM_B, SUBHDR_FILL, FMT_MULT, BORDER_SUBTOTAL, ALIGN_C)

    for i, woff in enumerate(w_offsets):
        row = 72 + i  # 72..76 (center = E74)
        f_w = "=$C$21" if woff == 0 else (f"=$C$21{woff:+.4f}")
        set_cell(ws, row, 2, f_w, FONT_FORM_B, SUBHDR_FILL, FMT_PCT2, BORDER_SUBTOTAL, ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            sens_f2 = (
                f'=(SUMPRODUCT($C$36:$G$36,1/(1+$B{row})^$C$39:$G$39)'
                f'+($G$38*{cl}$71)/(1+$B{row})^$G$39'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            set_cell(
                ws, row, col, sens_f2,
                FONT_FORM_B if is_center else FONT_FORM,
                TOTAL_FILL if is_center else WHITE_FILL,
                FMT_USD2,
                BORDER_SUBTOTAL if is_center else BORDER_DATA,
                ALIGN_R,
            )
    set_label(ws, 77, "Exit Multiple Center Cell Check (E74 - D57; Must Equal $0.00)", "$", bold=True, fill=SUBHDR_FILL)
    set_cell(ws, 77, 3, "=E74-D57", FONT_FORM_B, SUBHDR_FILL, FMT_USD2, BORDER_SUBTOTAL)

    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 13
    for col in range(3, 9):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.freeze_panes = "C6"


def build_comps_tab(wb: openpyxl.Workbook, md: dict) -> None:
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 14,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — COMPARABLE COMPANY ANALYSIS (HARDLINES, SPECIALTY & RURAL RETAIL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share & Multiples | Market Close: 2026-11-27 | Apples-to-Apples EV Excl. ASC 842 Operating Leases",
    )

    # Section A: Peer Operating Metrics & Valuation Multiples (Rows 5..21)
    # Peers: HD, LOW, ORLY, AZO, WMT, COST, DG, CHWY (Rows 7..14)
    # Blank row 15; Statistics Rows 16..20 (Max, 75th, Median, 25th, Min)
    # Target TSCO Row 22 (Linked live to TSCO model!)
    style_section_hdr(ws, 4, 14, "A. PUBLIC PEER GROUP — OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (EX-ASC 842 OPERATING LEASES)")
    headers = [
        "Company (Ticker)", "Price ($)", "Diluted Sh (M)", "Market Cap ($M)",
        "Corp. Debt ($M)*", "Cash & STI ($M)", "Enterprise Value ($M)*",
        "LTM Rev ($M)", "Rev Growth (%)", "Gross Margin (%)", "EBITDA ($M)",
        "EBITDA Margin (%)", "LTM EV/EBITDA (x)", "Fwd P/E (x)",
    ]
    style_col_headers(ws, 5, headers)

    peer_order = [
        ("HD",   "The Home Depot, Inc. (HD)"),
        ("LOW",  "Lowe's Companies, Inc. (LOW)"),
        ("ORLY", "O'Reilly Automotive, Inc. (ORLY)"),
        ("AZO",  "AutoZone, Inc. (AZO)"),
        ("WMT",  "Walmart Inc. (WMT)"),
        ("COST", "Costco Wholesale Corp. (COST)"),
        ("DG",   "Dollar General Corp. (DG)"),
        ("CHWY", "Chewy, Inc. (CHWY)"),
    ]

    for idx, (tk, name) in enumerate(peer_order):
        r = 6 + idx  # Rows 6..13
        p = md["peers"][tk]
        px = round(p["close_2026_11_27"], 2)
        sh = round(p["impliedShares"] / 1e6, 2)
        debt = round(p["corpDebt_exLeases"] / 1e6, 1)
        cash = round(p["cash_bs"] / 1e6, 1)
        rev = round(p["totalRevenue"] / 1e6, 1)
        rg = round(p["revenueGrowth"], 4)
        gm = round(p["grossMargins"], 4)
        ebitda = round(p["ebitda"] / 1e6, 1)
        feps = round(p["forwardEps"], 2)

        src_note = f"Source: Yahoo Finance ({tk}) as of 2026-11-27 close; Corporate Debt excludes ASC 842 operating leases per quarterly balance sheet"
        c_n = ws.cell(r, 1, name)
        c_n.font = FONT_LABEL_B
        c_n.border = BORDER_DATA
        c_n.alignment = ALIGN_L

        set_cell(ws, r, 2, px, FONT_INPUT, INPUT_FILL, FMT_USD2, comment=src_note)
        set_cell(ws, r, 3, sh, FONT_INPUT, INPUT_FILL, FMT_DEC1, comment=src_note)
        set_cell(ws, r, 4, f"=B{r}*C{r}", FONT_FORM, WHITE_FILL, FMT_USD0)
        set_cell(ws, r, 5, debt, FONT_INPUT, INPUT_FILL, FMT_USD0, comment=f"{tk} Corporate Debt excl. operating leases (yfinance BS)")
        set_cell(ws, r, 6, cash, FONT_INPUT, INPUT_FILL, FMT_USD0, comment=f"{tk} Cash & Short-Term Investments (yfinance BS)")
        set_cell(ws, r, 7, f"=D{r}+E{r}-F{r}", FONT_FORM_B, WHITE_FILL, FMT_USD0)
        set_cell(ws, r, 8, rev, FONT_INPUT, INPUT_FILL, FMT_USD0, comment=src_note)
        set_cell(ws, r, 9, rg, FONT_INPUT, INPUT_FILL, FMT_PCT, comment=src_note)
        set_cell(ws, r, 10, gm, FONT_INPUT, INPUT_FILL, FMT_PCT, comment=src_note)
        set_cell(ws, r, 11, ebitda, FONT_INPUT, INPUT_FILL, FMT_USD0, comment=src_note)
        set_cell(ws, r, 12, f"=K{r}/H{r}", FONT_FORM, WHITE_FILL, FMT_PCT)
        set_cell(ws, r, 13, f'=IF(K{r}<=0,"NM",IFERROR(G{r}/K{r},"NM"))', FONT_FORM_B, WHITE_FILL, FMT_MULT)
        # Forward P/E = Price / Consensus Forward EPS (stored via comment & clean formula)
        set_cell(ws, r, 14, f'=IF({feps}<=0,"NM",IFERROR(B{r}/{feps},"NM"))', FONT_FORM_B, WHITE_FILL, FMT_MULT, comment=f"Yahoo Finance Consensus Forward EPS = ${feps:.2f} (2026-11-27)")

    # Blank row 14 (per comps-analysis rule: one blank row between company data and statistics!)
    ws.row_dimensions[14].height = 10

    # Mandatory Statistics Block: Max, 75th, Median, 25th, Min (Rows 15..19)
    stats = [
        (15, "Maximum",         "MAX({cl}6:{cl}13)"),
        (16, "75th Percentile", "QUARTILE({cl}6:{cl}13,3)"),
        (17, "Median (All 8 Peers)", "MEDIAN({cl}6:{cl}13)"),
        (18, "25th Percentile", "QUARTILE({cl}6:{cl}13,1)"),
        (19, "Minimum",         "MIN({cl}6:{cl}13)"),
    ]
    for r, lbl, fn_tpl in stats:
        is_med = (r == 17)
        fl = TOTAL_FILL if is_med else INPUT_FILL
        c_l = ws.cell(r, 1, lbl)
        c_l.font = FONT_LABEL_B
        c_l.fill = fl
        c_l.border = BORDER_SUBTOTAL if is_med else BORDER_DATA
        for col in range(2, 15):
            cl = get_column_letter(col)
            if col in (9, 10, 12, 13, 14):
                fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
                set_cell(ws, r, col, f"={fn_tpl.format(cl=cl)}", FONT_FORM_B if is_med else FONT_FORM, fl, fmt, BORDER_SUBTOTAL if is_med else BORDER_DATA)
            else:
                set_cell(ws, r, col, "—", FONT_ITAL, fl, None, BORDER_SUBTOTAL if is_med else BORDER_DATA, ALIGN_C)

    # Core Hardlines / Specialty Retail Sub-Peer Median (HD, LOW, ORLY, AZO = Rows 6..9) — Row 20
    c_core = ws.cell(20, 1, "Median — Core Hardlines/Specialty (HD, LOW, ORLY, AZO)")
    c_core.font = FONT_LABEL_B
    c_core.fill = SUBHDR_FILL
    c_core.border = BORDER_SUBTOTAL
    for col in range(2, 15):
        cl = get_column_letter(col)
        if col in (9, 10, 12, 13, 14):
            fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
            set_cell(ws, 20, col, f"=MEDIAN({cl}6:{cl}9)", FONT_FORM_B, SUBHDR_FILL, fmt, BORDER_SUBTOTAL)
        else:
            set_cell(ws, 20, col, "—", FONT_ITAL, SUBHDR_FILL, None, BORDER_SUBTOTAL, ALIGN_C)

    # Target Company Row 22: TSCO (Linked Live to DCF & Income Statement!)
    ws.row_dimensions[21].height = 10
    r_t = 22
    c_t = ws.cell(r_t, 1, "Tractor Supply Company (TSCO — Target, LTM Q3 26A)")
    c_t.font = FONT_LABEL_B
    c_t.fill = TOTAL_FILL
    c_t.border = BORDER_TOTAL
    set_cell(ws, r_t, 2, "=DCF!C8", FONT_LINK_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, r_t, 3, "=DCF!C13", FONT_LINK_B, TOTAL_FILL, FMT_DEC1, BORDER_TOTAL)
    set_cell(ws, r_t, 4, "=DCF!C14", FONT_LINK_B, TOTAL_FILL, FMT_USD0, BORDER_TOTAL)
    set_cell(ws, r_t, 5, "=DCF!C15", FONT_LINK_B, TOTAL_FILL, FMT_USD0, BORDER_TOTAL)
    set_cell(ws, r_t, 6, "=DCF!C18", FONT_LINK_B, TOTAL_FILL, FMT_USD0, BORDER_TOTAL)
    set_cell(ws, r_t, 7, "=DCF!C20", FONT_LINK_B, TOTAL_FILL, FMT_USD0, BORDER_TOTAL)
    set_cell(ws, r_t, 8, "='Income Statement'!G7", FONT_LINK_B, TOTAL_FILL, FMT_USD0, BORDER_TOTAL)
    set_cell(ws, r_t, 9, "='Income Statement'!G8", FONT_LINK_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, r_t, 10, "='Income Statement'!G11", FONT_LINK_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, r_t, 11, "='Income Statement'!G34", FONT_LINK_B, TOTAL_FILL, FMT_USD0, BORDER_TOTAL)
    set_cell(ws, r_t, 12, "='Income Statement'!G35", FONT_LINK_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, r_t, 13, '=IF(K22<=0,"NM",IFERROR(G22/K22,"NM"))', FONT_FORM_B, TOTAL_FILL, FMT_MULT, BORDER_TOTAL)
    set_cell(ws, r_t, 14, '=IF(\'Income Statement\'!I29<=0,"NM",IFERROR(B22/\'Income Statement\'!I29,"NM"))', FONT_FORM_B, TOTAL_FILL, FMT_MULT, BORDER_TOTAL)

    # Section B: Implied TSCO Relative Valuation (FY2027E Forward Basis — Rows 24..31)
    style_section_hdr(ws, 24, 14, "B. IMPLIED TSCO RELATIVE VALUATION — FORWARD FY2027E EV/EBITDA & P/E (DISCOUNTED TO CORE HARDLINES PEERS)")
    style_col_headers(ws, 25, ["Relative Valuation Metric", "TSCO FY2027E Metric", "Applied Low Multiple", "Applied Base Multiple", "Applied High Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Peer Calibration Rationale", "", "", "", "", ""])
    ws.merge_cells("I25:N25")

    # Row 26: FY2027E EV/EBITDA
    # Core hardlines median LTM EV/EBITDA = 15.8x (LOW 13.1x, AZO 14.9x, HD 16.6x, ORLY 20.0x); DG 9.4x
    # Applying disciplined forward EV/EBITDA range 11.5x (Low) - 13.0x (Base) - 14.5x (High) on FY2027E EBITDA (~$2,126M) -> reflects TSCO's ~9.1% EBIT margin vs. LOW 10.9% / HD 11.9%, offset by superior 3,200-store unit growth!
    ws.cell(26, 1, "Forward EV / FY2027E EBITDA").font = FONT_LABEL_B
    ws.cell(26, 1).border = BORDER_DATA
    set_cell(ws, 26, 2, "='Income Statement'!I34", FONT_LINK_B, WHITE_FILL, FMT_USD)
    set_cell(ws, 26, 3, 11.5, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Discount to LOW (13.1x) reflecting lower current EBIT margin")
    set_cell(ws, 26, 4, 13.0, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Base 13.0x FY27E EV/EBITDA (~18% discount to 15.8x core hardlines median, in line with LOW 13.1x)")
    set_cell(ws, 26, 5, 14.5, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] High 14.5x FY27E EV/EBITDA (approaching AZO 14.9x on comp/margin inflection)")
    set_cell(ws, 26, 6, "=(B26*C26-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FONT_FORM, WHITE_FILL, FMT_USD2)
    set_cell(ws, 26, 7, "=(B26*D26-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_SUBTOTAL)
    set_cell(ws, 26, 8, "=(B26*E26-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FONT_FORM, WHITE_FILL, FMT_USD2)
    ws.merge_cells("I26:N26")
    ws.cell(26, 9, "11.5x–14.5x FY27E EBITDA (~13.0x Base vs. 13.1x LOW, 15.8x core hardlines median, 17.7x all-peer median).").font = FONT_ITAL
    ws.cell(26, 9).border = BORDER_DATA

    # Row 27: Forward P/E (FY2027E Diluted EPS)
    # Peer median Fwd P/E = 20.8x (LOW 18.6x, AZO 17.7x, HD 23.0x, ORLY 26.3x, DG 16.7x)
    # Applying 19.0x (Low) - 21.5x (Base) - 24.0x (High) on FY2027E GAAP Diluted EPS (~$2.20)
    ws.cell(27, 1, "Forward P / E (FY2027E Diluted EPS)").font = FONT_LABEL_B
    ws.cell(27, 1).border = BORDER_DATA
    set_cell(ws, 27, 2, "='Income Statement'!I29", FONT_LINK_B, WHITE_FILL, FMT_USD2)
    set_cell(ws, 27, 3, 19.0, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Low 19.0x FY27E P/E (in line with LOW 18.6x)")
    set_cell(ws, 27, 4, 21.5, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] Base 21.5x FY27E P/E (~peer median 20.8x; reflects durable rural unit growth & C.U.E. moat)")
    set_cell(ws, 27, 5, 24.0, FONT_INPUT, INPUT_FILL, FMT_MULT, comment="[ASSUMPTION] High 24.0x FY27E P/E (between HD 23.0x and ORLY 26.3x)")
    set_cell(ws, 27, 6, "=B27*C27", FONT_FORM, WHITE_FILL, FMT_USD2)
    set_cell(ws, 27, 7, "=B27*D27", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_SUBTOTAL)
    set_cell(ws, 27, 8, "=B27*E27", FONT_FORM, WHITE_FILL, FMT_USD2)
    ws.merge_cells("I27:N27")
    ws.cell(27, 9, "19.0x–24.0x FY27E EPS (21.5x Base vs. 20.8x all-peer median & 20.8x core hardlines median).").font = FONT_ITAL
    ws.cell(27, 9).border = BORDER_DATA

    # Footnote row 29
    ws.merge_cells("A29:N29")
    ws.cell(29, 1, "*Methodology Note: Enterprise Values for TSCO and all 8 peers strictly exclude ASC 842 operating lease liabilities (using corporate short-term + long-term debt less cash & STI) so EV/EBITDA multiples are 100% apples-to-apples with DCF UFCF where operating lease rent is expensed. Market prices as of 2026-11-27 close (Yahoo Finance).").font = FONT_ITAL

    col_w = [36, 11, 13, 15, 14, 14, 17, 14, 13, 13, 13, 14, 15, 12]
    for i, w in enumerate(col_w, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B6"


def build_valuation_summary_tab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 8,
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — VALUATION SUMMARY, FOOTBALL FIELD & 12M PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27",
    )

    # Section A: Headline Recommendation & Valuation Snapshot (Rows 4..12)
    style_section_hdr(ws, 4, 8, "A. HEADLINE INVESTMENT RECOMMENDATION & VALUATION SNAPSHOT (SCHEMA-LOCKED DEFINED NAMES)")
    style_col_headers(ws, 5, ["Headline Metric", "Units", "Value", "Schema Defined Name", "Source / Verification", "", "", ""])
    ws.merge_cells("E5:H5")

    head_rows = [
        (6,  "Valuation As-Of Date (Market Close)", "Date", "2026-11-27", None, "Val_AsOfDate", "Latest U.S. market close prior to 2026-11-30 report date", False),
        (7,  "Current Share Price (NASDAQ: TSCO)", "$", "=DCF!C8", FMT_USD2, "Val_CurrentPrice", "Yahoo Finance 2026-11-27 close ($40.01)", True),
        (8,  "Blended 12-Month Price Target (Unrounded)", "$", "=G19", FMT_USD2, "Val_TargetPrice_Raw", "Weighted blend: 50% DCF Perp + 20% DCF Exit + 15% EV/EBITDA + 15% P/E", False),
        (9,  "12-Month Price Target (Rounded to $1.00)", "$", "=ROUND(C8,0)", FMT_USD2, "Val_TargetPrice_Rounded", "Headline institutional 12M Price Target", True),
        (10, "Implied 12-Month Price Return (%)", "%", "=C9/C7-1", FMT_PCT, "Val_ImpliedReturn", "Price return (excl. ~2.4% dividend yield; total return ~+2.4% higher)", True),
        (11, "Standardized Investment Rating", "Rating", '=IF(C10>=0.15,"BUY",IF(C10<=-0.10,"SELL","HOLD"))', None, "Val_Rating", "Scale: BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%", True),
        (12, "52-Week Trading Range (Unadjusted)", "$", "$28.36 - $56.28", None, "", "Yahoo Finance 52W High/Low through 2026-11-27", False),
    ]
    for r, lbl, u, val, fmt, dname, src, is_key in head_rows:
        fl = TOTAL_FILL if r in (9, 10, 11) else (SUBHDR_FILL if is_key else WHITE_FILL)
        set_label(ws, r, lbl, u, bold=is_key, fill=fl, border=BORDER_SUBTOTAL if is_key else BORDER_DATA)
        fnt = FONT_LINK_B if isinstance(val, str) and val.startswith("=DCF") else (FONT_FORM_B if isinstance(val, str) and val.startswith("=") else FONT_INPUT)
        set_cell(ws, r, 3, val, fnt, fl, fmt, BORDER_SUBTOTAL if is_key else BORDER_DATA, ALIGN_C if fmt is None else ALIGN_R)
        ws.cell(r, 4, dname).font = FONT_ITAL
        ws.cell(r, 4).border = BORDER_DATA
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws.cell(r, 5, src).font = FONT_ITAL
        ws.cell(r, 5).border = BORDER_DATA

    # Register Canonical Schema-Locked Defined Names for scripts/verify_coverage.py
    add_defined_name(wb, "Val_AsOfDate", "'Valuation Summary'!$C$6")
    add_defined_name(wb, "Val_CurrentPrice", "'Valuation Summary'!$C$7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$9")
    add_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$10")
    add_defined_name(wb, "Val_DilutedShares", "DCF!$C$13")
    add_defined_name(wb, "Val_MarketCap", "DCF!$C$14")
    add_defined_name(wb, "Val_GrossDebt", "DCF!$C$15")
    add_defined_name(wb, "Val_Preferred", "DCF!$C$16")
    add_defined_name(wb, "Val_NCI", "DCF!$C$17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF!$C$18")
    add_defined_name(wb, "Val_CurrentEV", "DCF!$C$20")

    # Section B: Multi-Methodology Valuation Football Field & Blended Target (Rows 14..20)
    style_section_hdr(ws, 14, 8, "B. MULTI-METHODOLOGY VALUATION SUMMARY & FOOTBALL FIELD")
    style_col_headers(ws, 15, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Low", "Weighted Base", "Weighted High"])

    # Row 16: DCF Perpetuity Growth (±50bps WACC & ±25bps g -> DCF!D66 low, DCF!C57 base, DCF!F64 high) — 50% weight
    # Row 17: DCF Exit Multiple (±50bps WACC & ±1.0x exit -> DCF!D75 low, DCF!D57 base, DCF!F73 high) — 20% weight
    # Row 18: Trading Comps — FY27E EV/EBITDA (11.5x / 13.0x / 14.5x) — 15% weight
    # Row 19: Trading Comps — FY27E P/E (19.0x / 21.5x / 24.0x) — 15% weight
    # WAIT: Put Weighted Total on Row 20! Wait above we referenced =G19 in C8 — let's put 4 methods on rows 16..19 and Total on Row 20, Precedent Cross-Check on Row 21, and point C8 to =G20!!
    ws["C8"].value = "=G20"

    methods = [
        (16, "DCF — Perpetuity Growth (WACC ±50bps, g ±25bps)", "=DCF!D66", "=DCF!C57", "=DCF!F64", 0.50),
        (17, "DCF — Exit Multiple (WACC ±50bps, Exit ±1.0x)",   "=DCF!D75", "=DCF!D57", "=DCF!F73", 0.20),
        (18, "Trading Comps — FY2027E EV/EBITDA (11.5x–14.5x)", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.15),
        (19, "Trading Comps — FY2027E P/E (19.0x–24.0x)",       "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.15),
    ]
    for r, lbl, lo_f, ba_f, hi_f, wt in methods:
        c_l = ws.cell(r, 1, lbl)
        c_l.font = FONT_LABEL
        c_l.border = BORDER_DATA
        set_cell(ws, r, 2, lo_f, FONT_LINK, WHITE_FILL, FMT_USD2)
        set_cell(ws, r, 3, ba_f, FONT_LINK_B, WHITE_FILL, FMT_USD2)
        set_cell(ws, r, 4, hi_f, FONT_LINK, WHITE_FILL, FMT_USD2)
        set_cell(ws, r, 5, wt, FONT_INPUT, INPUT_FILL, FMT_PCT, comment="[ASSUMPTION] Institutional methodology weighting (70% intrinsic DCF / 30% relative trading comps)")
        set_cell(ws, r, 6, f"=B{r}*E{r}", FONT_FORM, WHITE_FILL, FMT_USD2)
        set_cell(ws, r, 7, f"=C{r}*E{r}", FONT_FORM_B, WHITE_FILL, FMT_USD2)
        set_cell(ws, r, 8, f"=D{r}*E{r}", FONT_FORM, WHITE_FILL, FMT_USD2)

    # Row 20: Blended 12M Target Total
    c_tot = ws.cell(20, 1, "BLENDED 12-MONTH TARGET VALUATION (100% WEIGHT)")
    c_tot.font = FONT_LABEL_B
    c_tot.fill = TOTAL_FILL
    c_tot.border = BORDER_TOTAL
    set_cell(ws, 20, 2, "=F20", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 20, 3, "=G20", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 20, 4, "=H20", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 20, 5, "=SUM(E16:E19)", FONT_FORM_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, 20, 6, "=SUM(F16:F19)", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 20, 7, "=SUM(G16:G19)", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 20, 8, "=SUM(H16:H19)", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)

    # Row 21: Precedent Specialty Retail M&A Cross-Check (0% weight — M&A unlikely!)
    c_pr = ws.cell(21, 1, "Memo Cross-Check: Precedent Retail M&A (12.0x–15.0x LTM EBITDA, 0% Wt.)")
    c_pr.font = FONT_ITAL
    c_pr.fill = INPUT_FILL
    c_pr.border = BORDER_DATA
    set_cell(ws, 21, 2, "=('Income Statement'!G39*12.0-DCF!C15+DCF!C18)/DCF!C13", FONT_FORM, INPUT_FILL, FMT_USD2)
    set_cell(ws, 21, 3, "=('Income Statement'!G39*13.5-DCF!C15+DCF!C18)/DCF!C13", FONT_FORM, INPUT_FILL, FMT_USD2)
    set_cell(ws, 21, 4, "=('Income Statement'!G39*15.0-DCF!C15+DCF!C18)/DCF!C13", FONT_FORM, INPUT_FILL, FMT_USD2)
    set_cell(ws, 21, 5, 0.0, FONT_INPUT, INPUT_FILL, FMT_PCT, comment="0% weight per initiating-coverage guardrail (M&A unlikely for $21B standalone rural leader)")
    for col in (6, 7, 8):
        set_cell(ws, 21, col, 0.0, FONT_ITAL, INPUT_FILL, FMT_USD2)

    # Section C: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 23..28)
    style_section_hdr(ws, 23, 8, "C. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL TOGGLED VALUES)")
    style_col_headers(ws, 24, ["Scenario", "Probability", "FY25A–30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp ($/sh)", "Blended Value ($/sh)", "Implied Return (%)", "Weighted Contrib. ($)"])

    # Row 25: Bear Case (populated from Case=1 toggled recalc!)
    # Row 26: Base Case (live formulas!)
    # Row 27: Bull Case (populated from Case=3 toggled recalc!)
    # Row 28: Probability-Weighted Expected Value
    scen_rows = [
        (25, "Bear Case (Case = 1)", 0.25, 0.036, 0.084, 30.00, 32.00),  # overwritten by exact Case=1 toggle
        (26, "Base Case (Case = 2)", 0.55, "=Scenarios!H80", "='Income Statement'!L19", "=DCF!C57", "=G20"),
        (27, "Bull Case (Case = 3)", 0.20, 0.075, 0.115, 58.00, 60.00),  # overwritten by exact Case=3 toggle
    ]
    for r, lbl, prob, cagr, ebitm, dcfp, blnd in scen_rows:
        is_base = (r == 26)
        fl = SUBHDR_FILL if is_base else WHITE_FILL
        c_l = ws.cell(r, 1, lbl)
        c_l.font = FONT_LABEL_B if is_base else FONT_LABEL
        c_l.fill = fl
        c_l.border = BORDER_DATA
        set_cell(ws, r, 2, prob, FONT_INPUT, INPUT_FILL, FMT_PCT, comment="[ASSUMPTION] Scenario probability weight (25% Bear / 55% Base / 20% Bull)")
        set_cell(ws, r, 3, cagr, FONT_LINK if is_base else FONT_INPUT, fl, FMT_PCT)
        set_cell(ws, r, 4, ebitm, FONT_LINK if is_base else FONT_INPUT, fl, FMT_PCT)
        set_cell(ws, r, 5, dcfp, FONT_LINK if is_base else FONT_INPUT, fl, FMT_USD2)
        set_cell(ws, r, 6, blnd, FONT_FORM_B if is_base else FONT_INPUT_B, fl, FMT_USD2)
        set_cell(ws, r, 7, f"=F{r}/$C$7-1", FONT_FORM_B if is_base else FONT_FORM, fl, FMT_PCT)
        set_cell(ws, r, 8, f"=B{r}*F{r}", FONT_FORM_B if is_base else FONT_FORM, fl, FMT_USD2)

    c_pw = ws.cell(28, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE")
    c_pw.font = FONT_LABEL_B
    c_pw.fill = TOTAL_FILL
    c_pw.border = BORDER_TOTAL
    set_cell(ws, 28, 2, "=SUM(B25:B27)", FONT_FORM_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, 28, 3, "=SUMPRODUCT(B25:B27,C25:C27)", FONT_FORM_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, 28, 4, "=SUMPRODUCT(B25:B27,D25:D27)", FONT_FORM_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, 28, 5, "=SUMPRODUCT(B25:B27,E25:E27)", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 28, 6, "=SUM(H25:H27)", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)
    set_cell(ws, 28, 7, "=F28/$C$7-1", FONT_FORM_B, TOTAL_FILL, FMT_PCT, BORDER_TOTAL)
    set_cell(ws, 28, 8, "=SUM(H25:H27)", FONT_FORM_B, TOTAL_FILL, FMT_USD2, BORDER_TOTAL)

    # Section D: Implied Multiples at Current Price vs. Target Price (Rows 30..36)
    style_section_hdr(ws, 30, 8, "D. IMPLIED TRADING MULTIPLES AT CURRENT PRICE ($40.01) vs. 12-MONTH PRICE TARGET")
    style_col_headers(ws, 31, ["Valuation Multiple", "Basis", "At Current Price", "At 12M Price Target", "Core Hardlines Median", "Notes", "", ""])
    ws.merge_cells("F31:H31")
    mult_rows = [
        (32, "EV / Revenue (FY2026E)",  "FY26E", "=DCF!C20/'Income Statement'!H7", "=(C9*DCF!C13+DCF!C15-DCF!C18)/'Income Statement'!H7", "='Comparable Companies'!G20", "EV excl. ASC 842 operating leases"),
        (33, "EV / EBITDA (LTM Q3 26A GAAP)", "LTM", "=DCF!C20/'Income Statement'!G34", "=(C9*DCF!C13+DCF!C15-DCF!C18)/'Income Statement'!G34", "='Comparable Companies'!M20", "Core hardlines median (HD, LOW, ORLY, AZO)"),
        (34, "EV / EBITDA (FY2027E)",   "FY27E", "=DCF!C20/'Income Statement'!I34", "=(C9*DCF!C13+DCF!C15-DCF!C18)/'Income Statement'!I34", "='Comparable Companies'!M20", "Target implies ~12.7x FY27E EBITDA"),
        (35, "P / E (FY2026E GAAP EPS)","FY26E", "=C7/'Income Statement'!H29", "=C9/'Income Statement'!H29", "='Comparable Companies'!N20", "Includes $0.12/sh Q2 Petsense/VIP one-time drag"),
        (36, "P / E (FY2027E GAAP EPS)","FY27E", "=C7/'Income Statement'!I29", "=C9/'Income Statement'!I29", "='Comparable Companies'!N20", "Normalized post-restructuring earnings power"),
        (37, "Dividend Yield (FY2026E $0.96/sh)", "FY26E", "='Income Statement'!H30/C7", "='Income Statement'!H30/C9", "", "17th consecutive year of dividend increases"),
    ]
    for r, lbl, bas, cur_f, tgt_f, peer_f, note in mult_rows:
        c_l = ws.cell(r, 1, lbl)
        c_l.font = FONT_LABEL
        c_l.border = BORDER_DATA
        ws.cell(r, 2, bas).font = FONT_ITAL
        ws.cell(r, 2).alignment = ALIGN_C
        ws.cell(r, 2).border = BORDER_DATA
        fmt = FMT_PCT if r == 37 else FMT_MULT
        set_cell(ws, r, 3, cur_f, FONT_FORM, WHITE_FILL, fmt)
        set_cell(ws, r, 4, tgt_f, FONT_FORM_B, SUBHDR_FILL, fmt)
        if peer_f and r != 32:
            set_cell(ws, r, 5, peer_f, FONT_LINK, WHITE_FILL, FMT_MULT)
        else:
            set_cell(ws, r, 5, "—", FONT_ITAL, WHITE_FILL, None, BORDER_DATA, ALIGN_C)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        ws.cell(r, 6, note).font = FONT_ITAL
        ws.cell(r, 6).border = BORDER_DATA

    col_w = [48, 12, 16, 16, 15, 16, 16, 16]
    for i, w in enumerate(col_w, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B6"


def build_workbook(case_num: int = 2, bear_vals=None, bull_vals=None, out_path: Path = OUT_XLSX) -> None:
    md = load_market_data()
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_cash_flow_tab(wb)
    build_balance_sheet_tab(wb)
    build_scenarios_tab(wb)
    build_wacc_tab(wb, md)
    build_dcf_tab(wb, md)
    build_comps_tab(wb, md)
    build_valuation_summary_tab(wb)

    wb["Scenarios"]["B4"] = case_num

    vs = wb["Valuation Summary"]
    if bear_vals:
        vs["C25"], vs["D25"], vs["E25"], vs["F25"] = bear_vals
        add_comment(vs["F25"], "Exact Bear Case (Case=1) toggled valuation verified via LibreOffice recalculation")
    if bull_vals:
        vs["C27"], vs["D27"], vs["E27"], vs["F27"] = bull_vals
        add_comment(vs["F27"], "Exact Bull Case (Case=3) toggled valuation verified via LibreOffice recalculation")

    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved {out_path} (Case={case_num})")


def extract_snapshot(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    rm = wb["Revenue Model"]
    is_ws = wb["Income Statement"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    sc_ws = wb["Scenarios"]
    wacc_ws = wb["WACC"]
    dcf_ws = wb["DCF"]
    comp_ws = wb["Comparable Companies"]
    vs_ws = wb["Valuation Summary"]

    def row_vals(ws, row, cols=DATA_COLS):
        return [round(ws.cell(row, c).value, 4) if isinstance(ws.cell(row, c).value, (int, float)) else ws.cell(row, c).value for c in cols]

    snap = {
        "periods": PERIOD_HEADERS,
        "bs_periods": BS_HEADERS,
        "headline": {
            "as_of_date": vs_ws["C6"].value,
            "current_price": round(vs_ws["C7"].value, 2),
            "target_raw": round(vs_ws["C8"].value, 2),
            "target_rounded": round(vs_ws["C9"].value, 2),
            "implied_return": round(vs_ws["C10"].value, 4),
            "rating": vs_ws["C11"].value,
            "week52_range": vs_ws["C12"].value,
            "diluted_shares": round(dcf_ws["C13"].value, 3),
            "market_cap": round(dcf_ws["C14"].value, 1),
            "gross_debt": round(dcf_ws["C15"].value, 1),
            "cash": round(dcf_ws["C18"].value, 1),
            "net_debt": round(dcf_ws["C15"].value - dcf_ws["C18"].value, 1),
            "ev": round(dcf_ws["C20"].value, 1),
            "op_leases_q3": round(bs_ws["G49"].value, 1),
            "wacc": round(wacc_ws["C30"].value, 4),
            "rf": round(wacc_ws["C6"].value, 4),
            "beta": round(wacc_ws["C8"].value, 2),
            "erp": round(wacc_ws["C9"].value, 4),
            "ke": round(wacc_ws["C10"].value, 4),
            "kd_pretax": round(wacc_ws["C13"].value, 4),
            "kd_aftertax": round(wacc_ws["C15"].value, 4),
            "eq_weight": round(wacc_ws["D20"].value, 4),
            "debt_weight": round(wacc_ws["D21"].value, 4),
            "terminal_g": round(dcf_ws["C22"].value, 4),
            "exit_mult": round(dcf_ws["C23"].value, 2),
            "dcf_perp_price": round(dcf_ws["C57"].value, 2),
            "dcf_exit_price": round(dcf_ws["D57"].value, 2),
            "pv_ufcf": round(dcf_ws["C45"].value, 1),
            "pv_tv_perp": round(dcf_ws["C48"].value, 1),
            "dcf_ev_perp": round(dcf_ws["C49"].value, 1),
            "tv_pct_ev": round(dcf_ws["C50"].value, 4),
            "implied_exit_mult": round(dcf_ws["C51"].value, 2),
            "implied_g_exit": round(dcf_ws["D51"].value, 4),
            "prob_weighted_val": round(vs_ws["F28"].value, 2),
        },
        "football_field": [
            {"method": vs_ws.cell(r, 1).value, "low": round(vs_ws.cell(r, 2).value, 2), "base": round(vs_ws.cell(r, 3).value, 2), "high": round(vs_ws.cell(r, 4).value, 2), "weight": vs_ws.cell(r, 5).value}
            for r in range(16, 22)
        ],
        "scenarios": [
            {"name": vs_ws.cell(r, 1).value, "prob": vs_ws.cell(r, 2).value, "rev_cagr": round(vs_ws.cell(r, 3).value, 4), "ebitm_30": round(vs_ws.cell(r, 4).value, 4), "dcf_perp": round(vs_ws.cell(r, 5).value, 2), "blended": round(vs_ws.cell(r, 6).value, 2), "return": round(vs_ws.cell(r, 7).value, 4)}
            for r in (25, 26, 27, 28)
        ],
        "sensitivity_wacc_g": {
            "wacc_axis": [round(dcf_ws.cell(r, 2).value, 4) for r in range(63, 68)],
            "g_axis": [round(dcf_ws.cell(62, c).value, 4) for c in range(3, 8)],
            "matrix": [[round(dcf_ws.cell(r, c).value, 2) for c in range(3, 8)] for r in range(63, 68)],
        },
        "sensitivity_wacc_mult": {
            "wacc_axis": [round(dcf_ws.cell(r, 2).value, 4) for r in range(72, 77)],
            "mult_axis": [round(dcf_ws.cell(71, c).value, 2) for c in range(3, 8)],
            "matrix": [[round(dcf_ws.cell(r, c).value, 2) for c in range(3, 8)] for r in range(72, 77)],
        },
        "revenue_model": {
            "tsc_stores": row_vals(rm, 10),
            "petsense_stores": row_vals(rm, 12),
            "total_stores": row_vals(rm, 13),
            "sales_per_store": row_vals(rm, 15),
            "comp_traffic": row_vals(rm, 18),
            "comp_ticket": row_vals(rm, 19),
            "comp_total": row_vals(rm, 20),
            "cat_livestock": row_vals(rm, 32),
            "cat_companion": row_vals(rm, 33),
            "cat_seasonal": row_vals(rm, 34),
            "cat_hardware": row_vals(rm, 35),
            "cat_clothing": row_vals(rm, 36),
            "neighbors_club": row_vals(rm, 46),
        },
        "income_statement": {
            "rev": row_vals(is_ws, 7),
            "rev_g": row_vals(is_ws, 8),
            "cogs": row_vals(is_ws, 9),
            "gp": row_vals(is_ws, 10),
            "gm": row_vals(is_ws, 11),
            "sga": row_vals(is_ws, 12),
            "sga_pct": row_vals(is_ws, 13),
            "da": row_vals(is_ws, 14),
            "impair": row_vals(is_ws, 16),
            "ebit": row_vals(is_ws, 18),
            "ebitm": row_vals(is_ws, 19),
            "int_net": row_vals(is_ws, 20),
            "ebt": row_vals(is_ws, 21),
            "tax": row_vals(is_ws, 22),
            "etr": row_vals(is_ws, 23),
            "ni": row_vals(is_ws, 24),
            "nm": row_vals(is_ws, 25),
            "basic_sh": row_vals(is_ws, 26),
            "dil_sh": row_vals(is_ws, 27),
            "eps": row_vals(is_ws, 29),
            "dps": row_vals(is_ws, 30),
            "sbc": row_vals(is_ws, 33),
            "ebitda": row_vals(is_ws, 34),
            "ebitdam": row_vals(is_ws, 35),
            "adj_ebit": row_vals(is_ws, 37),
            "adj_ebitm": row_vals(is_ws, 38),
            "adj_eps": row_vals(is_ws, 41),
        },
        "cash_flow": {
            "cfo": row_vals(cf_ws, 15),
            "capex": row_vals(cf_ws, 18),
            "slb_proc": row_vals(cf_ws, 19),
            "acq": row_vals(cf_ws, 20),
            "cfi": row_vals(cf_ws, 22),
            "buybacks": row_vals(cf_ws, 27),
            "dividends": row_vals(cf_ws, 29),
            "cff": row_vals(cf_ws, 30),
            "end_cash": row_vals(cf_ws, 34),
            "fcf_std": row_vals(cf_ws, 38),
            "fcf_net_slb": row_vals(cf_ws, 40),
            "net_capex": row_vals(cf_ws, 42),
            "ufcf_5y": [round(dcf_ws.cell(36, c).value, 1) for c in range(3, 8)],
        },
        "balance_sheet": {
            "cash": row_vals(bs_ws, 7),
            "inv": row_vals(bs_ws, 8),
            "ppe_net": row_vals(bs_ws, 12),
            "rou": row_vals(bs_ws, 13),
            "total_assets": row_vals(bs_ws, 17),
            "ap": row_vals(bs_ws, 21),
            "lt_debt": row_vals(bs_ws, 29),
            "total_liab": row_vals(bs_ws, 35),
            "equity": row_vals(bs_ws, 42),
            "corp_debt": row_vals(bs_ws, 47),
            "net_debt": row_vals(bs_ws, 48),
            "op_leases": row_vals(bs_ws, 49),
            "net_debt_ebitda": row_vals(bs_ws, 50),
            "dio": row_vals(bs_ws, 51),
            "dpo": row_vals(bs_ws, 52),
        },
        "comps": [
            {
                "name": comp_ws.cell(r, 1).value,
                "price": comp_ws.cell(r, 2).value,
                "mcap": round(comp_ws.cell(r, 4).value, 1) if isinstance(comp_ws.cell(r, 4).value, (int, float)) else None,
                "ev": round(comp_ws.cell(r, 7).value, 1) if isinstance(comp_ws.cell(r, 7).value, (int, float)) else None,
                "rev": round(comp_ws.cell(r, 8).value, 1) if isinstance(comp_ws.cell(r, 8).value, (int, float)) else None,
                "rev_g": round(comp_ws.cell(r, 9).value, 4) if isinstance(comp_ws.cell(r, 9).value, (int, float)) else None,
                "gm": round(comp_ws.cell(r, 10).value, 4) if isinstance(comp_ws.cell(r, 10).value, (int, float)) else None,
                "ebitdam": round(comp_ws.cell(r, 12).value, 4) if isinstance(comp_ws.cell(r, 12).value, (int, float)) else None,
                "ev_ebitda": round(comp_ws.cell(r, 13).value, 2) if isinstance(comp_ws.cell(r, 13).value, (int, float)) else None,
                "fwd_pe": round(comp_ws.cell(r, 14).value, 2) if isinstance(comp_ws.cell(r, 14).value, (int, float)) else None,
            }
            for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 20, 22]
        ],
    }
    return snap


if __name__ == "__main__":
    # Pass 1: Build Bear (Case=1) & Bull (Case=3) temp workbooks and recalculate via LibreOffice to capture exact toggled values
    tmp_bear = Path("/tmp/TSCO_Bear_check.xlsx")
    tmp_bull = Path("/tmp/TSCO_Bull_check.xlsx")
    build_workbook(case_num=1, out_path=tmp_bear)
    build_workbook(case_num=3, out_path=tmp_bull)

    for p in (tmp_bear, tmp_bull):
        r = subprocess.run(
            ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(p), "60", "--in-place"],
            capture_output=True, text=True, check=True,
        )
        print(f"Recalc {p.name}: exit 0")

    def read_case_metrics(path: Path):
        wb = openpyxl.load_workbook(path, data_only=True)
        is_ws = wb["Income Statement"]
        bs_ws = wb["Balance Sheet"]
        cf_ws = wb["Cash Flow Statement"]
        dcf_ws = wb["DCF"]
        vs_ws = wb["Valuation Summary"]

        bs_checks = [round(bs_ws.cell(44, c).value or 0.0, 4) for c in DATA_COLS]
        cf_checks = [round(cf_ws.cell(35, c).value or 0.0, 4) for c in DATA_COLS]
        sens_chk1 = round(dcf_ws["C68"].value or 0.0, 6)
        sens_chk2 = round(dcf_ws["C77"].value or 0.0, 6)

        rev_25 = is_ws["F7"].value
        rev_30 = is_ws["L7"].value
        cagr = (rev_30 / rev_25) ** (1 / 5) - 1
        ebitm_30 = is_ws["L19"].value
        dcf_perp = dcf_ws["C57"].value
        dcf_exit = dcf_ws["D57"].value
        blended = vs_ws["G20"].value
        print(
            f"  {path.name}: Rev30=${rev_30:,.1f}M (CAGR {cagr:.2%}), EBIT30={ebitm_30:.2%}, "
            f"DCF_Perp=${dcf_perp:.2f}, DCF_Exit=${dcf_exit:.2f}, Blended=${blended:.2f}, "
            f"BS_max_err={max(abs(x) for x in bs_checks):.4f}, CF_max_err={max(abs(x) for x in cf_checks):.4f}, "
            f"SensChk=({sens_chk1:.4f}, {sens_chk2:.4f})"
        )
        assert all(abs(x) < 0.01 for x in bs_checks), f"BS check failed: {bs_checks}"
        assert all(abs(x) < 0.01 for x in cf_checks), f"CF check failed: {cf_checks}"
        assert abs(sens_chk1) < 0.01 and abs(sens_chk2) < 0.01, f"Sens check failed: {sens_chk1}, {sens_chk2}"
        return (round(cagr, 4), round(ebitm_30, 4), round(dcf_perp, 2), round(blended, 2))

    bear_vals = read_case_metrics(tmp_bear)
    bull_vals = read_case_metrics(tmp_bull)

    # Pass 2: Build canonical Base Case (Case=2) workbook with exact verified Bear & Bull scenario outputs
    build_workbook(case_num=2, bear_vals=bear_vals, bull_vals=bull_vals, out_path=OUT_XLSX)
    tmp_bear.unlink(missing_ok=True)
    tmp_bull.unlink(missing_ok=True)

    # Recalculate canonical workbook in-place
    rec = subprocess.run(
        ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(OUT_XLSX), "60", "--in-place"],
        capture_output=True, text=True, check=True,
    )
    print("\nCanonical recalc_xlsx.py output:\n", rec.stdout)

    # Verify Base Case checks & dump snapshot
    read_case_metrics(OUT_XLSX)
    snap = extract_snapshot(OUT_XLSX)
    (DATA_DIR / "model_snapshot.json").write_text(json.dumps(snap, indent=2))
    print("\nHeadline Snapshot:")
    print(json.dumps(snap["headline"], indent=2))
    print("\nFootball Field:")
    for ff in snap["football_field"]:
        print(" ", ff)
    print("\nScenarios:")
    for sc in snap["scenarios"]:
        print(" ", sc)

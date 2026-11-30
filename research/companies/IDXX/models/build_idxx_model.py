#!/usr/bin/env python3
"""
Institutional Integrated 9-Tab Financial & Valuation Model Generator
Company: IDEXX Laboratories, Inc. (NASDAQ: IDXX)
Valuation Date: November 28, 2026 (Market Close: November 27, 2026 = $719.23)

Canonical Tabs:
  Task 2 (Operating Model):
    1. Revenue Model
    2. Income Statement
    3. Cash Flow Statement
    4. Balance Sheet
    5. Scenarios (Single workbook Case selector: 1=Bear, 2=Base, 3=Bull)
  Task 3 (Valuation Model):
    6. WACC (Gross Capitalization E+D+P)
    7. DCF (Live-linked to Task 2 statements & Scenarios!Case + two live 5x5 SUMPRODUCT sensitivity grids)
    8. Comparable Companies (8 peers + Max/75th/Median/25th/Min stats)
    9. Valuation Summary (Reconciliation, weighting, Bear/Base/Bull & Football Field inputs)
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# Institutional styling palette (.agents/rules/financial-modeling.md)
COLOR_NAVY = "1F4E79"
COLOR_SUBHEADER = "D9E1F2"
COLOR_INPUT_BG = "F2F2F2"
COLOR_HIGHLIGHT = "BDD7EE"
COLOR_WHITE = "FFFFFF"
COLOR_BORDER = "BFBFBF"

FONT_FAMILY = "Calibri"
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_WHITE)
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=COLOR_WHITE)
FONT_COL_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=COLOR_SUBHEADER, end_color=COLOR_SUBHEADER, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_INPUT_BG, end_color=COLOR_INPUT_BG, fill_type="solid")
FILL_HIGHLIGHT = PatternFill(start_color=COLOR_HIGHLIGHT, end_color=COLOR_HIGHLIGHT, fill_type="solid")

THIN_SIDE = Side(style="thin", color=COLOR_BORDER)
TOP_THIN = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_DEC_1 = "#,##0.0"
FMT_DEC_2 = "0.00"
FMT_DEC_4 = "0.0000"
FMT_MULT = "0.0\"x\""
FMT_INT = "0"

# Period columns across 3-statement & revenue tabs:
# Col B(2)=FY2022A, C(3)=FY2023A, D(4)=FY2024A, E(5)=FY2025A,
# F(6)=FY2026E, G(7)=FY2027E, H(8)=FY2028E, I(9)=FY2029E, J(10)=FY2030E, K(11)=FY2031E, L(12)=LTM Q3'26 / Q3'26A
PERIODS_IS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    "LTM Q3'26",
]
PERIODS_BS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    "Q3 2026A",
]

# Audited historical data ($ millions, exact from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q & Q3 2026 Earnings Release)
# LTM Q3'26 = FY2025A + 9M 2026A - 9M 2025A
HIST_REV_SEG = {
    "VetLab Consumables":      [1057.236, 1188.261, 1303.250, 1496.752, 1496.752 + 1286.164 - 1107.704],
    "Rapid Assay Products":    [ 313.667,  344.494,  359.754,  348.950,  348.950 +  275.648 -  272.912],
    "Reference Lab & Consult": [1178.113, 1278.617, 1336.121, 1424.073, 1424.073 + 1191.987 - 1074.825],
    "CAG Services & Access.":  [ 111.264,  124.053,  130.367,  137.424,  137.424 +  108.578 -  102.094],
    "CAG Capital Instruments": [ 147.326,  137.603,  131.928,  200.206,  200.206 +  141.115 -  142.073],
    "Vet Software Recurring":  [ 180.973,  214.597,  250.359,  276.338,  276.338 +  227.351 -  205.735],
    "Imaging & Hardware":      [  70.214,   64.731,   62.265,   69.542,   69.542 +   57.413 -   49.470],
    "Water":                   [ 155.720,  168.149,  185.112,  201.149,  201.149 +  167.665 -  150.619],
    "Livestock, Poultry & Dairy": [122.607, 121.659, 122.060,  131.787,  131.787 +  102.492 -   94.302],
    "Other":                   [  30.204,   18.789,   16.288,   17.481,   17.481 +   13.229 -   13.389],
}

# Geographic Revenue ($M) — Americas (US, Canada, LatAm), EMEA, Asia Pacific
# Note: Q3 2026 10-Q/Release breaks out US vs International; regional split of International LTM uses FY2025 EMEA/APAC/Ex-US Americas proportions
_ltm_us = 2752.785 + 2264.782 - 2077.770  # 2939.797
_ltm_intl = (4303.702 - 2752.785) + 1306.860 - 1135.353  # 1722.424
_fy25_intl = 4303.702 - 2752.785  # 1550.917
_sh_ca_la = (167.325 + 90.411) / _fy25_intl
_sh_emea = 937.252 / _fy25_intl
_sh_apac = 355.929 / _fy25_intl

HIST_REV_GEO = {
    "United States":           [2182.959, 2391.427, 2533.174, 2752.785, _ltm_us],
    "Canada & Latin America":  [ 217.778,  234.033,  236.575,  257.736, _ltm_intl * _sh_ca_la],
    "EMEA":                    [ 647.034,  716.184,  806.731,  937.252, _ltm_intl * _sh_emea],
    "Asia Pacific":            [ 319.553,  319.309,  321.024,  355.929, _ltm_intl * _sh_apac],
}

# Historical Income Statement ($M) — FY22A, FY23A, FY24A, FY25A, LTM Q3'26
HIST_IS = {
    "COGS":       [1362.986, 1470.983, 1518.577, 1644.123, 1644.123 + 1305.518 - 1211.658],
    "S&M":        [ 524.505,  566.066,  588.507,  643.547,  643.547 +  516.377 -  476.487],
    "G&A":        [ 326.248,  335.825,  442.291,  404.794,  404.794 +  359.213 -  296.178],
    "R&D":        [ 254.820,  190.951,  219.792,  251.207,  251.207 +  200.034 -  184.374],
    "IntExp":     [ -39.858,  -41.581,  -31.205,  -38.852,  -38.852 +  -25.382 -  -29.642],
    "IntInc":     [   1.065,    5.629,   12.699,    3.010,    3.010 +    2.170 -    2.423],
    "OtherNonOp": [   0.000,    0.000,    0.000,    0.000,    4.703],
    "Tax":        [ 180.883,  216.134,  221.964,  264.725,  264.725 +  237.988 -  205.931],
    "DA":         [ 111.900,  114.908,  129.936,  145.183,  145.183 +  119.297 -  106.462],
    "SBC":        [  49.770,   59.739,   60.295,   60.013,   60.013 +   48.644 -   43.902],
    "BasicSh":    [  83.623,   83.066,   82.467,   80.427,   79.139],
    "DilutedSh":  [  84.600,   83.978,   83.246,   81.025,   79.512],
}

# Historical Cash Flow Statement ($M) — FY22A, FY23A, FY24A, FY25A, LTM Q3'26
HIST_CF = {
    "DA":          [ 111.900,  114.908,  129.936,  145.183,  145.183 +  119.297 -  106.462],
    "SBC":         [  49.770,   59.739,   60.295,   60.013,   60.013 +   48.644 -   43.902],
    "DefTax":      [ -35.065,  -48.306,  -24.194,  131.204,  131.204 +   18.908 -   99.675],
    "OtherNonCash":[  10.820,    7.556,    8.335,   13.455,   13.455 +   11.375 -    9.223],
    "ChgAR":       [ -41.398,  -53.871,  -28.280,  -68.722,  -68.722 +  -72.762 -  -82.586],
    "ChgInv":      [-121.731,  -28.651,  -28.001,   -0.789,   -0.789 +   -0.123 -   -2.202],
    "ChgAP":       [   3.467,   -0.557,    8.086,   -8.573,   -8.573 +   22.578 -   -4.977],
    "ChgDefRev":   [ -11.019,   -3.032,   -4.378,    6.929,    6.929],  # 10-Q rolls DefRev into Other A&L
    "ChgOtherWC":  [-102.849,   13.682,  -80.665, -156.359, -156.359 +  -18.793 - -154.728],
    "CapEx":       [-148.838, -133.631, -120.922, -124.676, -124.676 +  -85.560 -  -95.242],
    "Acq":         [ -21.512,    0.000,  -86.694,  -13.550,  -13.550 + -227.122 -  -13.350],
    "OtherCFI":    [ -25.000,    8.377,    0.554,    1.987,    1.987 +    5.542 -    0.483],
    "NetDebtFlow": [ 430.065, -404.000,  -75.000,  -34.123,  -34.123 +    1.000 -  101.614],
    "Buybacks":    [-819.711,  -71.920, -837.034,-1216.964,-1216.964 + -810.014 - -979.190],
    "OptESPPNet":  [  18.710,   33.924,   33.961,   86.123,   86.123 +   71.548 -   68.314],
    "FXCash":      [  -8.606,    2.126,   -9.532,   11.202,   11.202 +   -1.055 -   11.226],
    "BegCash":     [ 144.454,  112.546,  453.932,  288.266,  208.166],
}

# Historical Balance Sheet ($M) — FY22A, FY23A, FY24A, FY25A, Q3 2026A (exact from 10-K & 10-Q)
HIST_BS = {
    "Cash":         [ 112.546,  453.932,  288.266,  180.070,  197.536],
    "AR":           [ 400.619,  457.445,  473.575,  552.378,  615.799],
    "Inv":          [ 367.823,  380.282,  381.877,  377.756,  390.874],
    "OtherCA":      [ 220.489,  203.595,  256.179,  303.623,  295.795],
    "PPE_Net":      [ 649.474,  702.177,  713.123,  747.380,  732.131],
    "ROU":          [ 118.618,  115.499,  116.129,  123.228,  119.828],
    "Goodwill":     [ 361.795,  365.961,  405.100,  414.004,  640.506],
    "Intangibles":  [  97.672,   84.500,  111.676,  109.843,  117.772],
    "OtherLTA":     [ 417.729,  496.534,  547.518,  542.477,  596.868],
    "AP":           [ 110.221,  110.643,  114.211,  110.408,  154.086],
    "Accrued":      [ 433.662,  478.712,  502.119,  530.147,  520.957],
    "CreditFac":    [ 579.000,  250.000,  250.000,  398.000,  474.000],
    "CurrLTDebt":   [  74.982,   74.997,  167.787,   74.995,   74.998],
    "DefRevCur":    [  37.938,   37.195,   33.799,   35.264,   40.181],
    "DefTaxLiab":   [   8.150,    7.235,   11.312,   31.865,   61.167],
    "LTDebt":       [ 694.387,  622.883,  449.786,  374.842,  299.879],
    "DefRevLT":     [  30.862,   28.533,   26.939,   32.177,   32.709],
    "OpLeaseLT":    [ 101.239,   99.671,   97.836,  101.151,   97.530],
    "OtherLTL":     [  67.587,   65.526,   44.341,   56.527,   82.425],
    "CS_APIC":      [1473.934, 1580.316, 1684.647, 1837.587, 1969.504],  # Common Stock + APIC
    "DSU":          [   5.182,    5.530,    5.885,    6.094,    5.965],
    "RetEarnings":  [3599.529, 4444.571, 5332.438, 6391.902, 7325.905],
    "AOCI":         [ -77.796,  -71.206,  -93.645,  -68.844,  -60.482],
    "Treasury":     [-4392.112,-4474.681,-5334.012,-6561.356,-7371.715],
}


def _comment(text: str) -> Comment:
    return Comment(text, "Equity Research Harness")


def _banner(ws, row: int, max_col: int, title: str, font: Font = FONT_SECTION) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = font
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22 if font == FONT_TITLE else 19


def _col_headers(ws, row: int, headers: list[str]) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = FONT_COL_HEADER
        c.fill = FILL_SUBHEADER
        c.border = BORDER_CELL
        c.alignment = Alignment(horizontal="left" if idx == 1 else "right", vertical="center")
    ws.row_dimensions[row].height = 18


def _in(ws, row: int, col: int, val, fmt: str, note: str, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_INPUT
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    if note:
        c.comment = _comment(note)
    return c


def _fm(ws, row: int, col: int, formula: str, fmt: str, *, bold: bool = False,
        link: bool = False, hi: bool = False, border: Border | None = None):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if hi:
        c.fill = FILL_HIGHLIGHT
    if border is not None:
        c.border = border
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    return c


def _set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# =============================================================================
# TAB 5 (BUILT FIRST FOR SHARED REFERENCES): SCENARIOS
# =============================================================================
# Locked Scenarios row map (used by Revenue Model, IS, CF, BS, DCF)
SCEN_CASE_ROW = 4
SCEN_ACT_REV_ADJ = 27      # Revenue growth spread vs Base (Bear=-3.0%/-3.5%, Base=0%, Bull=+2.0%)
SCEN_ACT_GM = 28           # Gross Margin % (FY26E..FY31E -> cols C..H)
SCEN_ACT_SM = 29           # S&M % of Revenue
SCEN_ACT_GA = 30           # G&A % of Revenue
SCEN_ACT_RD = 31           # R&D % of Revenue
SCEN_ACT_DA = 32           # D&A % of Revenue
SCEN_ACT_CAPEX = 33        # CapEx % of Revenue
SCEN_ACT_TAX = 34          # Effective Tax Rate
SCEN_ACT_BUYBACK_PCT = 35  # Share Repurchases % of FCF
SCEN_ACT_TG = 36           # Terminal Growth Rate (scalar col C)
SCEN_ACT_EXIT_M = 37       # Exit EV/EBITDA Multiple (scalar col C)

# Bear block rows 8..18 (stride 12? Let's use clean stride 13: Bear=8..18, Base=21..31, Bull=34..44 -> Active=48..58)
# Let's define exact constants cleanly!
SC_STRIDE = 14
SC_BEAR_BANNER = 7   # header 8, metrics 9..19 (11 rows)
SC_BASE_BANNER = 21  # header 22, metrics 23..33
SC_BULL_BANNER = 35  # header 36, metrics 37..47
SC_ACT_BANNER  = 49  # header 50, metrics 51..61

SC_FIRST_METRIC = 9
SC_LAST_METRIC  = 47

# Offsets 0..10 within each 11-row block:
OFF_REV_ADJ   = 0   # row 51
OFF_GM        = 1   # row 52
OFF_SM        = 2   # row 53
OFF_GA        = 3   # row 54
OFF_RD        = 4   # row 55
OFF_DA        = 5   # row 56
OFF_CAPEX     = 6   # row 57
OFF_TAX       = 7   # row 58
OFF_BUYBACK   = 8   # row 59
OFF_TG        = 9   # row 60
OFF_EXIT_M    = 10  # row 61

# Active row numbers on Scenarios sheet (cols C..H = FY26E..FY31E)
ROW_SC_ACT_REV_ADJ = 51
ROW_SC_ACT_GM      = 52
ROW_SC_ACT_SM      = 53
ROW_SC_ACT_GA      = 54
ROW_SC_ACT_RD      = 55
ROW_SC_ACT_DA      = 56
ROW_SC_ACT_CAPEX   = 57
ROW_SC_ACT_TAX     = 58
ROW_SC_ACT_BUYBACK = 59
ROW_SC_ACT_TG      = 60
ROW_SC_ACT_EXIT_M  = 61

ROW_SC_TG_BEAR = SC_BEAR_BANNER + 2 + OFF_TG  # 18
ROW_SC_TG_BASE = SC_BASE_BANNER + 2 + OFF_TG  # 32
ROW_SC_TG_BULL = SC_BULL_BANNER + 2 + OFF_TG  # 46


def build_scenarios_sheet(ws, wb: openpyxl.Workbook, default_case: int = 2) -> None:
    ws.views.sheetView[0].showGridLines = True
    proj_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    _banner(ws, 1, 9, "IDEXX LABORATORIES (IDXX) — SCENARIO CONTROL & DRIVER ASSUMPTIONS (BEAR / BASE / BULL)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Single workbook-wide scenario control driving 3-Statement Projections & DCF Valuation | All forward drivers [ASSUMPTION]").font = FONT_NOTE

    ws.cell(row=SCEN_CASE_ROW, column=1, value="Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = FONT_FORMULA_BOLD
    c_case = _in(ws, SCEN_CASE_ROW, 2, default_case, FMT_INT, "Named cell `Case`: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]", bold=True)
    c_case.fill = FILL_HIGHLIGHT
    wb.defined_names["Case"] = DefinedName("Case", attr_text=f"Scenarios!$B${SCEN_CASE_ROW}")

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Case"
    dv.error = "Case must be 1, 2, or 3."
    ws.add_data_validation(dv)
    dv.add(f"B{SCEN_CASE_ROW}")

    lbl = ws.cell(row=SCEN_CASE_ROW, column=3, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    lbl.font = FONT_FORMULA_BOLD
    lbl.fill = FILL_HIGHLIGHT
    lbl.alignment = Alignment(horizontal="center", vertical="center")
    lbl.border = BORDER_CELL

    metrics = [
        ("Revenue Growth Adjustment vs. Base", "%", FMT_PCT, True),
        ("Gross Margin %", "%", FMT_PCT, True),
        ("Sales & Marketing % of Revenue", "%", FMT_PCT, True),
        ("General & Administrative % of Revenue", "%", FMT_PCT, True),
        ("Research & Development % of Revenue", "%", FMT_PCT, True),
        ("Depreciation & Amortization % of Revenue", "%", FMT_PCT, True),
        ("Capital Expenditures % of Revenue", "%", FMT_PCT, True),
        ("Effective Income Tax Rate", "%", FMT_PCT, True),
        ("Share Repurchases % of Levered FCF", "%", FMT_PCT, True),
        ("Terminal Growth Rate (g)", "%", FMT_PCT_2, False),
        ("Exit EV/EBITDA Multiple (FY2031E)", "x", FMT_MULT, False),
    ]

    # FY26E anchored tightly to Q3 2026 guidance ($4,754M rev, 32.2% EBIT margin, 20.5% ETR, $160M CapEx)
    # FY27E-FY31E reflect Bear/Base/Bull differentiation
    blocks = [
        (SC_BEAR_BANNER, "1A. BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged Visit Contraction & Competitive Bundling", {
            0: [-0.003, -0.030, -0.037, -0.037, -0.035, -0.033],  # FY27-31 rev growth ~6.5% -> 4.5%
            1: [ 0.629,  0.628,  0.628,  0.627,  0.626,  0.625],  # GM compresses slightly
            2: [ 0.147,  0.147,  0.147,  0.147,  0.147,  0.147],
            3: [ 0.106,  0.104,  0.103,  0.102,  0.101,  0.100],
            4: [ 0.058,  0.058,  0.058,  0.058,  0.058,  0.058],  # EBIT ~31.8% -> 32.0%
            5: [ 0.034,  0.034,  0.034,  0.034,  0.034,  0.034],
            6: [ 0.034,  0.035,  0.035,  0.035,  0.035,  0.035],
            7: [ 0.205,  0.220,  0.220,  0.220,  0.220,  0.220],
            8: [ 0.880,  0.800,  0.800,  0.800,  0.800,  0.800],
            9: [ 0.0275],
            10:[ 20.0],
        }),
        (SC_BASE_BANNER, "1B. BASE CASE ASSUMPTIONS (Case = 2) — Innovation-Led Compounding Offset by Modest U.S. Visit Drag", {
            0: [ 0.000,  0.000,  0.000,  0.000,  0.000,  0.000],  # Base segment build: FY27-31 ~9.5% -> 7.8% (8.7% CAGR)
            1: [ 0.631,  0.637,  0.642,  0.646,  0.650,  0.653],  # +40-60bps/yr mix shift
            2: [ 0.146,  0.145,  0.144,  0.143,  0.142,  0.141],  # Commercial leverage
            3: [ 0.105,  0.104,  0.103,  0.102,  0.102,  0.102],  # G&A scales post-CoVet
            4: [ 0.058,  0.058,  0.058,  0.058,  0.058,  0.058],  # Sustained R&D engine (~5.8%)
            5: [ 0.034,  0.034,  0.034,  0.034,  0.034,  0.034],  # D&A ~3.4%
            6: [ 0.0337, 0.034,  0.034,  0.034,  0.034,  0.034],  # FY26E ~$160M guidance
            7: [ 0.205,  0.215,  0.215,  0.215,  0.215,  0.215],  # FY26E 20.5% guidance -> 21.5% normalized
            8: [ 0.880,  0.880,  0.880,  0.880,  0.880,  0.880],  # Disciplined ~88% FCF buyback return
            9: [ 0.0325],
            10:[ 26.0],
        }),
        (SC_BULL_BANNER, "1C. BULL CASE ASSUMPTIONS (Case = 3) — Visit Rebound + Aging Pet Wave + MultiCue/inVue/CoVet Acceleration", {
            0: [ 0.003,  0.020,  0.020,  0.021,  0.020,  0.020],  # FY27-31 rev growth ~11.5% -> 9.8% (10.7% CAGR)
            1: [ 0.633,  0.644,  0.652,  0.659,  0.665,  0.670],  # Strong consumables + SaaS mix
            2: [ 0.145,  0.142,  0.140,  0.138,  0.137,  0.136],
            3: [ 0.104,  0.101,  0.099,  0.098,  0.097,  0.096],
            4: [ 0.058,  0.059,  0.060,  0.060,  0.060,  0.060],  # EBIT expands to 37.8%
            5: [ 0.034,  0.033,  0.033,  0.032,  0.032,  0.032],
            6: [ 0.0335, 0.033,  0.033,  0.033,  0.033,  0.033],
            7: [ 0.205,  0.210,  0.210,  0.210,  0.210,  0.210],
            8: [ 0.880,  0.900,  0.900,  0.900,  0.900,  0.900],
            9: [ 0.0350],
            10:[ 31.0],
        }),
    ]

    for b_row, b_title, vals_map in blocks:
        _banner(ws, b_row, 9, b_title)
        _col_headers(ws, b_row + 1, ["Assumption", "Units", *proj_yrs, "Notes"])
        for off, (label, unit, fmt, is_ann) in enumerate(metrics):
            r = b_row + 2 + off
            ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
            ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
            vals = vals_map[off]
            if is_ann:
                for i, v in enumerate(vals):
                    _in(ws, r, 3 + i, v, fmt, f"{b_title}: {label} ({proj_yrs[i]}) [ASSUMPTION]")
            else:
                _in(ws, r, 3, vals[0], fmt, f"{b_title}: {label} [ASSUMPTION]")
                ws.cell(row=r, column=9, value="Scalar terminal valuation driver").font = FONT_NOTE

    # Active Case Consolidation Block (Rows 49..61)
    _banner(ws, SC_ACT_BANNER, 9, "2. ACTIVE CASE ASSUMPTIONS (DRIVEN BY INDEX / SINGLE WORKBOOK `Case` SELECTOR)")
    _col_headers(ws, SC_ACT_BANNER + 1, ["Active Assumption", "Units", *proj_yrs, "Formula Basis"])
    for off, (label, unit, fmt, is_ann) in enumerate(metrics):
        r = SC_ACT_BANNER + 2 + off
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if not is_ann else FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        if is_ann:
            for i in range(6):
                col = 3 + i
                cl = get_column_letter(col)
                f = f"=INDEX({cl}${SC_FIRST_METRIC}:{cl}${SC_LAST_METRIC},(INT(Case)-1)*{SC_STRIDE}+{off+1})"
                _fm(ws, r, col, f, fmt)
            ws.cell(row=r, column=9, value="Live INDEX over Bear/Base/Bull blocks").font = FONT_NOTE
        else:
            f = f"=INDEX(C${SC_FIRST_METRIC}:C${SC_LAST_METRIC},(INT(Case)-1)*{SC_STRIDE}+{off+1})"
            _fm(ws, r, 3, f, fmt, bold=True)
            ws.cell(row=r, column=9, value="Active scalar linked by DCF tab").font = FONT_NOTE

    # Section 3: Active Case Financial Output Summary (linked live to IS / CF) — Rows 63..74
    _banner(ws, 63, 9, "3. ACTIVE CASE FINANCIAL OUTPUT SUMMARY (LIVE LINKS TO 3-STATEMENT MODEL)")
    _col_headers(ws, 64, ["Output Metric", "Units", *proj_yrs, "5Y CAGR (26E-31E)"])
    out_rows = [
        (65, "Total Revenue", "$M", "'Income Statement'!{c}6", FMT_CURR, True, "=(H65/C65)^(1/5)-1"),
        (66, "Revenue YoY Growth %", "%", "'Income Statement'!{c}7", FMT_PCT, False, None),
        (67, "Gross Margin %", "%", "'Income Statement'!{c}10", FMT_PCT, False, None),
        (68, "Operating Income (EBIT)", "$M", "'Income Statement'!{c}15", FMT_CURR, True, "=(H68/C68)^(1/5)-1"),
        (69, "Operating Margin %", "%", "'Income Statement'!{c}16", FMT_PCT, False, None),
        (70, "GAAP EBITDA", "$M", "'Income Statement'!{c}27", FMT_CURR, True, "=(H70/C70)^(1/5)-1"),
        (71, "EBITDA Margin %", "%", "'Income Statement'!{c}28", FMT_PCT, False, None),
        (72, "GAAP Net Income", "$M", "'Income Statement'!{c}23", FMT_CURR, True, "=(H72/C72)^(1/5)-1"),
        (73, "GAAP Diluted EPS", "$", "'Income Statement'!{c}26", FMT_PRICE, True, "=(H73/C73)^(1/5)-1"),
        (74, "Levered Free Cash Flow (CFO - CapEx)", "$M", "'Cash Flow Statement'!{c}25", FMT_CURR, True, "=(H74/C74)^(1/5)-1"),
    ]
    # Note: on IS/CF, FY26E..FY31E are columns F..K (6..11)
    for r, label, unit, tmpl, fmt, bld, cagr_f in out_rows:
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if bld else FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        for i in range(6):
            src_col = get_column_letter(6 + i)  # F..K
            _fm(ws, r, 3 + i, "=" + tmpl.format(c=src_col), fmt, bold=bld, link=True)
        if cagr_f:
            _fm(ws, r, 9, cagr_f, FMT_PCT, bold=True)

    # Section 4: Written Scenario Rationale (Rows 76..80)
    _banner(ws, 76, 9, "4. SCENARIO RATIONALE & KEY TRIGGERS [ASSUMPTION]")
    notes = [
        (77, "Bear Case (Case=1, 20% Prob): U.S. clinical visits remain -2.5% to -3.0%/yr amid vet fee fatigue; Zoetis/Antech bundling caps net price to ~2%; FY26E-31E rev CAGR ~5.3%, EBIT margin stalls ~32.0%, exit 20x EBITDA."),
        (78, "Base Case (Case=2, 60% Prob): U.S. visits normalize near flat by FY28E as aging pandemic pets lift bloodwork; inVue Dx/Cancer Dx/MultiCue Dx/CoVetAI drive ~8.7% FY26E-31E rev CAGR, EBIT margin +300 bps to 35.2%, exit 26x EBITDA."),
        (79, "Bull Case (Case=3, 20% Prob): U.S. clinical visits rebound +1-2%/yr; rapid global inVue Dx FNA, multi-cancer panel & MultiCue Dx uptake drive ~10.7% rev CAGR, EBIT margin reaches 37.8%, sustained 31x exit EBITDA."),
    ]
    for r, txt in notes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        c = ws.cell(row=r, column=1, value=txt)
        c.font = FONT_NOTE
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 24

    _set_widths(ws, {1: 44, 2: 10, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 36})


# =============================================================================
# TAB 1: REVENUE MODEL
# =============================================================================
REV_ROW_TOTAL = 19  # Locked total revenue row linked by Income Statement

def build_revenue_model_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 12, "IDEXX LABORATORIES (IDXX) — DISAGGREGATED REVENUE MODEL ($M)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Historical actuals per FY2023 10-K, FY2025 10-K & Q3 2026 10-Q/Release | Forward projections [ASSUMPTION] driven by Scenarios!Case").font = FONT_NOTE

    # Section A: Revenue by Product / Segment (Rows 4..20)
    _banner(ws, 4, 12, "1. REVENUE BY SEGMENT & PRODUCT / SERVICE CATEGORY ($M)")
    _col_headers(ws, 5, ["Segment / Product Line", *PERIODS_IS])

    # Segment rows 6..15, Subtotals: CAG Diagnostics Recurring (row 16), Total CAG (row 17), Non-CAG (row 18), Total Rev (row 19), YoY Growth (row 20)
    # Wait: let's place subtotals in natural reading order!
    # Row 6: IDEXX VetLab Consumables
    # Row 7: Rapid Assay Products
    # Row 8: Reference Lab & Consulting Services
    # Row 9: CAG Diagnostics Services & Accessories
    # Row 10: Subtotal: CAG Diagnostics Recurring Revenue (=SUM(6:9))
    # Row 11: CAG Diagnostics Capital — Instruments
    # Row 12: Veterinary Software & Services — Recurring
    # Row 13: Diagnostic Imaging & Systems Hardware
    # Row 14: Subtotal: Total Companion Animal Group (CAG) (=10+11+12+13)
    # Row 15: Water Segment
    # Row 16: Livestock, Poultry & Dairy (LPD) Segment
    # Row 17: Other Revenue (OPTI Medical & Out-licensing)
    # Row 18: (blank separator or direct) -> Let's put Total Consolidated Revenue on Row 19!
    # Actually Row 18 = Total Non-CAG (Water + LPD + Other), Row 19 = TOTAL CONSOLIDATED REVENUE (=14+18), Row 20 = YoY Growth %!
    seg_rows = [
        (6,  "IDEXX VetLab Consumables",              "VetLab Consumables",      23),
        (7,  "Rapid Assay Products",                  "Rapid Assay Products",    24),
        (8,  "Reference Laboratory & Consulting",     "Reference Lab & Consult", 25),
        (9,  "CAG Diagnostics Services & Accessories","CAG Services & Access.",  26),
        (11, "CAG Diagnostics Capital — Instruments", "CAG Capital Instruments", 27),
        (12, "Veterinary Software — Recurring (SaaS)","Vet Software Recurring",  28),
        (13, "Diagnostic Imaging & Hardware",         "Imaging & Hardware",      29),
        (15, "Water Segment",                         "Water",                   30),
        (16, "Livestock, Poultry & Dairy (LPD)",      "Livestock, Poultry & Dairy", 31),
        (17, "Other Revenue (OPTI Medical / Other)",  "Other",                   32),
    ]

    # Base growth rate assumptions for each of the 10 lines across FY26E..FY31E (Rows 23..32)
    base_growth_assump = {
        23: [0.150, 0.130, 0.122, 0.114, 0.106, 0.098],  # VetLab Consumables (inVue Dx + Catalyst proBNP/Cortisol + MultiCue)
        24: [0.010, 0.015, 0.020, 0.020, 0.020, 0.020],  # Rapid Assay (mature, visit-sensitive)
        25: [0.102, 0.090, 0.088, 0.084, 0.080, 0.075],  # Reference Labs (Cancer Dx multi-cancer + Fecal Dx + intl)
        26: [0.060, 0.060, 0.058, 0.055, 0.052, 0.050],  # CAG Services & Accessories
        27: [-0.010, 0.050, 0.060, 0.040, 0.030, 0.030], # Capital Instruments (inVue normalization FY26 -> MultiCue Dx FY27-28)
        28: [0.115, 0.135, 0.130, 0.125, 0.120, 0.115],  # Vet Software Recurring (ezyVet, Neo, Vello + CoVetAI)
        29: [0.150, 0.070, 0.060, 0.055, 0.050, 0.045],  # Imaging & Hardware (ImageVue DR50 Plus)
        30: [0.100, 0.075, 0.070, 0.068, 0.065, 0.062],  # Water (steady regulatory compounder)
        31: [0.065, 0.040, 0.038, 0.035, 0.035, 0.035],  # LPD
        32: [-0.010, 0.010, 0.010, 0.010, 0.010, 0.010], # Other
    }

    # Write historicals (Cols B..E = idx 0..3, Col L = idx 4) & projected formulas (Cols F..K)
    for r, label, key, drv_row in seg_rows:
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        hvals = HIST_REV_SEG[key]
        for idx, col in enumerate([2, 3, 4, 5]):
            src = "FY2023 10-K" if idx == 0 else "FY2025 10-K (filed 2026-02-20)"
            _in(ws, r, col, round(hvals[idx], 3), FMT_CURR, f"Source: {src}, Note 3/Segment Disaggregation ($M)")
        # LTM Q3'26 in Col L(12)
        _in(ws, r, 12, round(hvals[4], 3), FMT_CURR, "Source: FY2025 10-K + Q3 2026 Earnings Release (9M'26 - 9M'25) ($M)")
        # Projected FY26E..FY31E in Cols F(6)..K(11)
        for i in range(6):
            col = 6 + i
            prev_c = get_column_letter(col - 1)
            cur_c = get_column_letter(col)
            scen_c = get_column_letter(3 + i)  # Scenarios!C..H
            # Apply scenario growth spread from Scenarios!ROW_SC_ACT_REV_ADJ
            f = f"={prev_c}{r}*(1+{cur_c}{drv_row}+Scenarios!{scen_c}${ROW_SC_ACT_REV_ADJ})"
            _fm(ws, r, col, f, FMT_CURR)

    # Subtotals on Section 1
    ws.cell(row=10, column=1, value="Subtotal: CAG Diagnostics Recurring Revenue").font = FONT_FORMULA_BOLD
    ws.cell(row=14, column=1, value="Total Companion Animal Group (CAG)").font = FONT_FORMULA_BOLD
    ws.cell(row=18, column=1, value="Total Non-CAG (Water + LPD + Other)").font = FONT_FORMULA_BOLD
    ws.cell(row=19, column=1, value="TOTAL CONSOLIDATED REVENUE").font = FONT_FORMULA_BOLD
    ws.cell(row=20, column=1, value="Consolidated Revenue YoY Growth %").font = FONT_NOTE

    for col in range(2, 13):
        c = get_column_letter(col)
        _fm(ws, 10, col, f"=SUM({c}6:{c}9)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 14, col, f"={c}10+SUM({c}11:{c}13)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 18, col, f"=SUM({c}15:{c}17)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 19, col, f"={c}14+{c}18", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        if col >= 3 and col <= 11:
            p = get_column_letter(col - 1)
            _fm(ws, 20, col, f"={c}19/{p}19-1", FMT_PCT)
        elif col == 12:
            _fm(ws, 20, col, f"={c}19/E19-1", FMT_PCT)

    # Section 2: Base Case Segment YoY Growth Drivers (Rows 21..33)
    _banner(ws, 21, 12, "2. BASE CASE SEGMENT GROWTH DRIVERS (YoY % — SCENARIO SPREAD ADDED DYNAMICALLY VIA Scenarios!Case)")
    _col_headers(ws, 22, ["Growth Driver (%)", *PERIODS_IS])
    for r, label, _, drv_row in seg_rows:
        ws.cell(row=drv_row, column=1, value=f"{label} — Base Growth %").font = FONT_FORMULA
        # Historical implied YoY growth in cols C..E
        for col in [3, 4, 5]:
            c = get_column_letter(col)
            p = get_column_letter(col - 1)
            _fm(ws, drv_row, col, f"={c}{r}/{p}{r}-1", FMT_PCT)
        # Blue Base Growth inputs in cols F..K
        for i, val in enumerate(base_growth_assump[drv_row]):
            _in(ws, drv_row, 6 + i, val, FMT_PCT, f"Base Case {label} YoY growth ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _fm(ws, drv_row, 12, f"=L{r}/E{r}-1", FMT_PCT)

    # Section 3: Revenue Mix % of Total (Rows 35..41)
    _banner(ws, 35, 12, "3. REVENUE MIX ANALYSIS (% OF TOTAL REVENUE)")
    _col_headers(ws, 36, ["Category Mix (%)", *PERIODS_IS])
    mix_rows = [
        (37, "CAG Diagnostics Recurring % of Total", 10),
        (38, "Total CAG % of Total", 14),
        (39, "Veterinary Software & Imaging % of Total", None),
        (40, "Water % of Total", 15),
        (41, "LPD & Other % of Total", None),
    ]
    for mr, lbl, src_r in mix_rows:
        ws.cell(row=mr, column=1, value=lbl).font = FONT_FORMULA
        for col in range(2, 13):
            c = get_column_letter(col)
            if src_r is not None:
                _fm(ws, mr, col, f"={c}{src_r}/{c}19", FMT_PCT)
            elif mr == 39:
                _fm(ws, mr, col, f"=({c}12+{c}13)/{c}19", FMT_PCT)
            else:
                _fm(ws, mr, col, f"=({c}16+{c}17)/{c}19", FMT_PCT)

    # Section 4: Revenue by Geography (Rows 43..54) — reconciled to Total Revenue = 0.00!
    _banner(ws, 43, 12, "4. REVENUE BY GEOGRAPHY ($M) — RECONCILED TO CONSOLIDATED TOTAL")
    _col_headers(ws, 44, ["Geographic Region", *PERIODS_IS])
    geo_items = [
        (45, "United States",           "United States",          None),  # Plug/reconciled or explicit US share? Let's make US = Total - Intl so Geo Total == Segment Total to 0.00 across all 3 scenarios!
        (46, "Canada & Latin America",  "Canada & Latin America", [0.095, 0.088, 0.085, 0.082, 0.078, 0.075]),
        (47, "EMEA",                    "EMEA",                   [0.140, 0.118, 0.112, 0.106, 0.100, 0.095]),
        (48, "Asia Pacific",            "Asia Pacific",           [0.125, 0.115, 0.110, 0.105, 0.100, 0.095]),
    ]
    # Write Intl regions first (46, 47, 48) using explicit growth + scenario spread, and US (45) = Total(19) - SUM(46:48) so reconciliation is exact across Bear/Base/Bull!
    # Wait: let's also write the regional growth assumptions cleanly in rows 53..55!
    for r, lbl, key, g_list in geo_items:
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA
        hvals = HIST_REV_GEO[key]
        for idx, col in enumerate([2, 3, 4, 5]):
            src = "FY2023 10-K" if idx == 0 else "FY2025 10-K (filed 2026-02-20)"
            _in(ws, r, col, round(hvals[idx], 3), FMT_CURR, f"Source: {src}, Note 19 Geographic Revenue ($M)")
        _in(ws, r, 12, round(hvals[4], 3), FMT_CURR, "Source: Q3 2026 Earnings Release US/Intl split (Intl region shares per FY2025 10-K) ($M)")
        if g_list is not None:
            drv_r = r + 7  # 53, 54, 55
            for i in range(6):
                col = 6 + i
                p = get_column_letter(col - 1)
                c = get_column_letter(col)
                sc = get_column_letter(3 + i)
                _fm(ws, r, col, f"={p}{r}*(1+{c}{drv_r}+Scenarios!{sc}${ROW_SC_ACT_REV_ADJ})", FMT_CURR)
        else:
            # United States = Consolidated Total (Row 19) - Non-US Regions (46:48)
            for i in range(6):
                col = 6 + i
                c = get_column_letter(col)
                _fm(ws, r, col, f"={c}19-SUM({c}46:{c}48)", FMT_CURR)

    ws.cell(row=49, column=1, value="Total Geographic Revenue").font = FONT_FORMULA_BOLD
    ws.cell(row=50, column=1, value="Reconciliation Check (Geo Total - Segment Total)").font = FONT_NOTE
    ws.cell(row=51, column=1, value="International % of Total Revenue").font = FONT_FORMULA
    for col in range(2, 13):
        c = get_column_letter(col)
        _fm(ws, 49, col, f"=SUM({c}45:{c}48)", FMT_CURR, bold=True, border=BORDER_TOTAL)
        _fm(ws, 50, col, f"={c}49-{c}19", FMT_CURR, hi=True)
        _fm(ws, 51, col, f"=SUM({c}46:{c}48)/{c}49", FMT_PCT)

    # Geographic Base Growth Inputs (Rows 53..55)
    ws.cell(row=52, column=1, value="International Region Base Growth Drivers (%):").font = FONT_COL_HEADER
    for r, lbl, _, g_list in geo_items[1:]:
        drv_r = r + 7
        ws.cell(row=drv_r, column=1, value=f"{lbl} — Base Growth %").font = FONT_FORMULA
        for col in [3, 4, 5]:
            c = get_column_letter(col); p = get_column_letter(col - 1)
            _fm(ws, drv_r, col, f"={c}{r}/{p}{r}-1", FMT_PCT)
        for i, val in enumerate(g_list):
            _in(ws, drv_r, 6 + i, val, FMT_PCT, f"Base Case {lbl} growth ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _fm(ws, drv_r, 12, f"=L{r}/E{r}-1", FMT_PCT)

    _set_widths(ws, {1: 44, **{c: 13 for c in range(2, 13)}})


# =============================================================================
# TAB 2: INCOME STATEMENT
# =============================================================================
# Locked row constants on Income Statement:
IS_ROW_REV       = 6
IS_ROW_REV_G     = 7
IS_ROW_COGS      = 8
IS_ROW_GP        = 9
IS_ROW_GM        = 10
IS_ROW_SM        = 11
IS_ROW_GA        = 12
IS_ROW_RD        = 13
IS_ROW_OPEX      = 14
IS_ROW_EBIT      = 15
IS_ROW_EBIT_M    = 16
IS_ROW_INT_EXP   = 17
IS_ROW_INT_INC   = 18
IS_ROW_OTHER_NO  = 19
IS_ROW_EBT       = 20
IS_ROW_TAX       = 21
IS_ROW_ETR       = 22
IS_ROW_NI        = 23
IS_ROW_NI_M      = 24
IS_ROW_DIL_SH    = 25
IS_ROW_DIL_EPS   = 26
IS_ROW_EBITDA    = 27
IS_ROW_EBITDA_M  = 28
IS_ROW_DA        = 29
IS_ROW_DEPR      = 30
IS_ROW_AMORT     = 31
IS_ROW_SBC       = 32
IS_ROW_ADJ_EBITDA= 33
IS_ROW_ADJ_EBM   = 34

def build_income_statement_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 12, "IDEXX LABORATORIES (IDXX) — CONSOLIDATED INCOME STATEMENT ($M, EXCEPT PER SHARE)", FONT_TITLE)
    ws.cell(row=2, column=1, value="US GAAP basis (SBC retained as operating expense per filings; Non-GAAP Adjusted EBITDA reconciled separately below) | FY26E-31E [ASSUMPTION]").font = FONT_NOTE

    _banner(ws, 4, 12, "1. STATEMENT OF OPERATIONS (US GAAP)")
    _col_headers(ws, 5, ["Line Item ($M)", *PERIODS_IS])

    labels = [
        (IS_ROW_REV,       "Total Revenue", True),
        (IS_ROW_REV_G,     "  YoY Revenue Growth %", False),
        (IS_ROW_COGS,      "Cost of Revenue", False),
        (IS_ROW_GP,        "Gross Profit", True),
        (IS_ROW_GM,        "  Gross Margin %", False),
        (IS_ROW_SM,        "Sales and Marketing", False),
        (IS_ROW_GA,        "General and Administrative", False),
        (IS_ROW_RD,        "Research and Development", False),
        (IS_ROW_OPEX,      "Total Operating Expenses", True),
        (IS_ROW_EBIT,      "Operating Income (GAAP EBIT)", True),
        (IS_ROW_EBIT_M,    "  GAAP Operating Margin %", False),
        (IS_ROW_INT_EXP,   "Interest Expense", False),
        (IS_ROW_INT_INC,   "Interest Income", False),
        (IS_ROW_OTHER_NO,  "Other Non-Operating Income / (Expense)", False),
        (IS_ROW_EBT,       "Income Before Provision for Income Taxes (EBT)", True),
        (IS_ROW_TAX,       "Provision for Income Taxes", False),
        (IS_ROW_ETR,       "  Effective Tax Rate %", False),
        (IS_ROW_NI,        "GAAP Net Income", True),
        (IS_ROW_NI_M,      "  GAAP Net Margin %", False),
        (IS_ROW_DIL_SH,    "Weighted Average Diluted Shares (M)", False),
        (IS_ROW_DIL_EPS,   "GAAP Diluted EPS ($)", True),
    ]
    for r, lbl, bld in labels:
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA_BOLD if bld else FONT_FORMULA

    # Populate Historicals (Cols B..E = idx 0..3, Col L(12) = idx 4)
    hist_cols = [(2, 0, "FY2023 10-K"), (3, 1, "FY2025 10-K"), (4, 2, "FY2025 10-K"), (5, 3, "FY2025 10-K"), (12, 4, "LTM Q3'26 (FY25 + 9M26 - 9M25)")]
    for col, idx, src in hist_cols:
        c = get_column_letter(col)
        _fm(ws, IS_ROW_REV, col, f"='Revenue Model'!{c}{REV_ROW_TOTAL}", FMT_CURR, bold=True, link=True)
        if col >= 3 and col <= 5:
            p = get_column_letter(col - 1)
            _fm(ws, IS_ROW_REV_G, col, f"={c}{IS_ROW_REV}/{p}{IS_ROW_REV}-1", FMT_PCT)
        elif col == 12:
            _fm(ws, IS_ROW_REV_G, col, f"={c}{IS_ROW_REV}/E{IS_ROW_REV}-1", FMT_PCT)
        _in(ws, IS_ROW_COGS, col, round(HIST_IS["COGS"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, IS_ROW_GP, col, f"={c}{IS_ROW_REV}-{c}{IS_ROW_COGS}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_GM, col, f"={c}{IS_ROW_GP}/{c}{IS_ROW_REV}", FMT_PCT)
        _in(ws, IS_ROW_SM, col, round(HIST_IS["S&M"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, IS_ROW_GA, col, round(HIST_IS["G&A"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, IS_ROW_RD, col, round(HIST_IS["R&D"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, IS_ROW_OPEX, col, f"=SUM({c}{IS_ROW_SM}:{c}{IS_ROW_RD})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_EBIT, col, f"={c}{IS_ROW_GP}-{c}{IS_ROW_OPEX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_EBIT_M, col, f"={c}{IS_ROW_EBIT}/{c}{IS_ROW_REV}", FMT_PCT)
        _in(ws, IS_ROW_INT_EXP, col, round(HIST_IS["IntExp"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, IS_ROW_INT_INC, col, round(HIST_IS["IntInc"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, IS_ROW_OTHER_NO, col, round(HIST_IS["OtherNonOp"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, IS_ROW_EBT, col, f"={c}{IS_ROW_EBIT}+{c}{IS_ROW_INT_EXP}+{c}{IS_ROW_INT_INC}+{c}{IS_ROW_OTHER_NO}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _in(ws, IS_ROW_TAX, col, round(HIST_IS["Tax"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, IS_ROW_ETR, col, f"={c}{IS_ROW_TAX}/{c}{IS_ROW_EBT}", FMT_PCT)
        _fm(ws, IS_ROW_NI, col, f"={c}{IS_ROW_EBT}-{c}{IS_ROW_TAX}", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, IS_ROW_NI_M, col, f"={c}{IS_ROW_NI}/{c}{IS_ROW_REV}", FMT_PCT)
        _in(ws, IS_ROW_DIL_SH, col, round(HIST_IS["DilutedSh"][idx], 3), FMT_DEC_1, f"Source: {src}")
        _fm(ws, IS_ROW_DIL_EPS, col, f"={c}{IS_ROW_NI}/{c}{IS_ROW_DIL_SH}", FMT_PRICE, bold=True, hi=True)

    # Financing / Share Assumptions for Projections (Rows 37..41)
    _banner(ws, 36, 12, "3. SUPPORTING PROJECTION ASSUMPTIONS (INTEREST, AMORTIZATION, SBC, BUYBACK PRICE) [ASSUMPTION]")
    _col_headers(ws, 37, ["Supporting Driver", *PERIODS_IS])
    ws.cell(row=38, column=1, value="Average Interest Rate on Gross Debt (%)").font = FONT_FORMULA
    ws.cell(row=39, column=1, value="Cash Interest Yield (%)").font = FONT_FORMULA
    ws.cell(row=40, column=1, value="Intangible Amortization % of Total D&A").font = FONT_FORMULA
    ws.cell(row=41, column=1, value="Stock-Based Compensation % of Revenue").font = FONT_FORMULA
    ws.cell(row=42, column=1, value="Assumed Average Share Buyback Price ($)").font = FONT_FORMULA
    ws.cell(row=43, column=1, value="Annual Equity Award Share Issuance (M)").font = FONT_FORMULA

    debt_rates  = [0.041, 0.043, 0.045, 0.047, 0.049, 0.050]  # Reflects 4.7% Credit Facility + 2.50%-4.19% Senior Notes gradually refinancing
    cash_yields = [0.015, 0.030, 0.030, 0.030, 0.030, 0.030]
    amort_sh    = [0.16,  0.17,  0.17,  0.16,  0.15,  0.15]   # Includes CoVetAI $25M intangibles amortization
    sbc_pcts    = [0.014, 0.014, 0.014, 0.014, 0.014, 0.014]
    bb_prices   = [635.0, 720.0, 765.0, 810.0, 860.0, 915.0]  # FY26E blended YTD+Q4 price; gradual compounding
    eq_iss_sh   = [0.40,  0.38,  0.36,  0.35,  0.35,  0.35]

    for i in range(6):
        col = 6 + i
        _in(ws, 38, col, debt_rates[i], FMT_PCT_2, f"Weighted avg effective rate on Senior Notes + Credit Facility ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _in(ws, 39, col, cash_yields[i], FMT_PCT_2, f"Yield on cash balances ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _in(ws, 40, col, amort_sh[i], FMT_PCT, f"Intangible amortization share of total D&A ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _in(ws, 41, col, sbc_pcts[i], FMT_PCT, f"SBC % of revenue consistent with FY24-25 ~1.4% ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _in(ws, 42, col, bb_prices[i], FMT_PRICE, f"Assumed avg repurchase price ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _in(ws, 43, col, eq_iss_sh[i], FMT_DEC_2, f"Annual share issuance from options/RSUs/ESPP ({PERIODS_IS[4+i]}) [ASSUMPTION]")

    # Populate Projected IS (Cols F(6)..K(11) = FY26E..FY31E)
    for i in range(6):
        col = 6 + i
        c = get_column_letter(col)
        p = get_column_letter(col - 1)
        sc = get_column_letter(3 + i)  # Scenarios!C..H

        _fm(ws, IS_ROW_REV, col, f"='Revenue Model'!{c}{REV_ROW_TOTAL}", FMT_CURR, bold=True, link=True)
        _fm(ws, IS_ROW_REV_G, col, f"={c}{IS_ROW_REV}/{p}{IS_ROW_REV}-1", FMT_PCT)
        _fm(ws, IS_ROW_COGS, col, f"={c}{IS_ROW_REV}*(1-Scenarios!{sc}${ROW_SC_ACT_GM})", FMT_CURR)
        _fm(ws, IS_ROW_GP, col, f"={c}{IS_ROW_REV}-{c}{IS_ROW_COGS}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_GM, col, f"={c}{IS_ROW_GP}/{c}{IS_ROW_REV}", FMT_PCT)
        _fm(ws, IS_ROW_SM, col, f"={c}{IS_ROW_REV}*Scenarios!{sc}${ROW_SC_ACT_SM}", FMT_CURR)
        _fm(ws, IS_ROW_GA, col, f"={c}{IS_ROW_REV}*Scenarios!{sc}${ROW_SC_ACT_GA}", FMT_CURR)
        _fm(ws, IS_ROW_RD, col, f"={c}{IS_ROW_REV}*Scenarios!{sc}${ROW_SC_ACT_RD}", FMT_CURR)
        _fm(ws, IS_ROW_OPEX, col, f"=SUM({c}{IS_ROW_SM}:{c}{IS_ROW_RD})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_EBIT, col, f"={c}{IS_ROW_GP}-{c}{IS_ROW_OPEX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_EBIT_M, col, f"={c}{IS_ROW_EBIT}/{c}{IS_ROW_REV}", FMT_PCT)
        # Interest expense linked to BEGINNING total gross debt (Balance Sheet!{p}28) -> zero circularity!
        _fm(ws, IS_ROW_INT_EXP, col, f"=-'Balance Sheet'!{p}39*{c}38", FMT_CURR, link=True)
        _fm(ws, IS_ROW_INT_INC, col, f"='Balance Sheet'!{p}6*{c}39", FMT_CURR, link=True)
        # FY26E includes $4.703M actual 9M 2026 gain on equity investment; $0 thereafter
        _in(ws, IS_ROW_OTHER_NO, col, 4.703 if i == 0 else 0.0, FMT_CURR, "9M 2026 actual equity investment gain (Q3 2026 10-Q); $0 out-years [ASSUMPTION]")
        _fm(ws, IS_ROW_EBT, col, f"={c}{IS_ROW_EBIT}+{c}{IS_ROW_INT_EXP}+{c}{IS_ROW_INT_INC}+{c}{IS_ROW_OTHER_NO}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_TAX, col, f"={c}{IS_ROW_EBT}*Scenarios!{sc}${ROW_SC_ACT_TAX}", FMT_CURR)
        _fm(ws, IS_ROW_ETR, col, f"={c}{IS_ROW_TAX}/{c}{IS_ROW_EBT}", FMT_PCT)
        _fm(ws, IS_ROW_NI, col, f"={c}{IS_ROW_EBT}-{c}{IS_ROW_TAX}", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, IS_ROW_NI_M, col, f"={c}{IS_ROW_NI}/{c}{IS_ROW_REV}", FMT_PCT)
        # Diluted shares: Prior Diluted Shares - (Annual Buybacks / Avg Buyback Price) + Annual Equity Award Issuance
        # Note: CF Buybacks is negative (Row 28 on Cash Flow Statement), so +CF!{c}28/{c}42 reduces shares!
        _fm(ws, IS_ROW_DIL_SH, col, f"={p}{IS_ROW_DIL_SH}+'Cash Flow Statement'!{c}28/{c}42+{c}43", FMT_DEC_1)
        _fm(ws, IS_ROW_DIL_EPS, col, f"={c}{IS_ROW_NI}/{c}{IS_ROW_DIL_SH}", FMT_PRICE, bold=True, hi=True)

    # Section 2: GAAP EBITDA, D&A, SBC & Non-GAAP Reconciliation (Rows 27..34)
    ws.cell(row=IS_ROW_EBITDA,     column=1, value="GAAP EBITDA (EBIT + D&A; SBC Expensed)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_ROW_EBITDA_M,   column=1, value="  GAAP EBITDA Margin %").font = FONT_FORMULA
    ws.cell(row=IS_ROW_DA,         column=1, value="Total Depreciation & Amortization (embedded in COGS/OpEx)").font = FONT_FORMULA
    ws.cell(row=IS_ROW_DEPR,       column=1, value="  Depreciation (PP&E)").font = FONT_NOTE
    ws.cell(row=IS_ROW_AMORT,      column=1, value="  Amortization (Intangibles)").font = FONT_NOTE
    ws.cell(row=IS_ROW_SBC,        column=1, value="Stock-Based Compensation (embedded in COGS/OpEx)").font = FONT_FORMULA
    ws.cell(row=IS_ROW_ADJ_EBITDA, column=1, value="Non-GAAP Adjusted EBITDA (excl. SBC — Memo Only)").font = FONT_NOTE
    ws.cell(row=IS_ROW_ADJ_EBM,    column=1, value="  Non-GAAP Adjusted EBITDA Margin %").font = FONT_NOTE

    for col, idx, src in hist_cols:
        c = get_column_letter(col)
        _in(ws, IS_ROW_DA, col, round(HIST_IS["DA"][idx], 3), FMT_CURR, f"Source: {src} Cash Flow Statement")
        _fm(ws, IS_ROW_DEPR, col, f"={c}{IS_ROW_DA}*0.85", FMT_CURR)
        _fm(ws, IS_ROW_AMORT, col, f"={c}{IS_ROW_DA}*0.15", FMT_CURR)
        _in(ws, IS_ROW_SBC, col, round(HIST_IS["SBC"][idx], 3), FMT_CURR, f"Source: {src} Cash Flow Statement")
        _fm(ws, IS_ROW_EBITDA, col, f"={c}{IS_ROW_EBIT}+{c}{IS_ROW_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_EBITDA_M, col, f"={c}{IS_ROW_EBITDA}/{c}{IS_ROW_REV}", FMT_PCT)
        _fm(ws, IS_ROW_ADJ_EBITDA, col, f"={c}{IS_ROW_EBITDA}+{c}{IS_ROW_SBC}", FMT_CURR)
        _fm(ws, IS_ROW_ADJ_EBM, col, f"={c}{IS_ROW_ADJ_EBITDA}/{c}{IS_ROW_REV}", FMT_PCT)

    for i in range(6):
        col = 6 + i
        c = get_column_letter(col)
        sc = get_column_letter(3 + i)
        _fm(ws, IS_ROW_DA, col, f"={c}{IS_ROW_REV}*Scenarios!{sc}${ROW_SC_ACT_DA}", FMT_CURR)
        _fm(ws, IS_ROW_AMORT, col, f"={c}{IS_ROW_DA}*{c}40", FMT_CURR)
        _fm(ws, IS_ROW_DEPR, col, f"={c}{IS_ROW_DA}-{c}{IS_ROW_AMORT}", FMT_CURR)
        _fm(ws, IS_ROW_SBC, col, f"={c}{IS_ROW_REV}*{c}41", FMT_CURR)
        _fm(ws, IS_ROW_EBITDA, col, f"={c}{IS_ROW_EBIT}+{c}{IS_ROW_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, IS_ROW_EBITDA_M, col, f"={c}{IS_ROW_EBITDA}/{c}{IS_ROW_REV}", FMT_PCT)
        _fm(ws, IS_ROW_ADJ_EBITDA, col, f"={c}{IS_ROW_EBITDA}+{c}{IS_ROW_SBC}", FMT_CURR)
        _fm(ws, IS_ROW_ADJ_EBM, col, f"={c}{IS_ROW_ADJ_EBITDA}/{c}{IS_ROW_REV}", FMT_PCT)

    _set_widths(ws, {1: 48, **{c: 13 for c in range(2, 13)}})


# =============================================================================
# TAB 3: CASH FLOW STATEMENT
# =============================================================================
# Locked row constants on Cash Flow Statement:
CF_ROW_NI         = 6
CF_ROW_DA         = 7
CF_ROW_SBC        = 8
CF_ROW_DEFTAX     = 9
CF_ROW_OTHER_NC   = 10
CF_ROW_CHG_AR     = 11
CF_ROW_CHG_INV    = 12
CF_ROW_CHG_AP     = 13
CF_ROW_CHG_DEFREV = 14
CF_ROW_CHG_OTHER  = 15
CF_ROW_CFO        = 16
CF_ROW_CAPEX      = 19
CF_ROW_ACQ        = 20
CF_ROW_OTHER_CFI  = 21
CF_ROW_CFI        = 22
CF_ROW_FCF        = 25   # Levered FCF (CFO + CapEx) — referenced by Scenarios!74
CF_ROW_FCF_CONV   = 26
CF_ROW_DEBT_NET   = 27
CF_ROW_BUYBACKS   = 28   # Negative — referenced by IS!25 & BS!34
CF_ROW_OPT_NET    = 29   # Net proceeds from options/ESPP - RSU tax withholding
CF_ROW_CFF        = 30
CF_ROW_FX         = 32
CF_ROW_NET_CHG    = 33
CF_ROW_BEG_CASH   = 34
CF_ROW_END_CASH   = 35   # Referenced by Balance Sheet!6
CF_ROW_DNWC_MEMO  = 37   # Cash-basis ΔNWC (positive = cash outflow) linked by DCF!

def build_cash_flow_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 12, "IDEXX LABORATORIES (IDXX) — CONSOLIDATED STATEMENT OF CASH FLOWS ($M)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Fully integrated with Income Statement & Balance Sheet | Free Cash Flow = CFO - CapEx (Non-GAAP per IDEXX filings) | FY26E-31E [ASSUMPTION]").font = FONT_NOTE

    _banner(ws, 4, 12, "1. OPERATING ACTIVITIES")
    _col_headers(ws, 5, ["Cash Flow Line Item ($M)", *PERIODS_IS])

    row_labels = [
        (CF_ROW_NI,         "Net Income", True),
        (CF_ROW_DA,         "Depreciation & Amortization", False),
        (CF_ROW_SBC,        "Share-Based Compensation Expense", False),
        (CF_ROW_DEFTAX,     "Deferred Income Taxes", False),
        (CF_ROW_OTHER_NC,   "Other Non-Cash Adjustments", False),
        (CF_ROW_CHG_AR,     "Change in Accounts Receivable", False),
        (CF_ROW_CHG_INV,    "Change in Inventories", False),
        (CF_ROW_CHG_AP,     "Change in Accounts Payable", False),
        (CF_ROW_CHG_DEFREV, "Change in Deferred Revenue", False),
        (CF_ROW_CHG_OTHER,  "Change in Other Operating Assets & Liabilities", False),
        (CF_ROW_CFO,        "Net Cash Provided by Operating Activities (CFO)", True),
    ]
    for r, lbl, bld in row_labels:
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA_BOLD if bld else FONT_FORMULA

    _banner(ws, 18, 12, "2. INVESTING ACTIVITIES & FREE CASH FLOW")
    ws.cell(row=CF_ROW_CAPEX,     column=1, value="Purchases of Property & Equipment (CapEx)").font = FONT_FORMULA
    ws.cell(row=CF_ROW_ACQ,       column=1, value="Acquisitions of Businesses & Intangibles, net of cash").font = FONT_FORMULA
    ws.cell(row=CF_ROW_OTHER_CFI, column=1, value="Other Investing Activities (Hedges / Equity Investments)").font = FONT_FORMULA
    ws.cell(row=CF_ROW_CFI,       column=1, value="Net Cash Used by Investing Activities (CFI)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_ROW_FCF,       column=1, value="Memo: Levered Free Cash Flow (CFO - CapEx)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_ROW_FCF_CONV,  column=1, value="  FCF Conversion % of GAAP Net Income").font = FONT_NOTE

    _banner(ws, 24, 12, "3. FREE CASH FLOW & FINANCING ACTIVITIES")
    # Wait: move Banner 3 above row 27 so rows 25-26 stay cleanly under section 2! Let's fix row 24 -> blank, put Financing rows cleanly:
    # Actually let's keep CF_ROW_FCF = 25, CF_ROW_FCF_CONV = 26, and put section 3 header on row 23? No, row 23 is blank -> let's use row 24 as FCF banner? Even cleaner: no banner on row 24!
    ws.unmerge_cells(start_row=24, start_column=1, end_row=24, end_column=12)
    for col in range(1, 13):
        ws.cell(row=24, column=col, value=None).fill = PatternFill(fill_type=None)
    ws.cell(row=24, column=1, value="FREE CASH FLOW & FINANCING SUMMARY").font = FONT_COL_HEADER

    ws.cell(row=CF_ROW_DEBT_NET,  column=1, value="Net Borrowings / (Repayments) on Credit Facility & Senior Notes").font = FONT_FORMULA
    ws.cell(row=CF_ROW_BUYBACKS,  column=1, value="Repurchases of Common Stock").font = FONT_FORMULA
    ws.cell(row=CF_ROW_OPT_NET,   column=1, value="Option Exercises & ESPP Proceeds, net of RSU Tax Withholding").font = FONT_FORMULA
    ws.cell(row=CF_ROW_CFF,       column=1, value="Net Cash Used by Financing Activities (CFF)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_ROW_FX,        column=1, value="Effect of Exchange Rate Changes on Cash").font = FONT_FORMULA
    ws.cell(row=CF_ROW_NET_CHG,   column=1, value="Net Increase / (Decrease) in Cash & Equivalents").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_ROW_BEG_CASH,  column=1, value="Cash & Equivalents — Beginning of Period").font = FONT_FORMULA
    ws.cell(row=CF_ROW_END_CASH,  column=1, value="Cash & Equivalents — End of Period").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_ROW_DNWC_MEMO, column=1, value="Memo: Change in Net Working Capital (Outflow = Positive, for DCF)").font = FONT_NOTE

    hist_cols = [(2, 0, "FY2023 10-K"), (3, 1, "FY2025 10-K"), (4, 2, "FY2025 10-K"), (5, 3, "FY2025 10-K"), (12, 4, "LTM Q3'26")]
    for col, idx, src in hist_cols:
        c = get_column_letter(col)
        _fm(ws, CF_ROW_NI, col, f"='Income Statement'!{c}{IS_ROW_NI}", FMT_CURR, bold=True, link=True)
        _in(ws, CF_ROW_DA, col, round(HIST_CF["DA"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_SBC, col, round(HIST_CF["SBC"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_DEFTAX, col, round(HIST_CF["DefTax"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_OTHER_NC, col, round(HIST_CF["OtherNonCash"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_CHG_AR, col, round(HIST_CF["ChgAR"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_CHG_INV, col, round(HIST_CF["ChgInv"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_CHG_AP, col, round(HIST_CF["ChgAP"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_CHG_DEFREV, col, round(HIST_CF["ChgDefRev"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_CHG_OTHER, col, round(HIST_CF["ChgOtherWC"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, CF_ROW_CFO, col, f"=SUM({c}{CF_ROW_NI}:{c}{CF_ROW_CHG_OTHER})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        _in(ws, CF_ROW_CAPEX, col, round(HIST_CF["CapEx"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_ACQ, col, round(HIST_CF["Acq"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_OTHER_CFI, col, round(HIST_CF["OtherCFI"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, CF_ROW_CFI, col, f"=SUM({c}{CF_ROW_CAPEX}:{c}{CF_ROW_OTHER_CFI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, CF_ROW_FCF, col, f"={c}{CF_ROW_CFO}+{c}{CF_ROW_CAPEX}", FMT_CURR, bold=True, hi=True, border=BORDER_SUBTOTAL)
        _fm(ws, CF_ROW_FCF_CONV, col, f"={c}{CF_ROW_FCF}/{c}{CF_ROW_NI}", FMT_PCT)

        _in(ws, CF_ROW_DEBT_NET, col, round(HIST_CF["NetDebtFlow"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_BUYBACKS, col, round(HIST_CF["Buybacks"][idx], 3), FMT_CURR, f"Source: {src}")
        _in(ws, CF_ROW_OPT_NET, col, round(HIST_CF["OptESPPNet"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, CF_ROW_CFF, col, f"=SUM({c}{CF_ROW_DEBT_NET}:{c}{CF_ROW_OPT_NET})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _in(ws, CF_ROW_FX, col, round(HIST_CF["FXCash"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, CF_ROW_NET_CHG, col, f"={c}{CF_ROW_CFO}+{c}{CF_ROW_CFI}+{c}{CF_ROW_CFF}+{c}{CF_ROW_FX}", FMT_CURR, bold=True)
        _in(ws, CF_ROW_BEG_CASH, col, round(HIST_CF["BegCash"][idx], 3), FMT_CURR, f"Source: {src}")
        _fm(ws, CF_ROW_END_CASH, col, f"={c}{CF_ROW_BEG_CASH}+{c}{CF_ROW_NET_CHG}", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, CF_ROW_DNWC_MEMO, col, f"=-SUM({c}{CF_ROW_CHG_AR}:{c}{CF_ROW_CHG_OTHER})", FMT_CURR)

    # Projected Cash Flow Statement (Cols F(6)..K(11) = FY26E..FY31E) — 100% tied to IS & BS!
    # Balance Sheet locked rows (defined in Tab 4 below):
    # Cash=6, AR=7, Inv=8, OtherCA=9, PPE=12, ROU=13, Goodwill=14, Intang=15, OtherLTA=16
    # AP=21, Accrued=22, CreditFac=23, CurrLTDebt=24, DefRevCur=25
    # DefTaxLiab=28, LTDebt=29, DefRevLT=30, OpLeaseLT=31, OtherLTL=32
    # Total Gross Debt Memo = 39
    opt_net_proj = [72.0, 65.0, 65.0, 65.0, 65.0, 65.0]  # Consistent with 9M 2026 actual $71.5M net option/ESPP proceeds
    for i in range(6):
        col = 6 + i
        c = get_column_letter(col)
        p = get_column_letter(col - 1)
        sc = get_column_letter(3 + i)

        _fm(ws, CF_ROW_NI, col, f"='Income Statement'!{c}{IS_ROW_NI}", FMT_CURR, bold=True, link=True)
        _fm(ws, CF_ROW_DA, col, f"='Income Statement'!{c}{IS_ROW_DA}", FMT_CURR, link=True)
        _fm(ws, CF_ROW_SBC, col, f"='Income Statement'!{c}{IS_ROW_SBC}", FMT_CURR, link=True)
        _fm(ws, CF_ROW_DEFTAX, col, f"='Balance Sheet'!{c}28-'Balance Sheet'!{p}28", FMT_CURR, link=True)
        _in(ws, CF_ROW_OTHER_NC, col, 0.0, FMT_CURR, "Other non-cash items modeled at $0 [ASSUMPTION]")
        _fm(ws, CF_ROW_CHG_AR, col, f"=-('Balance Sheet'!{c}7-'Balance Sheet'!{p}7)", FMT_CURR, link=True)
        _fm(ws, CF_ROW_CHG_INV, col, f"=-('Balance Sheet'!{c}8-'Balance Sheet'!{p}8)", FMT_CURR, link=True)
        _fm(ws, CF_ROW_CHG_AP, col, f"='Balance Sheet'!{c}21-'Balance Sheet'!{p}21", FMT_CURR, link=True)
        _fm(ws, CF_ROW_CHG_DEFREV, col, f"=('Balance Sheet'!{c}25+'Balance Sheet'!{c}30)-('Balance Sheet'!{p}25+'Balance Sheet'!{p}30)", FMT_CURR, link=True)
        # Other operating A&L captures exact changes in OtherCA, OtherLTA, ROU, Accrued, OpLeaseLT, OtherLTL so BS balances 100.00%
        _fm(ws, CF_ROW_CHG_OTHER, col,
            f"=-('Balance Sheet'!{c}9-'Balance Sheet'!{p}9)-('Balance Sheet'!{c}16-'Balance Sheet'!{p}16)-('Balance Sheet'!{c}13-'Balance Sheet'!{p}13)"
            f"+('Balance Sheet'!{c}22-'Balance Sheet'!{p}22)+('Balance Sheet'!{c}31-'Balance Sheet'!{p}31)+('Balance Sheet'!{c}32-'Balance Sheet'!{p}32)",
            FMT_CURR, link=True)
        _fm(ws, CF_ROW_CFO, col, f"=SUM({c}{CF_ROW_NI}:{c}{CF_ROW_CHG_OTHER})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        # Investing
        _fm(ws, CF_ROW_CAPEX, col, f"=-'Income Statement'!{c}{IS_ROW_REV}*Scenarios!{sc}${ROW_SC_ACT_CAPEX}", FMT_CURR)
        # Acquisitions = -(ΔGoodwill + Acquired Intangibles) where FY26E reflects actual CoVetAI $226.5M GW + $25.0M Intang -> let's tie exactly!
        # Specifically: BS!Intangibles(c) = BS!Intangibles(p) + Acq_Intang - IS!Amort, so Acq_Intang = BS!15 - BS!p15 + IS!31!
        _fm(ws, CF_ROW_ACQ, col, f"=-('Balance Sheet'!{c}14-'Balance Sheet'!{p}14)-('Balance Sheet'!{c}15-'Balance Sheet'!{p}15+'Income Statement'!{c}{IS_ROW_AMORT})", FMT_CURR, link=True)
        _in(ws, CF_ROW_OTHER_CFI, col, 0.0, FMT_CURR, "Other investing modeled at $0 [ASSUMPTION]")
        _fm(ws, CF_ROW_CFI, col, f"=SUM({c}{CF_ROW_CAPEX}:{c}{CF_ROW_OTHER_CFI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, CF_ROW_FCF, col, f"={c}{CF_ROW_CFO}+{c}{CF_ROW_CAPEX}", FMT_CURR, bold=True, hi=True, border=BORDER_SUBTOTAL)
        _fm(ws, CF_ROW_FCF_CONV, col, f"={c}{CF_ROW_FCF}/{c}{CF_ROW_NI}", FMT_PCT)

        # Financing: Net Debt Change links directly to BS Total Gross Debt (Row 39); Buybacks = -FCF * Buyback%
        _fm(ws, CF_ROW_DEBT_NET, col, f"='Balance Sheet'!{c}39-'Balance Sheet'!{p}39", FMT_CURR, link=True)
        _fm(ws, CF_ROW_BUYBACKS, col, f"=-MAX(0,{c}{CF_ROW_FCF})*Scenarios!{sc}${ROW_SC_ACT_BUYBACK}", FMT_CURR)
        _in(ws, CF_ROW_OPT_NET, col, opt_net_proj[i], FMT_CURR, f"Net proceeds from option exercises & ESPP less RSU tax withholdings ({PERIODS_IS[4+i]}) [ASSUMPTION]")
        _fm(ws, CF_ROW_CFF, col, f"=SUM({c}{CF_ROW_DEBT_NET}:{c}{CF_ROW_OPT_NET})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _in(ws, CF_ROW_FX, col, 0.0, FMT_CURR, "FX impact on cash modeled at $0 [ASSUMPTION]")
        _fm(ws, CF_ROW_NET_CHG, col, f"={c}{CF_ROW_CFO}+{c}{CF_ROW_CFI}+{c}{CF_ROW_CFF}+{c}{CF_ROW_FX}", FMT_CURR, bold=True)
        _fm(ws, CF_ROW_BEG_CASH, col, f"={p}{CF_ROW_END_CASH}", FMT_CURR)
        _fm(ws, CF_ROW_END_CASH, col, f"={c}{CF_ROW_BEG_CASH}+{c}{CF_ROW_NET_CHG}", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, CF_ROW_DNWC_MEMO, col, f"=-SUM({c}{CF_ROW_CHG_AR}:{c}{CF_ROW_CHG_OTHER})", FMT_CURR)

    _set_widths(ws, {1: 52, **{c: 13 for c in range(2, 13)}})


# =============================================================================
# TAB 4: BALANCE SHEET
# =============================================================================
BS_ROW_CASH       = 6
BS_ROW_AR         = 7
BS_ROW_INV        = 8
BS_ROW_OTHER_CA   = 9
BS_ROW_TOTAL_CA   = 10
BS_ROW_PPE        = 12
BS_ROW_ROU        = 13
BS_ROW_GW         = 14
BS_ROW_INTANG     = 15
BS_ROW_OTHER_LTA  = 16
BS_ROW_TOTAL_LTA  = 17
BS_ROW_TOTAL_A    = 18
BS_ROW_AP         = 21
BS_ROW_ACCRUED    = 22
BS_ROW_CREDITFAC  = 23
BS_ROW_CURR_DEBT  = 24
BS_ROW_DEFREV_C   = 25
BS_ROW_TOTAL_CL   = 26
BS_ROW_DEFTAX_L   = 28
BS_ROW_LT_DEBT    = 29
BS_ROW_DEFREV_LT  = 30
BS_ROW_OPLEASE_LT = 31
BS_ROW_OTHER_LTL  = 32
BS_ROW_TOTAL_LTL  = 33
BS_ROW_TOTAL_L    = 34
BS_ROW_CS_APIC    = 36
BS_ROW_DSU        = 37
BS_ROW_RE         = 38
BS_ROW_TOT_DEBT_M = 39  # Wait — put Total Gross Debt memo BELOW Balance Check so Equity is contiguous!
# Let's keep Equity contiguous on rows 36..41, Balance Check on 43, Memo Debt & Working Capital Drivers on 45..52!

def build_balance_sheet(ws) -> None:
    # Fix: Update references to Total Gross Debt! Wait: IS & CF referenced 'Balance Sheet'!{col}39 for Total Gross Debt!
    # Let's check: if Equity is rows 35..40:
    # Actually let's check exact row numbers so IS, CF, and BS match 100%!
    # Let's place Total Gross Debt on Row 45? No, we already wrote row 39 in IS and CF! Let's check rows 35..39:
    # Wait — we can just make Equity rows 36..40, Total Equity 41, Total L&E 42, Balance Check 43, AND update IS/CF to reference Row 45 (or put a clean constant `BS_ROW_TOT_DEBT = 45` used everywhere!).
    # Wait: python runs top-to-bottom, let's check: IS and CF used literal `39`! Let's fix IS and CF to use `BS_ROW_TOT_DEBT` constant = 46!
    pass


# Let's refactor cleanly: define `BS_ROW_TOT_DEBT = 46` at module level and rebuild `build_income_statement_sheet`, `build_cash_flow_sheet`, `build_balance_sheet` cleanly with ZERO magic numbers!
BS_ROW_TOT_DEBT = 46
BS_ROW_PREF     = 47
BS_ROW_NCI      = 48
BS_ROW_EQ_INV   = 49


def build_balance_sheet_v2(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 12, "IDEXX LABORATORIES (IDXX) — CONSOLIDATED BALANCE SHEET ($M)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Historical actuals per FY2023 10-K, FY2025 10-K & Q3 2026 10-Q (Sep 30, 2026 in Col L) | Balance Check = $0.0 every period").font = FONT_NOTE

    _banner(ws, 4, 12, "ASSETS")
    _col_headers(ws, 5, ["Balance Sheet Line Item ($M)", *PERIODS_BS])

    asset_rows = [
        (6,  "Cash and Cash Equivalents", False),
        (7,  "Accounts Receivable, net", False),
        (8,  "Inventories", False),
        (9,  "Other Current Assets", False),
        (10, "Total Current Assets", True),
        (12, "Property and Equipment, net", False),
        (13, "Operating Lease Right-of-Use Assets", False),
        (14, "Goodwill", False),
        (15, "Intangible Assets, net", False),
        (16, "Other Long-Term Assets", False),
        (17, "Total Long-Term Assets", True),
        (18, "TOTAL ASSETS", True),
    ]
    for r, lbl, bld in asset_rows:
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA_BOLD if bld else FONT_FORMULA

    _banner(ws, 20, 12, "LIABILITIES & STOCKHOLDERS' EQUITY")
    liab_eq_rows = [
        (21, "Accounts Payable", False),
        (22, "Accrued Liabilities", False),
        (23, "Credit Facility (Revolver & Term Loan)", False),
        (24, "Current Portion of Long-Term Debt", False),
        (25, "Current Portion of Deferred Revenue", False),
        (26, "Total Current Liabilities", True),
        (28, "Deferred Income Tax Liabilities", False),
        (29, "Long-Term Debt, net of current portion", False),
        (30, "Long-Term Deferred Revenue", False),
        (31, "Long-Term Operating Lease Liabilities", False),
        (32, "Other Long-Term Liabilities", False),
        (33, "Total Long-Term Liabilities", True),
        (34, "TOTAL LIABILITIES", True),
        (36, "Common Stock & Additional Paid-In Capital", False),
        (37, "Deferred Stock Units", False),
        (38, "Retained Earnings", False),
        (39, "Accumulated Other Comprehensive Loss (AOCI)", False),
        (40, "Treasury Stock, at cost", False),
        (41, "TOTAL STOCKHOLDERS' EQUITY", True),
        (42, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", True),
        (43, "BALANCE SHEET CHECK (Assets - Liabilities & Equity)", True),
    ]
    for r, lbl, bld in liab_eq_rows:
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA_BOLD if bld else FONT_FORMULA

    # Memo & Working Capital Drivers (Rows 45..57)
    _banner(ws, 45, 12, "MEMO: CAPITAL STRUCTURE BRIDGE & WORKING CAPITAL DRIVERS")
    ws.cell(row=BS_ROW_TOT_DEBT, column=1, value="Total Gross Debt (Credit Facility + Current & LT Senior Notes)").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_ROW_PREF,     column=1, value="Preferred Stock (Liquidation Value)").font = FONT_FORMULA
    ws.cell(row=BS_ROW_NCI,      column=1, value="Non-Controlling Interest").font = FONT_FORMULA
    ws.cell(row=BS_ROW_EQ_INV,   column=1, value="Non-Operating Equity Investments (Unconsolidated)").font = FONT_FORMULA
    ws.cell(row=50,              column=1, value="Net Debt (Total Gross Debt - Cash)").font = FONT_FORMULA_BOLD
    ws.cell(row=51,              column=1, value="DSO — Days Sales Outstanding (AR / Rev * 365)").font = FONT_NOTE
    ws.cell(row=52,              column=1, value="DIO — Days Inventory Outstanding (Inv / COGS * 365)").font = FONT_NOTE
    ws.cell(row=53,              column=1, value="DPO — Days Payable Outstanding (AP / COGS * 365)").font = FONT_NOTE
    ws.cell(row=54,              column=1, value="Other Current Assets % of Revenue").font = FONT_NOTE
    ws.cell(row=55,              column=1, value="Accrued Liabilities % of Revenue").font = FONT_NOTE
    ws.cell(row=56,              column=1, value="Current Deferred Revenue % of Revenue").font = FONT_NOTE
    ws.cell(row=57,              column=1, value="LT Deferred Revenue % of Revenue").font = FONT_NOTE

    # Historicals: Cols B..E (FY22A..FY25A = idx 0..3) and Col L(12) (Q3 2026A = idx 4)
    hist_cols = [(2, 0, "FY2023 10-K"), (3, 1, "FY2025 10-K"), (4, 2, "FY2025 10-K"), (5, 3, "FY2025 10-K"), (12, 4, "Q3 2026 10-Q (Sep 30, 2026)")]
    bs_key_map = [
        (6, "Cash"), (7, "AR"), (8, "Inv"), (9, "OtherCA"),
        (12, "PPE_Net"), (13, "ROU"), (14, "Goodwill"), (15, "Intangibles"), (16, "OtherLTA"),
        (21, "AP"), (22, "Accrued"), (23, "CreditFac"), (24, "CurrLTDebt"), (25, "DefRevCur"),
        (28, "DefTaxLiab"), (29, "LTDebt"), (30, "DefRevLT"), (31, "OpLeaseLT"), (32, "OtherLTL"),
        (36, "CS_APIC"), (37, "DSU"), (38, "RetEarnings"), (39, "AOCI"), (40, "Treasury"),
    ]
    for col, idx, src in hist_cols:
        c = get_column_letter(col)
        for r, key in bs_key_map:
            _in(ws, r, col, round(HIST_BS[key][idx], 3), FMT_CURR, f"Source: {src} Balance Sheet ($M)")
        _fm(ws, 10, col, f"=SUM({c}6:{c}9)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 17, col, f"=SUM({c}12:{c}16)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 18, col, f"={c}10+{c}17", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, 26, col, f"=SUM({c}21:{c}25)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 33, col, f"=SUM({c}28:{c}32)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 34, col, f"={c}26+{c}33", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 41, col, f"=SUM({c}36:{c}40)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 42, col, f"={c}34+{c}41", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, 43, col, f"={c}18-{c}42", FMT_CURR, bold=True, hi=True)

        _fm(ws, BS_ROW_TOT_DEBT, col, f"={c}23+{c}24+{c}29", FMT_CURR, bold=True)
        _in(ws, BS_ROW_PREF, col, 0.0, FMT_CURR, f"Source: {src} — $0 Preferred Stock outstanding")
        _in(ws, BS_ROW_NCI, col, 0.0, FMT_CURR, f"Source: {src} — $0 Non-Controlling Interest")
        _in(ws, BS_ROW_EQ_INV, col, 0.0, FMT_CURR, f"Source: {src} — Immaterial / not separately disaggregated on BS")
        _fm(ws, 50, col, f"={c}{BS_ROW_TOT_DEBT}-{c}6", FMT_CURR, bold=True)
        # Historical WC ratios
        _fm(ws, 51, col, f"={c}7/'Income Statement'!{c}{IS_ROW_REV}*365", FMT_DEC_1)
        _fm(ws, 52, col, f"={c}8/'Income Statement'!{c}{IS_ROW_COGS}*365", FMT_DEC_1)
        _fm(ws, 53, col, f"={c}21/'Income Statement'!{c}{IS_ROW_COGS}*365", FMT_DEC_1)
        _fm(ws, 54, col, f"={c}9/'Income Statement'!{c}{IS_ROW_REV}", FMT_PCT)
        _fm(ws, 55, col, f"={c}22/'Income Statement'!{c}{IS_ROW_REV}", FMT_PCT)
        _fm(ws, 56, col, f"={c}25/'Income Statement'!{c}{IS_ROW_REV}", FMT_PCT)
        _fm(ws, 57, col, f"={c}30/'Income Statement'!{c}{IS_ROW_REV}", FMT_PCT)

    # Projected Working Capital & Debt Schedule Drivers (Cols F..K = FY26E..FY31E)
    dso_p = [46.5, 46.0, 45.5, 45.0, 45.0, 45.0]   # FY25A ~46.8 days
    dio_p = [82.0, 80.0, 79.0, 78.0, 78.0, 78.0]   # FY25A ~83.9 days
    dpo_p = [27.0, 27.0, 27.0, 27.0, 27.0, 27.0]   # FY25A ~24.5, Q3'26 ~32
    oca_p = [0.068, 0.066, 0.065, 0.065, 0.065, 0.065]
    acc_p = [0.118, 0.116, 0.115, 0.115, 0.115, 0.115]
    drc_p = [0.0085, 0.0085, 0.0085, 0.0085, 0.0085, 0.0085]
    drl_p = [0.0072, 0.0072, 0.0072, 0.0072, 0.0072, 0.0072]

    # Exact Debt Schedule anchored on Q3 2026 Note 11 (Credit Facility + Senior Notes refinancing)
    # FY26E: Credit Facility $525M (funds CoVetAI + buybacks), Current Senior Notes $75M (due Feb 2027), LT Senior Notes $300M ($100M '29 + $200M '30) -> Total $900M
    # FY27E: Feb '27 $75M paid down; Credit Facility $550M, Current $0, LT $300M -> Total $850M
    # FY28E: $100M '29 notes move to Current; Credit Facility $500M, Current $100M, LT $200M -> Total $800M
    # FY29E: Refinance $200M new LT Senior Notes; $200M '30 notes move to Current; Credit Facility $400M, Current $200M, LT $200M -> Total $800M
    # FY30E: Refinance $200M '30 notes into LT Senior Notes; Credit Facility $400M, Current $0, LT $400M -> Total $800M
    # FY31E: Credit Facility $400M, Current $0, LT $400M -> Total $800M
    cf_debt_p = [525.0, 550.0, 500.0, 400.0, 400.0, 400.0]
    cur_dbt_p = [ 75.0,   0.0, 100.0, 200.0,   0.0,   0.0]
    lt_dbt_p  = [300.0, 300.0, 200.0, 200.0, 400.0, 400.0]

    # Projected Acquisitions Goodwill & Intangibles (FY26E reflects actual CoVetAI $226.5M GW + $25.0M intang; $0 thereafter)
    acq_gw_p   = [226.5, 0.0, 0.0, 0.0, 0.0, 0.0]
    acq_int_p  = [ 28.7, 0.0, 0.0, 0.0, 0.0, 0.0]  # CoVetAI $25.0M + 9M 2026 $3.7M intangible acq

    for i in range(6):
        col = 6 + i
        c = get_column_letter(col)
        p = get_column_letter(col - 1)

        # Write WC drivers first
        _in(ws, 51, col, dso_p[i], FMT_DEC_1, f"Projected DSO ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 52, col, dio_p[i], FMT_DEC_1, f"Projected DIO ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 53, col, dpo_p[i], FMT_DEC_1, f"Projected DPO ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 54, col, oca_p[i], FMT_PCT, f"Other Current Assets % rev ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 55, col, acc_p[i], FMT_PCT, f"Accrued Liabilities % rev ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 56, col, drc_p[i], FMT_PCT, f"Current Deferred Rev % rev ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 57, col, drl_p[i], FMT_PCT, f"LT Deferred Rev % rev ({PERIODS_BS[4+i]}) [ASSUMPTION]")

        # Assets
        _fm(ws, 6, col, f"='Cash Flow Statement'!{c}{CF_ROW_END_CASH}", FMT_CURR, link=True)
        _fm(ws, 7, col, f"='Income Statement'!{c}{IS_ROW_REV}*{c}51/365", FMT_CURR)
        _fm(ws, 8, col, f"='Income Statement'!{c}{IS_ROW_COGS}*{c}52/365", FMT_CURR)
        _fm(ws, 9, col, f"='Income Statement'!{c}{IS_ROW_REV}*{c}54", FMT_CURR)
        _fm(ws, 10, col, f"=SUM({c}6:{c}9)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        _fm(ws, 12, col, f"={p}12-'Cash Flow Statement'!{c}{CF_ROW_CAPEX}-'Income Statement'!{c}{IS_ROW_DEPR}", FMT_CURR)
        _fm(ws, 13, col, f"={p}13", FMT_CURR)  # ROU assets held steady
        _fm(ws, 14, col, f"={p}14+{acq_gw_p[i]}", FMT_CURR)
        _fm(ws, 15, col, f"=MAX(0,{p}15+{acq_int_p[i]}-'Income Statement'!{c}{IS_ROW_AMORT})", FMT_CURR)
        # Other LT assets: FY26E reflects Q3 2026 step-up ($596.9M), then grows modestly with revenue (~12.0% of rev)
        if i == 0:
            _in(ws, 16, col, 595.0, FMT_CURR, "Anchored to Q3 2026 10-Q actual $596.9M [ASSUMPTION]")
        else:
            _fm(ws, 16, col, f"={p}16*(1+'Income Statement'!{c}{IS_ROW_REV_G}*0.5)", FMT_CURR)
        _fm(ws, 17, col, f"=SUM({c}12:{c}16)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 18, col, f"={c}10+{c}17", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)

        # Liabilities
        _fm(ws, 21, col, f"='Income Statement'!{c}{IS_ROW_COGS}*{c}53/365", FMT_CURR)
        _fm(ws, 22, col, f"='Income Statement'!{c}{IS_ROW_REV}*{c}55", FMT_CURR)
        _in(ws, 23, col, cf_debt_p[i], FMT_CURR, f"Credit Facility balance ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _in(ws, 24, col, cur_dbt_p[i], FMT_CURR, f"Current Senior Notes maturity per Q3 2026 10-Q Note 11 ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _fm(ws, 25, col, f"='Income Statement'!{c}{IS_ROW_REV}*{c}56", FMT_CURR)
        _fm(ws, 26, col, f"=SUM({c}21:{c}25)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        if i == 0:
            _in(ws, 28, col, 61.2, FMT_CURR, "Anchored to Q3 2026 10-Q Deferred Tax Liability $61.2M [ASSUMPTION]")
        else:
            _fm(ws, 28, col, f"={p}28", FMT_CURR)
        _in(ws, 29, col, lt_dbt_p[i], FMT_CURR, f"Long-Term Senior Notes per Note 11 + planned refinancing ({PERIODS_BS[4+i]}) [ASSUMPTION]")
        _fm(ws, 30, col, f"='Income Statement'!{c}{IS_ROW_REV}*{c}57", FMT_CURR)
        _fm(ws, 31, col, f"={p}31", FMT_CURR)
        if i == 0:
            _in(ws, 32, col, 82.4, FMT_CURR, "Anchored to Q3 2026 10-Q Other LT Liabilities $82.4M (incl. CoVetAI contingent consideration) [ASSUMPTION]")
        else:
            _fm(ws, 32, col, f"={p}32", FMT_CURR)
        _fm(ws, 33, col, f"=SUM({c}28:{c}32)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 34, col, f"={c}26+{c}33", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        # Stockholders' Equity (100% tied to IS & CF!)
        _fm(ws, 36, col, f"={p}36+'Cash Flow Statement'!{c}{CF_ROW_SBC}+'Cash Flow Statement'!{c}{CF_ROW_OPT_NET}", FMT_CURR)
        _fm(ws, 37, col, f"={p}37", FMT_CURR)
        _fm(ws, 38, col, f"={p}38+'Income Statement'!{c}{IS_ROW_NI}", FMT_CURR)
        _fm(ws, 39, col, f"={p}39", FMT_CURR)
        _fm(ws, 40, col, f"={p}40+'Cash Flow Statement'!{c}{CF_ROW_BUYBACKS}", FMT_CURR)
        _fm(ws, 41, col, f"=SUM({c}36:{c}40)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, 42, col, f"={c}34+{c}41", FMT_CURR, bold=True, hi=True, border=BORDER_TOTAL)
        _fm(ws, 43, col, f"={c}18-{c}42", FMT_CURR, bold=True, hi=True)

        # Memo Capital Structure
        _fm(ws, BS_ROW_TOT_DEBT, col, f"={c}23+{c}24+{c}29", FMT_CURR, bold=True)
        _in(ws, BS_ROW_PREF, col, 0.0, FMT_CURR, "$0 Preferred Stock [ASSUMPTION]")
        _in(ws, BS_ROW_NCI, col, 0.0, FMT_CURR, "$0 Non-Controlling Interest [ASSUMPTION]")
        _in(ws, BS_ROW_EQ_INV, col, 0.0, FMT_CURR, "$0 Non-Operating Equity Investments [ASSUMPTION]")
        _fm(ws, 50, col, f"={c}{BS_ROW_TOT_DEBT}-{c}6", FMT_CURR, bold=True)

    _set_widths(ws, {1: 50, **{c: 13 for c in range(2, 13)}})


# Fix IS & CF references to BS_ROW_TOT_DEBT (Row 46 instead of 39)!
def patch_is_cf_debt_refs(ws_is, ws_cf) -> None:
    for i in range(6):
        col = 6 + i
        c = get_column_letter(col)
        p = get_column_letter(col - 1)
        ws_is.cell(row=IS_ROW_INT_EXP, column=col, value=f"=-'Balance Sheet'!{p}{BS_ROW_TOT_DEBT}*{c}38")
        ws_cf.cell(row=CF_ROW_DEBT_NET, column=col, value=f"='Balance Sheet'!{c}{BS_ROW_TOT_DEBT}-'Balance Sheet'!{p}{BS_ROW_TOT_DEBT}")


# =============================================================================
# TASK 3 TABS: WACC, DCF, COMPARABLE COMPANIES, VALUATION SUMMARY
# =============================================================================
# Locked DCF & WACC row constants (aligned with dcf-model & validate_dcf.py)
WACC_TAX_ROW    = 14
WACC_KP_ROW     = 16
WACC_EQUITY_ROW = 20
WACC_DEBT_ROW   = 21
WACC_PREF_ROW   = 22
WACC_TOTCAP_ROW = 23
WACC_EQ_WT_ROW  = 24
WACC_DBT_WT_ROW = 25
WACC_PRF_WT_ROW = 26
WACC_WT_SUM_ROW = 27
WACC_OUTPUT_ROW = 30

DCF_ROW_PRICE      = 8
DCF_ROW_BASIC_SH   = 9
DCF_ROW_RSUS       = 10
DCF_ROW_OPTIONS    = 11
DCF_ROW_STRIKE     = 12
DCF_ROW_DIL_SH     = 13
DCF_ROW_MKTCAP     = 14
DCF_ROW_DEBT       = 15
DCF_ROW_PREF       = 16
DCF_ROW_NCI        = 17
DCF_ROW_CASH       = 18
DCF_ROW_EQ_INV     = 19
DCF_ROW_WACC       = 20
DCF_ROW_TAX_RATE   = 21

# Explicit 5Y UFCF block (FY2027E..FY2031E in Cols C..G, FY2026E anchor in Col B) — Rows 24..43
DCF_ROW_REV        = 26
DCF_ROW_EBIT       = 27
DCF_ROW_EBIT_M     = 28
DCF_ROW_TAX        = 29
DCF_ROW_NOPAT      = 30
DCF_ROW_DA         = 31
DCF_ROW_EBITDA     = 32
DCF_ROW_CAPEX      = 33
DCF_ROW_DNWC       = 34
DCF_ROW_UFCF       = 35
DCF_ROW_PERIOD     = 36
DCF_ROW_DF         = 37
DCF_ROW_PV_FCF     = 38

# Section 3: Terminal Value & Equity Bridge (Rows 40..61)
DCF_ROW_TERM_UFCF  = 42
DCF_ROW_TERM_G     = 43
DCF_ROW_UNDISC_TV  = 44
DCF_ROW_TERM_DF    = 45
DCF_ROW_SUM_PV_FCF = 47
DCF_ROW_PV_TV      = 48
DCF_ROW_EV         = 49
DCF_ROW_BR_DEBT    = 50
DCF_ROW_BR_PREF    = 51
DCF_ROW_BR_NCI     = 52
DCF_ROW_BR_CASH    = 53
DCF_ROW_BR_EQ_INV  = 54
DCF_ROW_EQ_VAL     = 55
DCF_ROW_BR_SHARES  = 56
DCF_ROW_IMPL_PRICE = 57
DCF_ROW_UPSIDE     = 58

# Section 4: Cross-Checks & Exit Multiple Method (Rows 60..69)
DCF_ROW_TV_PCT     = 62
DCF_ROW_EV_EB1     = 63
DCF_ROW_IMPL_EXIT  = 64
DCF_ROW_EXIT_MULT  = 65
DCF_ROW_EXIT_TV    = 66
DCF_ROW_PV_EXIT_TV = 67
DCF_ROW_EXIT_EV    = 68
DCF_ROW_EXIT_PRICE = 69
DCF_ROW_EXIT_UP    = 70

# Section 5: 5x5 Sensitivity #1 (WACC vs Terminal g) — Rows 72..79
SENS1_BANNER = 72
SENS1_HDR    = 74
SENS1_FIRST  = 75  # 75..79, center 77, col E(5)
SENS1_CENTER_R = 77
SENS1_CENTER_C = 5

# Section 6: 5x5 Sensitivity #2 (WACC vs Exit Multiple) — Rows 81..88
SENS2_BANNER = 81
SENS2_HDR    = 83
SENS2_FIRST  = 84  # 84..88, center 86, col E(5)
SENS2_CENTER_R = 86
SENS2_CENTER_C = 5


def build_wacc_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 4, "IDEXX LABORATORIES (IDXX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", FONT_TITLE)
    ws.cell(row=2, column=1, value="Gross-Capitalization Weights (E + D + P) | Market Data as of November 27, 2026 | All dollar figures in $M").font = FONT_NOTE

    _banner(ws, 4, 4, "1. COST OF EQUITY (CAPM)")
    _col_headers(ws, 5, ["Component", "Units", "Value", "Source / Basis"])

    ws.cell(row=6, column=1, value="Risk-Free Rate (10Y US Treasury Yield)").font = FONT_FORMULA
    ws.cell(row=6, column=2, value="%").font = FONT_NOTE
    _in(ws, 6, 3, 0.0494, FMT_PCT_2, "Source: Yahoo Finance ^TNX 10Y US Treasury close 4.936% on 2026-11-27")
    ws.cell(row=6, column=4, value="10-Year US Treasury benchmark yield (2026-11-27)").font = FONT_NOTE

    ws.cell(row=7, column=1, value="Equity Beta (Blume-Adjusted 5Y Monthly)").font = FONT_FORMULA
    ws.cell(row=7, column=2, value="x").font = FONT_NOTE
    _in(ws, 7, 3, 1.26, FMT_DEC_2, "Source: 5Y monthly OLS regression IDXX vs ^GSPC = 1.383; Blume-adjusted (0.67*1.383 + 0.33*1.0) = 1.257 [ASSUMPTION]")
    ws.cell(row=7, column=4, value="Blume-adjusted 5Y monthly beta vs S&P 500 (raw 1.38x)").font = FONT_NOTE

    ws.cell(row=8, column=1, value="Equity Risk Premium (ERP)").font = FONT_FORMULA
    ws.cell(row=8, column=2, value="%").font = FONT_NOTE
    _in(ws, 8, 3, 0.0475, FMT_PCT_2, "Source: Damodaran implied US ERP benchmark [ASSUMPTION]")
    ws.cell(row=8, column=4, value="Implied long-run US equity risk premium").font = FONT_NOTE

    ws.cell(row=9, column=1, value="Cost of Equity (Ke)").font = FONT_FORMULA_BOLD
    ws.cell(row=9, column=2, value="%").font = FONT_NOTE
    _fm(ws, 9, 3, "=C6+C7*C8", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=9, column=4, value="CAPM: Rf + Beta * ERP").font = FONT_NOTE

    _banner(ws, 11, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    _col_headers(ws, 12, ["Component", "Units", "Value", "Source / Basis"])

    ws.cell(row=13, column=1, value="Pre-Tax Marginal Cost of Debt (Kd)").font = FONT_FORMULA
    ws.cell(row=13, column=2, value="%").font = FONT_NOTE
    _in(ws, 13, 3, 0.0560, FMT_PCT_2, "Source: 4.94% 10Y UST + ~66 bps IG corporate spread; Q3 2026 10-Q Credit Facility eff. rate 4.7% [ASSUMPTION]")
    ws.cell(row=13, column=4, value="Estimated marginal IG borrowing rate (Credit Facility 4.7% + term spread)").font = FONT_NOTE

    ws.cell(row=WACC_TAX_ROW, column=1, value="Effective Marginal Tax Rate").font = FONT_FORMULA
    ws.cell(row=WACC_TAX_ROW, column=2, value="%").font = FONT_NOTE
    _in(ws, WACC_TAX_ROW, 3, 0.23, FMT_PCT, "Source: 21% US federal statutory + ~2% blended state/intl marginal tax shield [ASSUMPTION]")
    ws.cell(row=WACC_TAX_ROW, column=4, value="US federal + blended state/international marginal tax shield").font = FONT_NOTE

    ws.cell(row=15, column=1, value="After-Tax Cost of Debt").font = FONT_FORMULA_BOLD
    ws.cell(row=15, column=2, value="%").font = FONT_NOTE
    _fm(ws, 15, 3, f"=C13*(1-C{WACC_TAX_ROW})", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=15, column=4, value="Pre-tax Kd * (1 - Marginal Tax Rate)").font = FONT_NOTE

    ws.cell(row=WACC_KP_ROW, column=1, value="Cost of Preferred Stock (Kp)").font = FONT_FORMULA
    ws.cell(row=WACC_KP_ROW, column=2, value="%").font = FONT_NOTE
    _in(ws, WACC_KP_ROW, 3, 0.0, FMT_PCT_2, "Source: Q3 2026 10-Q — $0 Preferred Stock outstanding")
    ws.cell(row=WACC_KP_ROW, column=4, value="0.00% (no preferred stock outstanding)").font = FONT_NOTE

    _banner(ws, 18, 4, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION BASIS: E + D + P)")
    _col_headers(ws, 19, ["Component", "Units", "Value", "Source / Basis"])

    ws.cell(row=WACC_EQUITY_ROW, column=1, value="Market Value of Equity (E)").font = FONT_FORMULA
    ws.cell(row=WACC_EQUITY_ROW, column=2, value="$M").font = FONT_NOTE
    _fm(ws, WACC_EQUITY_ROW, 3, f"=DCF!C{DCF_ROW_MKTCAP}", FMT_CURR, link=True)
    ws.cell(row=WACC_EQUITY_ROW, column=4, value="Linked live from DCF Market Capitalization").font = FONT_NOTE

    ws.cell(row=WACC_DEBT_ROW, column=1, value="Total Gross Debt (D)").font = FONT_FORMULA
    ws.cell(row=WACC_DEBT_ROW, column=2, value="$M").font = FONT_NOTE
    _fm(ws, WACC_DEBT_ROW, 3, f"=DCF!C{DCF_ROW_DEBT}", FMT_CURR, link=True)
    ws.cell(row=WACC_DEBT_ROW, column=4, value="Linked live from DCF (Q3 2026 10-Q Gross Debt, >= 0)").font = FONT_NOTE

    ws.cell(row=WACC_PREF_ROW, column=1, value="Preferred Stock (P)").font = FONT_FORMULA
    ws.cell(row=WACC_PREF_ROW, column=2, value="$M").font = FONT_NOTE
    _fm(ws, WACC_PREF_ROW, 3, f"=DCF!C{DCF_ROW_PREF}", FMT_CURR, link=True)
    ws.cell(row=WACC_PREF_ROW, column=4, value="Linked live from DCF ($0M)").font = FONT_NOTE

    ws.cell(row=WACC_TOTCAP_ROW, column=1, value="Total Capitalization (E + D + P)").font = FONT_FORMULA_BOLD
    ws.cell(row=WACC_TOTCAP_ROW, column=2, value="$M").font = FONT_NOTE
    _fm(ws, WACC_TOTCAP_ROW, 3, f"=SUM(C{WACC_EQUITY_ROW}:C{WACC_PREF_ROW})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_TOTCAP_ROW, column=4, value="Market Cap + Total Gross Debt + Preferred Stock").font = FONT_NOTE

    ws.cell(row=WACC_EQ_WT_ROW, column=1, value="Equity Weight in WACC (E / (E + D + P))").font = FONT_FORMULA
    ws.cell(row=WACC_EQ_WT_ROW, column=2, value="%").font = FONT_NOTE
    _fm(ws, WACC_EQ_WT_ROW, 3, f"=C{WACC_EQUITY_ROW}/C{WACC_TOTCAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_EQ_WT_ROW, column=4, value="Gross-capitalization equity weight").font = FONT_NOTE

    ws.cell(row=WACC_DBT_WT_ROW, column=1, value="Debt Weight in WACC (D / (E + D + P))").font = FONT_FORMULA
    ws.cell(row=WACC_DBT_WT_ROW, column=2, value="%").font = FONT_NOTE
    _fm(ws, WACC_DBT_WT_ROW, 3, f"=C{WACC_DEBT_ROW}/C{WACC_TOTCAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_DBT_WT_ROW, column=4, value="Gross-capitalization debt weight (>= 0%)").font = FONT_NOTE

    ws.cell(row=WACC_PRF_WT_ROW, column=1, value="Preferred Weight in WACC (P / (E + D + P))").font = FONT_FORMULA
    ws.cell(row=WACC_PRF_WT_ROW, column=2, value="%").font = FONT_NOTE
    _fm(ws, WACC_PRF_WT_ROW, 3, f"=C{WACC_PREF_ROW}/C{WACC_TOTCAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_PRF_WT_ROW, column=4, value="Gross-capitalization preferred weight (>= 0%)").font = FONT_NOTE

    ws.cell(row=WACC_WT_SUM_ROW, column=1, value="Capital Weight Sum Check").font = FONT_NOTE
    ws.cell(row=WACC_WT_SUM_ROW, column=2, value="%").font = FONT_NOTE
    _fm(ws, WACC_WT_SUM_ROW, 3, f"=SUM(C{WACC_EQ_WT_ROW}:C{WACC_PRF_WT_ROW})", FMT_PCT_2)
    ws.cell(row=WACC_WT_SUM_ROW, column=4, value="Must equal 100.00%").font = FONT_NOTE

    _banner(ws, 29, 4, "4. WACC OUTPUT")
    ws.cell(row=WACC_OUTPUT_ROW, column=1, value="WEIGHTED AVERAGE COST OF CAPITAL").font = FONT_FORMULA_BOLD
    ws.cell(row=WACC_OUTPUT_ROW, column=2, value="%").font = FONT_NOTE
    _fm(ws, WACC_OUTPUT_ROW, 3, f"=C9*C{WACC_EQ_WT_ROW}+C15*C{WACC_DBT_WT_ROW}+C{WACC_KP_ROW}*C{WACC_PRF_WT_ROW}",
        FMT_PCT_2, bold=True, hi=True, border=BORDER_TOTAL)
    ws.cell(row=WACC_OUTPUT_ROW, column=4, value="(Ke * Equity Wt) + (After-Tax Kd * Debt Wt) + (Kp * Preferred Wt)").font = FONT_NOTE

    ws.merge_cells(start_row=31, start_column=1, end_row=31, end_column=4)
    n = ws.cell(row=31, column=1, value="NCI & Operating Lease Convention: NCI ($0M) excluded from WACC and deducted in Equity Bridge. ASC 842 operating lease liabilities ($97.5M) excluded from Gross Debt because UFCF expenses operating lease rent.")
    n.font = FONT_NOTE
    n.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[31].height = 28

    _set_widths(ws, {1: 44, 2: 10, 3: 18, 4: 60})


def build_dcf_sheet(ws, wb: openpyxl.Workbook) -> None:
    ws.views.sheetView[0].showGridLines = True
    dcf_years = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    _banner(ws, 1, 8, "IDEXX LABORATORIES (IDXX) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL", FONT_TITLE)
    ws.cell(row=2, column=1, value="Integrated 3-Statement DCF (FY2027E-FY2031E Explicit Horizon) | Valuation Date: Nov 28, 2026 | All $ in millions except per share").font = FONT_NOTE

    # Single workbook Case selector reference (linked live to Scenarios!B4 — NO duplicate input switch!)
    ws.cell(row=4, column=1, value="Active Scenario (Linked to Scenarios!Case: 1=Bear, 2=Base, 3=Bull)").font = FONT_FORMULA_BOLD
    _fm(ws, 4, 2, f"=Scenarios!B{SCEN_CASE_ROW}", FMT_INT, bold=True, link=True, hi=True, border=BORDER_CELL)
    lbl = _fm(ws, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, hi=True, border=BORDER_CELL)
    lbl.alignment = Alignment(horizontal="center", vertical="center")

    # Section 1: Market Data, Diluted Shares (TSM) & Balance Sheet Bridge Inputs (Rows 6..21)
    _banner(ws, 6, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & BALANCE SHEET BRIDGE INPUTS")
    _col_headers(ws, 7, ["Item", "Units", "Value", "Source / Basis", "", "", "", ""])

    ws.cell(row=DCF_ROW_PRICE, column=1, value="Current Share Price (Close 2026-11-27)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_PRICE, column=2, value="$").font = FONT_NOTE
    _in(ws, DCF_ROW_PRICE, 3, 719.23, FMT_PRICE, "Source: Yahoo Finance NASDAQ: IDXX close on 2026-11-27")
    ws.cell(row=DCF_ROW_PRICE, column=4, value="NASDAQ closing price as of November 27, 2026").font = FONT_NOTE

    ws.cell(row=DCF_ROW_BASIC_SH, column=1, value="Basic Shares Outstanding").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_BASIC_SH, column=2, value="M").font = FONT_NOTE
    _in(ws, DCF_ROW_BASIC_SH, 3, 78.786, FMT_DEC_2, "Source: Q3 2026 Form 10-Q cover page (78,786,265 shares as of Oct 28, 2026)")
    ws.cell(row=DCF_ROW_BASIC_SH, column=4, value="Q3 2026 Form 10-Q cover page (Oct 28, 2026)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_RSUS, column=1, value="Unvested RSUs, PBRSUs & DSUs ($0 Strike)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_RSUS, column=2, value="M").font = FONT_NOTE
    _in(ws, DCF_ROW_RSUS, 3, 0.200, FMT_DEC_2, "Source: FY2025 10-K Note 5 (134k RSUs + 40k PBRSUs) + Q3 2026 BS (26k DSUs) = 200k units")
    ws.cell(row=DCF_ROW_RSUS, column=4, value="134k RSUs + 40k PBRSUs (FY25 10-K) + 26k DSUs (Q3'26 BS); 100% dilutive").font = FONT_NOTE

    ws.cell(row=DCF_ROW_OPTIONS, column=1, value="Stock Options Outstanding").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_OPTIONS, column=2, value="M").font = FONT_NOTE
    _in(ws, DCF_ROW_OPTIONS, 3, 1.116, FMT_DEC_2, "Source: FY2025 Form 10-K Note 5 (1,116k options outstanding at Dec 31, 2025)")
    ws.cell(row=DCF_ROW_OPTIONS, column=4, value="Stock options subject to Treasury Stock Method (FY2025 10-K Note 5)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_STRIKE, column=1, value="Weighted Average Option Exercise Price").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_STRIKE, column=2, value="$").font = FONT_NOTE
    _in(ws, DCF_ROW_STRIKE, 3, 354.19, FMT_PRICE, "Source: FY2025 Form 10-K Note 5 ($354.19 WAEP)")
    ws.cell(row=DCF_ROW_STRIKE, column=4, value="Weighted-average strike price for TSM option dilution").font = FONT_NOTE

    ws.cell(row=DCF_ROW_DIL_SH, column=1, value="Fully Diluted Shares (TSM)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_DIL_SH, column=2, value="M").font = FONT_NOTE
    _fm(ws, DCF_ROW_DIL_SH, 3,
        f"=C{DCF_ROW_BASIC_SH}+C{DCF_ROW_RSUS}+IF(C{DCF_ROW_PRICE}>C{DCF_ROW_STRIKE},C{DCF_ROW_OPTIONS}-(C{DCF_ROW_OPTIONS}*C{DCF_ROW_STRIKE}/C{DCF_ROW_PRICE}),0)",
        FMT_DEC_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=DCF_ROW_DIL_SH, column=4, value="Basic Shares + RSUs/PBRSUs/DSUs + ITM Option TSM dilution").font = FONT_NOTE

    ws.cell(row=DCF_ROW_MKTCAP, column=1, value="Market Capitalization").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_MKTCAP, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_MKTCAP, 3, f"=C{DCF_ROW_PRICE}*C{DCF_ROW_DIL_SH}", FMT_CURR, bold=True)
    ws.cell(row=DCF_ROW_MKTCAP, column=4, value="Current Share Price * Fully Diluted Shares").font = FONT_NOTE

    # Balance Sheet Bridge Items linked LIVE from Q3 2026A column (Col L) on Balance Sheet!
    ws.cell(row=DCF_ROW_DEBT, column=1, value="Total Gross Debt (Q3 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_DEBT, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_DEBT, 3, f"='Balance Sheet'!L{BS_ROW_TOT_DEBT}", FMT_CURR, link=True)
    ws.cell(row=DCF_ROW_DEBT, column=4, value="Linked live from Balance Sheet Q3 2026A ($474.0M Credit Fac + $374.9M Notes; excl. ASC 842 leases)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_PREF, column=1, value="Preferred Stock (Q3 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_PREF, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_PREF, 3, f"='Balance Sheet'!L{BS_ROW_PREF}", FMT_CURR, link=True)
    ws.cell(row=DCF_ROW_PREF, column=4, value="Linked live from Balance Sheet Q3 2026A ($0.0M)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_NCI, column=1, value="Non-Controlling Interest (Q3 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_NCI, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_NCI, 3, f"='Balance Sheet'!L{BS_ROW_NCI}", FMT_CURR, link=True)
    ws.cell(row=DCF_ROW_NCI, column=4, value="Linked live from Balance Sheet Q3 2026A ($0.0M)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_CASH, column=1, value="Cash & Marketable Securities (Q3 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_CASH, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_CASH, 3, f"='Balance Sheet'!L{BS_ROW_CASH}", FMT_CURR, link=True)
    ws.cell(row=DCF_ROW_CASH, column=4, value="Linked live from Balance Sheet Q3 2026A ($197.5M)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_EQ_INV, column=1, value="Equity Investments (Q3 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_EQ_INV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_EQ_INV, 3, f"='Balance Sheet'!L{BS_ROW_EQ_INV}", FMT_CURR, link=True)
    ws.cell(row=DCF_ROW_EQ_INV, column=4, value="Linked live from Balance Sheet Q3 2026A ($0.0M)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_WACC, column=1, value="Discount Rate (WACC)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_WACC, column=2, value="%").font = FONT_NOTE
    _fm(ws, DCF_ROW_WACC, 3, f"=WACC!C{WACC_OUTPUT_ROW}", FMT_PCT_2, bold=True, link=True)
    ws.cell(row=DCF_ROW_WACC, column=4, value="Linked live from WACC worksheet (single source of WACC)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_TAX_RATE, column=1, value="Normalized Cash Tax Rate (FY2027E-FY2031E)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_TAX_RATE, column=2, value="%").font = FONT_NOTE
    _fm(ws, DCF_ROW_TAX_RATE, 3, f"=Scenarios!D{ROW_SC_ACT_TAX}", FMT_PCT, link=True)
    ws.cell(row=DCF_ROW_TAX_RATE, column=4, value="Linked live from Scenarios Active Effective Tax Rate").font = FONT_NOTE

    # Section 2: 5-Year Explicit Unlevered FCF Projections (FY2027E-FY2031E) — LIVE LINKS TO TASK 2!
    _banner(ws, 24, 8, "2. UNLEVERED FREE CASH FLOW PROJECTIONS ($M) — LIVE LINKED TO 3-STATEMENT MODEL")
    _col_headers(ws, 25, ["Line Item ($M)", "FY2026E", *dcf_years, "Notes / Cross-Sheet Link"])

    ws.cell(row=DCF_ROW_REV,    column=1, value="Revenue").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EBIT,   column=1, value="GAAP EBIT (Operating Income — SBC Expensed)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EBIT_M, column=1, value="  GAAP EBIT Margin %").font = FONT_NOTE
    ws.cell(row=DCF_ROW_TAX,    column=1, value="Less: Unlevered Cash Taxes on EBIT").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_NOPAT,  column=1, value="NOPAT (Net Operating Profit After Tax)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_DA,     column=1, value="Plus: Depreciation & Amortization (D&A)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_EBITDA, column=1, value="Memo: GAAP EBITDA (EBIT + D&A)").font = FONT_NOTE
    ws.cell(row=DCF_ROW_CAPEX,  column=1, value="Less: Capital Expenditures (CapEx)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_DNWC,   column=1, value="Less: Change in Net Working Capital (Outflow > 0)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_UFCF,   column=1, value="Unlevered Free Cash Flow (UFCF)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_PERIOD, column=1, value="Discount Period (Mid-Year Convention: t - 0.5)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_DF,     column=1, value="Mid-Year Discount Factor").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_PV_FCF, column=1, value="Present Value of Unlevered FCF").font = FONT_FORMULA_BOLD

    # Anchor Col B(2) = FY2026E (Col F on IS/CF); Explicit Cols C(3)..G(7) = FY2027E..FY2031E (Cols G..K on IS/CF)
    for idx in range(6):
        dcf_col = 2 + idx
        src_col = get_column_letter(6 + idx)  # F(FY26E), G(FY27E)..K(FY31E)
        sc_col  = get_column_letter(3 + idx)  # Scenarios!C..H
        dc = get_column_letter(dcf_col)

        _fm(ws, DCF_ROW_REV, dcf_col, f"='Income Statement'!{src_col}{IS_ROW_REV}", FMT_CURR, bold=True, link=True)
        _fm(ws, DCF_ROW_EBIT, dcf_col, f"='Income Statement'!{src_col}{IS_ROW_EBIT}", FMT_CURR, bold=True, link=True)
        _fm(ws, DCF_ROW_EBIT_M, dcf_col, f"={dc}{DCF_ROW_EBIT}/{dc}{DCF_ROW_REV}", FMT_PCT)
        _fm(ws, DCF_ROW_TAX, dcf_col, f"={dc}{DCF_ROW_EBIT}*Scenarios!{sc_col}${ROW_SC_ACT_TAX}", FMT_CURR)
        _fm(ws, DCF_ROW_NOPAT, dcf_col, f"={dc}{DCF_ROW_EBIT}-{dc}{DCF_ROW_TAX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fm(ws, DCF_ROW_DA, dcf_col, f"='Income Statement'!{src_col}{IS_ROW_DA}", FMT_CURR, link=True)
        _fm(ws, DCF_ROW_EBITDA, dcf_col, f"={dc}{DCF_ROW_EBIT}+{dc}{DCF_ROW_DA}", FMT_CURR)
        _fm(ws, DCF_ROW_CAPEX, dcf_col, f"=-'Cash Flow Statement'!{src_col}{CF_ROW_CAPEX}", FMT_CURR, link=True)
        _fm(ws, DCF_ROW_DNWC, dcf_col, f"='Cash Flow Statement'!{src_col}{CF_ROW_DNWC_MEMO}", FMT_CURR, link=True)
        _fm(ws, DCF_ROW_UFCF, dcf_col, f"={dc}{DCF_ROW_NOPAT}+{dc}{DCF_ROW_DA}-{dc}{DCF_ROW_CAPEX}-{dc}{DCF_ROW_DNWC}",
            FMT_CURR, bold=True, hi=(dcf_col >= 3), border=BORDER_TOTAL)
        if dcf_col >= 3:
            yr_num = dcf_col - 2  # 1..5
            _fm(ws, DCF_ROW_PERIOD, dcf_col, f"={yr_num}-0.5", FMT_DEC_1)
            _fm(ws, DCF_ROW_DF, dcf_col, f"=1/(1+$C${DCF_ROW_WACC})^{dc}{DCF_ROW_PERIOD}", FMT_DEC_4)
            _fm(ws, DCF_ROW_PV_FCF, dcf_col, f"={dc}{DCF_ROW_UFCF}*{dc}{DCF_ROW_DF}", FMT_CURR, bold=True)

    ws.cell(row=DCF_ROW_REV, column=8, value="Linked live from Income Statement").font = FONT_NOTE
    ws.cell(row=DCF_ROW_UFCF, column=8, value="NOPAT + D&A - CapEx - ΔNWC (SBC retained as expense)").font = FONT_NOTE
    ws.cell(row=DCF_ROW_PERIOD, column=8, value="Mid-year timing (0.5, 1.5, 2.5, 3.5, 4.5)").font = FONT_NOTE

    # Section 3: Terminal Value (Perpetuity Growth) & Equity Bridge (Rows 40..58)
    _banner(ws, 40, 8, "3. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE")
    _col_headers(ws, 41, ["Valuation Component", "Units", "Value", "Methodology / Formula Basis", "", "", "", ""])

    ws.cell(row=DCF_ROW_TERM_UFCF, column=1, value="Terminal Year (FY2031E) Unlevered FCF").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_TERM_UFCF, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_TERM_UFCF, 3, f"=G{DCF_ROW_UFCF}", FMT_CURR)

    ws.cell(row=DCF_ROW_TERM_G, column=1, value="Active Terminal Growth Rate (g)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_TERM_G, column=2, value="%").font = FONT_NOTE
    _fm(ws, DCF_ROW_TERM_G, 3, f"=Scenarios!C{ROW_SC_ACT_TG}", FMT_PCT_2, link=True)
    ws.cell(row=DCF_ROW_TERM_G, column=4, value="Linked live from Scenarios Active Terminal Growth Rate (<= 3.5%, < WACC)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_UNDISC_TV, column=1, value="Undiscounted Terminal Value (Perpetuity Growth)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_UNDISC_TV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_UNDISC_TV, 3, f"=C{DCF_ROW_TERM_UFCF}*(1+C{DCF_ROW_TERM_G})/($C${DCF_ROW_WACC}-C{DCF_ROW_TERM_G})", FMT_CURR)
    ws.cell(row=DCF_ROW_UNDISC_TV, column=4, value="UFCF_5 * (1 + g) / (WACC - g) valued at mid-year N - 0.5").font = FONT_NOTE

    ws.cell(row=DCF_ROW_TERM_DF, column=1, value="Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_TERM_DF, column=2, value="x").font = FONT_NOTE
    _fm(ws, DCF_ROW_TERM_DF, 3, f"=1/(1+$C${DCF_ROW_WACC})^$G${DCF_ROW_PERIOD}", FMT_DEC_4)
    ws.cell(row=DCF_ROW_TERM_DF, column=4, value="Mid-year perpetuity discounting: 1 / (1 + WACC)^(4.5)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_SUM_PV_FCF, column=1, value="Sum of PV of Explicit UFCFs (FY2027E-FY2031E)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_SUM_PV_FCF, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_SUM_PV_FCF, 3, f"=SUM(C{DCF_ROW_PV_FCF}:G{DCF_ROW_PV_FCF})", FMT_CURR)

    ws.cell(row=DCF_ROW_PV_TV, column=1, value="PV of Terminal Value").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_PV_TV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_PV_TV, 3, f"=C{DCF_ROW_UNDISC_TV}*C{DCF_ROW_TERM_DF}", FMT_CURR)
    ws.cell(row=DCF_ROW_PV_TV, column=4, value="Perpetuity TV discounted at (1 + WACC)^(N - 0.5)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_EV, column=1, value="Enterprise Value").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_EV, 3, f"=C{DCF_ROW_SUM_PV_FCF}+C{DCF_ROW_PV_TV}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Canonical named ranges for validate_dcf.py
    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text=f"WACC!$C${WACC_OUTPUT_ROW}")
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text=f"DCF!$C${DCF_ROW_TERM_G}")
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text=f"Scenarios!$C${ROW_SC_TG_BEAR}")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text=f"Scenarios!$C${ROW_SC_TG_BASE}")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text=f"Scenarios!$C${ROW_SC_TG_BULL}")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text=f"DCF!$C${DCF_ROW_PV_TV}")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text=f"DCF!$C${DCF_ROW_EV}")

    bridge = [
        (DCF_ROW_BR_DEBT,   "Less: Total Gross Debt",              f"=-C{DCF_ROW_DEBT}"),
        (DCF_ROW_BR_PREF,   "Less: Preferred Stock",               f"=-C{DCF_ROW_PREF}"),
        (DCF_ROW_BR_NCI,    "Less: Non-Controlling Interest",      f"=-C{DCF_ROW_NCI}"),
        (DCF_ROW_BR_CASH,   "Plus: Cash & Marketable Securities",  f"=C{DCF_ROW_CASH}"),
        (DCF_ROW_BR_EQ_INV, "Plus: Equity Investments",            f"=C{DCF_ROW_EQ_INV}"),
    ]
    for r, lbl, form in bridge:
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="$M").font = FONT_NOTE
        _fm(ws, r, 3, form, FMT_CURR)

    ws.cell(row=DCF_ROW_EQ_VAL, column=1, value="Implied Equity Value (Perpetuity Growth)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EQ_VAL, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_EQ_VAL, 3, f"=SUM(C{DCF_ROW_EV}:C{DCF_ROW_BR_EQ_INV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    ws.cell(row=DCF_ROW_BR_SHARES, column=1, value="Fully Diluted Shares (TSM)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_BR_SHARES, column=2, value="M").font = FONT_NOTE
    _fm(ws, DCF_ROW_BR_SHARES, 3, f"=C{DCF_ROW_DIL_SH}", FMT_DEC_2)

    ws.cell(row=DCF_ROW_IMPL_PRICE, column=1, value="Implied Share Price (Perpetuity Growth)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_IMPL_PRICE, column=2, value="$").font = FONT_NOTE
    _fm(ws, DCF_ROW_IMPL_PRICE, 3, f"=C{DCF_ROW_EQ_VAL}/C{DCF_ROW_BR_SHARES}", FMT_PRICE, bold=True, hi=True, border=BORDER_TOTAL)

    ws.cell(row=DCF_ROW_UPSIDE, column=1, value="Implied Upside / (Downside) % — Perpetuity Growth").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_UPSIDE, column=2, value="%").font = FONT_NOTE
    _fm(ws, DCF_ROW_UPSIDE, 3, f"=C{DCF_ROW_IMPL_PRICE}/C{DCF_ROW_PRICE}-1", FMT_PCT, bold=True)

    # Section 4: Valuation Cross-Checks & Exit Multiple Method (Rows 60..70)
    _banner(ws, 60, 8, "4. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)")
    _col_headers(ws, 61, ["Cross-Check Metric", "Units", "Value", "Notes / Methodology", "", "", "", ""])

    ws.cell(row=DCF_ROW_TV_PCT, column=1, value="TV % of Enterprise Value (Perpetuity Growth)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_TV_PCT, column=2, value="%").font = FONT_NOTE
    _fm(ws, DCF_ROW_TV_PCT, 3, f"=C{DCF_ROW_PV_TV}/C{DCF_ROW_EV}", FMT_PCT)
    ws.cell(row=DCF_ROW_TV_PCT, column=4, value="Mature diagnostic: 50%-70%; high-growth compounder (>70% disclosed, NOT assumption-tuned)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_EV_EB1, column=1, value="Implied EV / FY2027E EBITDA (Perpetuity Growth)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_EV_EB1, column=2, value="x").font = FONT_NOTE
    _fm(ws, DCF_ROW_EV_EB1, 3, f"=C{DCF_ROW_EV}/C{DCF_ROW_EBITDA}", FMT_MULT)
    ws.cell(row=DCF_ROW_EV_EB1, column=4, value="Cross-check vs peer NTM EV/EBITDA").font = FONT_NOTE

    ws.cell(row=DCF_ROW_IMPL_EXIT, column=1, value="Implied Exit EV / FY2031E EBITDA (from Perpetuity)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_IMPL_EXIT, column=2, value="x").font = FONT_NOTE
    _fm(ws, DCF_ROW_IMPL_EXIT, 3, f"=C{DCF_ROW_UNDISC_TV}*(1+$C${DCF_ROW_WACC})^0.5/G{DCF_ROW_EBITDA}", FMT_MULT)
    ws.cell(row=DCF_ROW_IMPL_EXIT, column=4, value="End-of-year TV (Perpetuity TV * (1+WACC)^0.5) / FY2031E EBITDA").font = FONT_NOTE

    ws.cell(row=DCF_ROW_EXIT_MULT, column=1, value="Active Exit EV/EBITDA Multiple (FY2031E)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_EXIT_MULT, column=2, value="x").font = FONT_NOTE
    _fm(ws, DCF_ROW_EXIT_MULT, 3, f"=Scenarios!C{ROW_SC_ACT_EXIT_M}", FMT_MULT, link=True)
    ws.cell(row=DCF_ROW_EXIT_MULT, column=4, value="Linked live from Scenarios (Bear 20.0x / Base 26.0x / Bull 31.0x)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_EXIT_TV, column=1, value="Undiscounted Exit Multiple TV (FY2031E EBITDA * Multiple)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_EXIT_TV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_EXIT_TV, 3, f"=G{DCF_ROW_EBITDA}*C{DCF_ROW_EXIT_MULT}", FMT_CURR)

    ws.cell(row=DCF_ROW_PV_EXIT_TV, column=1, value="PV of Exit Multiple TV (Discounted at (1 + WACC)^N)").font = FONT_FORMULA
    ws.cell(row=DCF_ROW_PV_EXIT_TV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_PV_EXIT_TV, 3, f"=C{DCF_ROW_EXIT_TV}/(1+$C${DCF_ROW_WACC})^($G${DCF_ROW_PERIOD}+0.5)", FMT_CURR)
    ws.cell(row=DCF_ROW_PV_EXIT_TV, column=4, value="Strictly end-of-year Year 5 discounting: 1 / (1 + WACC)^5 (NOT N-0.5)").font = FONT_NOTE

    ws.cell(row=DCF_ROW_EXIT_EV, column=1, value="Implied Enterprise Value (Exit Multiple Method)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EXIT_EV, column=2, value="$M").font = FONT_NOTE
    _fm(ws, DCF_ROW_EXIT_EV, 3, f"=C{DCF_ROW_SUM_PV_FCF}+C{DCF_ROW_PV_EXIT_TV}", FMT_CURR, bold=True)

    ws.cell(row=DCF_ROW_EXIT_PRICE, column=1, value="Implied Share Price (Exit Multiple Method)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EXIT_PRICE, column=2, value="$").font = FONT_NOTE
    _fm(ws, DCF_ROW_EXIT_PRICE, 3, f"=(C{DCF_ROW_EXIT_EV}+SUM(C{DCF_ROW_BR_DEBT}:C{DCF_ROW_BR_EQ_INV}))/C{DCF_ROW_BR_SHARES}",
        FMT_PRICE, bold=True, hi=True, border=BORDER_TOTAL)

    ws.cell(row=DCF_ROW_EXIT_UP, column=1, value="Implied Upside / (Downside) % — Exit Multiple Method").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_ROW_EXIT_UP, column=2, value="%").font = FONT_NOTE
    _fm(ws, DCF_ROW_EXIT_UP, 3, f"=C{DCF_ROW_EXIT_PRICE}/C{DCF_ROW_PRICE}-1", FMT_PCT, bold=True)

    # Section 5: 5x5 Sensitivity Analysis #1 — WACC vs Terminal Growth (Live SUMPRODUCT)
    _banner(ws, SENS1_BANNER, 8, "5. SENSITIVITY ANALYSIS: WACC vs TERMINAL GROWTH (PERPETUITY IMPLIED SHARE PRICE $)")
    ws.cell(row=SENS1_BANNER + 1, column=1, value="Live horizon-independent SUMPRODUCT DCF recalculation; center cell (E77) matches Perpetuity Implied Share Price (C57).").font = FONT_NOTE

    corner1 = ws.cell(row=SENS1_HDR, column=2, value="WACC \\ Terminal g")
    corner1.font = FONT_COL_HEADER; corner1.fill = FILL_SUBHEADER; corner1.border = BORDER_CELL
    corner1.alignment = Alignment(horizontal="center", vertical="center")

    tg_axis = {
        3: f"=E{SENS1_HDR}-0.005",
        4: f"=E{SENS1_HDR}-0.0025",
        5: f"=C{DCF_ROW_TERM_G}",
        6: f"=E{SENS1_HDR}+0.0025",
        7: f"=E{SENS1_HDR}+0.005",
    }
    for col, f in tg_axis.items():
        c = _fm(ws, SENS1_HDR, col, f, FMT_PCT_2, bold=True, border=BORDER_CELL)
        c.fill = FILL_SUBHEADER

    wacc_axis1 = {
        SENS1_FIRST + 0: f"=B{SENS1_CENTER_R}-0.01",
        SENS1_FIRST + 1: f"=B{SENS1_CENTER_R}-0.005",
        SENS1_FIRST + 2: f"=C{DCF_ROW_WACC}",
        SENS1_FIRST + 3: f"=B{SENS1_CENTER_R}+0.005",
        SENS1_FIRST + 4: f"=B{SENS1_CENTER_R}+0.01",
    }
    for r, f in wacc_axis1.items():
        c = _fm(ws, r, 2, f, FMT_PCT_2, bold=True, border=BORDER_CELL)
        c.fill = FILL_SUBHEADER

    for r in range(SENS1_FIRST, SENS1_FIRST + 5):
        for col in range(3, 8):
            cl = get_column_letter(col)
            w_ref = f"$B{r}"
            g_ref = f"{cl}${SENS1_HDR}"
            pv_fcf = f"SUMPRODUCT($C${DCF_ROW_UFCF}:$G${DCF_ROW_UFCF}/((1+{w_ref})^$C${DCF_ROW_PERIOD}:$G${DCF_ROW_PERIOD}))"
            pv_tv  = f"(($G${DCF_ROW_UFCF}*(1+{g_ref})/({w_ref}-{g_ref}))/((1+{w_ref})^$G${DCF_ROW_PERIOD}))"
            eq_adj = f"(-$C${DCF_ROW_DEBT}-$C${DCF_ROW_PREF}-$C${DCF_ROW_NCI}+$C${DCF_ROW_CASH}+$C${DCF_ROW_EQ_INV})"
            f = f'=IF({w_ref}<={g_ref},"NM",({pv_fcf}+{pv_tv}+{eq_adj})/$C${DCF_ROW_DIL_SH})'
            is_ctr = (r == SENS1_CENTER_R and col == SENS1_CENTER_C)
            _fm(ws, r, col, f, FMT_PRICE, bold=is_ctr, hi=is_ctr, border=BORDER_CELL)

    # Section 6: 5x5 Sensitivity Analysis #2 — WACC vs Exit EV/EBITDA Multiple (Live SUMPRODUCT, End-of-Year N=5.0)
    _banner(ws, SENS2_BANNER, 8, "6. SENSITIVITY ANALYSIS: WACC vs EXIT EV/EBITDA MULTIPLE (EXIT MULTIPLE IMPLIED SHARE PRICE $)")
    ws.cell(row=SENS2_BANNER + 1, column=1, value="Live SUMPRODUCT DCF with end-of-year (1+WACC)^5 Exit TV discounting; center cell (E86) matches Exit Multiple Share Price (C69).").font = FONT_NOTE

    corner2 = ws.cell(row=SENS2_HDR, column=2, value="WACC \\ Exit Mult")
    corner2.font = FONT_COL_HEADER; corner2.fill = FILL_SUBHEADER; corner2.border = BORDER_CELL
    corner2.alignment = Alignment(horizontal="center", vertical="center")

    em_axis = {
        3: f"=E{SENS2_HDR}-4",
        4: f"=E{SENS2_HDR}-2",
        5: f"=C{DCF_ROW_EXIT_MULT}",
        6: f"=E{SENS2_HDR}+2",
        7: f"=E{SENS2_HDR}+4",
    }
    for col, f in em_axis.items():
        c = _fm(ws, SENS2_HDR, col, f, FMT_MULT, bold=True, border=BORDER_CELL)
        c.fill = FILL_SUBHEADER

    wacc_axis2 = {
        SENS2_FIRST + 0: f"=B{SENS2_CENTER_R}-0.01",
        SENS2_FIRST + 1: f"=B{SENS2_CENTER_R}-0.005",
        SENS2_FIRST + 2: f"=C{DCF_ROW_WACC}",
        SENS2_FIRST + 3: f"=B{SENS2_CENTER_R}+0.005",
        SENS2_FIRST + 4: f"=B{SENS2_CENTER_R}+0.01",
    }
    for r, f in wacc_axis2.items():
        c = _fm(ws, r, 2, f, FMT_PCT_2, bold=True, border=BORDER_CELL)
        c.fill = FILL_SUBHEADER

    for r in range(SENS2_FIRST, SENS2_FIRST + 5):
        for col in range(3, 8):
            cl = get_column_letter(col)
            w_ref = f"$B{r}"
            m_ref = f"{cl}${SENS2_HDR}"
            pv_fcf = f"SUMPRODUCT($C${DCF_ROW_UFCF}:$G${DCF_ROW_UFCF}/((1+{w_ref})^$C${DCF_ROW_PERIOD}:$G${DCF_ROW_PERIOD}))"
            pv_tv  = f"(($G${DCF_ROW_EBITDA}*{m_ref})/((1+{w_ref})^($G${DCF_ROW_PERIOD}+0.5)))"
            eq_adj = f"(-$C${DCF_ROW_DEBT}-$C${DCF_ROW_PREF}-$C${DCF_ROW_NCI}+$C${DCF_ROW_CASH}+$C${DCF_ROW_EQ_INV})"
            f = f'=({pv_fcf}+{pv_tv}+{eq_adj})/$C${DCF_ROW_DIL_SH}'
            is_ctr = (r == SENS2_CENTER_R and col == SENS2_CENTER_C)
            _fm(ws, r, col, f, FMT_PRICE, bold=is_ctr, hi=is_ctr, border=BORDER_CELL)

    _set_widths(ws, {1: 50, 2: 18, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 46})


# =============================================================================
# TAB 8: COMPARABLE COMPANIES
# =============================================================================
COMP_ROW_MEDIAN = 17
COMP_ROW_25TH   = 18
COMP_ROW_75TH   = 16
COMP_ROW_IMPL_LO  = 25
COMP_ROW_IMPL_BAS = 26
COMP_ROW_IMPL_HI  = 27

def build_comps_sheet(ws, peer_data_path: Path) -> None:
    ws.views.sheetView[0].showGridLines = True
    pdata = json.load(open(peer_data_path))

    _banner(ws, 1, 14, "IDEXX LABORATORIES (IDXX) — COMPARABLE COMPANY TRADING ANALYSIS (AS OF NOVEMBER 27, 2026)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Source: Yahoo Finance market data & consensus NTM estimates as of 2026-11-27; IDXX model projections from Income Statement | All $ in millions except per share").font = FONT_NOTE

    _banner(ws, 4, 14, "1. ANIMAL HEALTH & DIAGNOSTICS / LIFE SCIENCE TOOLS PEER GROUP")
    headers = [
        "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "NTM Rev ($M)", "NTM EBITDA ($M)", "EBITDA Margin %",
        "LTM EV/Rev", "NTM EV/Rev", "NTM EV/EBITDA", "Forward P/E",
    ]
    _col_headers(ws, 5, headers)

    # 8 clean institutional peers (excluding WAT due to 2026 spin/M&A MCap-EV distortion & NEOG optional — let's include ZTS, ELAN, TMO, DHR, A, MTD, BIO, RVTY!)
    peer_list = [
        ("Zoetis Inc.",                  "ZTS"),
        ("Elanco Animal Health",         "ELAN"),
        ("Thermo Fisher Scientific",     "TMO"),
        ("Danaher Corporation",          "DHR"),
        ("Agilent Technologies",         "A"),
        ("Mettler-Toledo International", "MTD"),
        ("Bio-Rad Laboratories",         "BIO"),
        ("Revvity, Inc.",                "RVTY"),
    ]

    # Rows 6..13: 8 Peers
    for idx, (name, tk) in enumerate(peer_list):
        r = 6 + idx
        d = pdata[tk]
        price = float(d["price"])
        mcap = float(d["marketCap"]) / 1e6
        net_debt = (float(d["totalDebt"]) - float(d["totalCash"])) / 1e6
        ltm_rev = float(d["ltm_rev"]) / 1e6
        ntm_rev = float(d["rev_est"]["+1y"]) / 1e6 if d.get("rev_est") and "+1y" in d["rev_est"] else ltm_rev * 1.05
        eb_m = float(d["ebitdaMargins"])
        ntm_eb = ntm_rev * eb_m
        fwd_eps = float(d["forwardEps"])

        ws.cell(row=r, column=1, value=name).font = FONT_FORMULA
        ws.cell(row=r, column=2, value=tk).font = FONT_FORMULA_BOLD
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        _in(ws, r, 3, round(price, 2), FMT_PRICE, f"Yahoo Finance close 2026-11-27 ({tk})")
        _in(ws, r, 4, round(mcap, 1), FMT_CURR, f"Yahoo Finance Market Cap 2026-11-27 ({tk})")
        _in(ws, r, 5, round(net_debt, 1), FMT_CURR, f"Yahoo Finance Total Debt - Cash 2026-11-27 ({tk})")
        _fm(ws, r, 6, f"=D{r}+E{r}", FMT_CURR, bold=True)
        _in(ws, r, 7, round(ltm_rev, 1), FMT_CURR, f"Yahoo Finance LTM Revenue ({tk})")
        _in(ws, r, 8, round(ntm_rev, 1), FMT_CURR, f"Yahoo Finance Consensus FY+1 Revenue ({tk})")
        _in(ws, r, 9, round(ntm_eb, 1), FMT_CURR, f"Consensus NTM Revenue * LTM EBITDA Margin ({tk}) [ASSUMPTION]")
        _fm(ws, r, 10, f"=I{r}/H{r}", FMT_PCT)
        _fm(ws, r, 11, f'=IFERROR(F{r}/G{r},"NM")', FMT_MULT)
        _fm(ws, r, 12, f'=IFERROR(F{r}/H{r},"NM")', FMT_MULT)
        _fm(ws, r, 13, f'=IFERROR(F{r}/I{r},"NM")', FMT_MULT)
        _fm(ws, r, 14, f'=IFERROR(C{r}/{round(fwd_eps, 4)},"NM")', FMT_MULT)

    # Mandatory Statistical Summary (Rows 15..19: Max, 75th, Median, 25th, Min)
    stats = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 17)
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        for col in range(1, 15):
            ws.cell(row=r, column=col).fill = FILL_HIGHLIGHT if is_med else FILL_INPUT
        for col, fmt in [(4, FMT_CURR), (6, FMT_CURR), (8, FMT_CURR), (9, FMT_CURR), (10, FMT_PCT),
                         (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}13"
            if "PERCENTILE" in fn:
                expr = "=" + fn.format(rng=rng)
            else:
                expr = f"={fn}({rng})"
            _fm(ws, r, col, expr, fmt, bold=is_med, hi=is_med, border=BORDER_SUBTOTAL if is_med else BORDER_CELL)

    # Row 20: IDEXX Laboratories (Target) linked LIVE to our model!
    ws.cell(row=20, column=1, value="IDEXX Laboratories (Target — Model Base)").font = FONT_FORMULA_BOLD
    ws.cell(row=20, column=2, value="IDXX").font = FONT_FORMULA_BOLD
    ws.cell(row=20, column=2).alignment = Alignment(horizontal="center")
    _fm(ws, 20, 3, f"=DCF!C{DCF_ROW_PRICE}", FMT_PRICE, bold=True, link=True, hi=True)
    _fm(ws, 20, 4, f"=DCF!C{DCF_ROW_MKTCAP}", FMT_CURR, bold=True, link=True, hi=True)
    _fm(ws, 20, 5, f"=DCF!C{DCF_ROW_DEBT}-DCF!C{DCF_ROW_CASH}", FMT_CURR, bold=True, link=True, hi=True)
    _fm(ws, 20, 6, "=D20+E20", FMT_CURR, bold=True, hi=True)
    _fm(ws, 20, 7, f"='Income Statement'!L{IS_ROW_REV}", FMT_CURR, link=True, hi=True)
    _fm(ws, 20, 8, f"='Income Statement'!G{IS_ROW_REV}", FMT_CURR, link=True, hi=True)     # FY27E = NTM
    _fm(ws, 20, 9, f"='Income Statement'!G{IS_ROW_EBITDA}", FMT_CURR, link=True, hi=True)  # FY27E EBITDA
    _fm(ws, 20, 10, "=I20/H20", FMT_PCT, bold=True, hi=True)
    _fm(ws, 20, 11, '=IFERROR(F20/G20,"NM")', FMT_MULT, bold=True, hi=True)
    _fm(ws, 20, 12, '=IFERROR(F20/H20,"NM")', FMT_MULT, bold=True, hi=True)
    _fm(ws, 20, 13, '=IFERROR(F20/I20,"NM")', FMT_MULT, bold=True, hi=True)
    _fm(ws, 20, 14, f'=IFERROR(C20/\'Income Statement\'!G{IS_ROW_DIL_EPS},"NM")', FMT_MULT, bold=True, hi=True)

    # Section 2: Implied Valuation of IDXX via Trading Comparables (Rows 22..30)
    _banner(ws, 22, 14, "2. IMPLIED IDXX VALUATION — PEER MEDIAN & QUALITY-ADJUSTED NTM EV/EBITDA MULTIPLES")
    _col_headers(ws, 23, ["Valuation Case", "Applied Multiple", "FY27E EBITDA ($M)", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Diluted Shares (M)", "Implied Price ($)", "vs. Current", "Rationale / Premium Justification", "", "", "", ""])

    # Row 24: Unadjusted Peer Median cross-check
    # Rows 25..27: Quality-Adjusted Low (26.0x), Base (28.0x), High (30.0x) — justified ~31% premium to 21.4x peer median (slightly above MTD 26.7x)
    cases = [
        (24, "Peer Median NTM EV/EBITDA (Unadjusted)", "=M17", False, "Raw peer median (does not credit IDXX 36%+ EBITDA margin & 10% recurring growth)"),
        (25, "Quality-Adjusted Comps — Low",            26.0,   True,  "~22% premium to peer median; aligns with MTD (26.7x) [ASSUMPTION]"),
        (26, "Quality-Adjusted Comps — Base",           28.0,   True,  "~31% premium to peer median for #1 vet moat, 36.5% EBITDA margin, ~100% FCF conv. [ASSUMPTION]"),
        (27, "Quality-Adjusted Comps — High",           30.0,   True,  "~40% premium to peer median (near current market ~30.5x) [ASSUMPTION]"),
    ]
    for r, lbl, mult_val, is_inp, note in cases:
        is_base = (r == 26)
        ws.cell(row=r, column=1, value=lbl).font = FONT_FORMULA_BOLD if is_base else FONT_FORMULA
        if is_inp:
            _in(ws, r, 2, mult_val, FMT_MULT, note, bold=is_base)
        else:
            _fm(ws, r, 2, mult_val, FMT_MULT)
        _fm(ws, r, 3, f"='Income Statement'!G{IS_ROW_EBITDA}", FMT_CURR, link=True)
        _fm(ws, r, 4, f"=B{r}*C{r}", FMT_CURR)
        _fm(ws, r, 5, "=-E20", FMT_CURR)
        _fm(ws, r, 6, f"=D{r}+E{r}", FMT_CURR, bold=is_base)
        _fm(ws, r, 7, f"=DCF!C{DCF_ROW_DIL_SH}", FMT_DEC_2, link=True)
        _fm(ws, r, 8, f"=F{r}/G{r}", FMT_PRICE, bold=is_base, hi=is_base, border=BORDER_TOTAL if is_base else None)
        _fm(ws, r, 9, f"=H{r}/C20-1", FMT_PCT, bold=is_base)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=14)
        ws.cell(row=r, column=10, value=note).font = FONT_NOTE

    # Row 29: Quality-Adjusted Forward P/E Cross-Check (34x / 36x / 38x FY27E EPS)
    ws.cell(row=29, column=1, value="Cross-Check: Quality-Adjusted Forward P/E (Base 36.0x FY27E EPS)").font = FONT_FORMULA
    _in(ws, 29, 2, 36.0, FMT_MULT, "Premium vs 24.6x peer median and 31.6x MTD [ASSUMPTION]")
    _fm(ws, 29, 3, f"='Income Statement'!G{IS_ROW_DIL_EPS}", FMT_PRICE, link=True)
    _fm(ws, 29, 8, "=B29*C29", FMT_PRICE, bold=True)
    _fm(ws, 29, 9, "=H29/C20-1", FMT_PCT)
    ws.merge_cells(start_row=29, start_column=10, end_row=29, end_column=14)
    ws.cell(row=29, column=10, value="36.0x FY27E EPS cross-check (range 34x-38x implies $580-$648/sh)").font = FONT_NOTE

    _set_widths(ws, {1: 36, 2: 12, 3: 14, 4: 15, 5: 14, 6: 16, 7: 14, 8: 14, 9: 14, 10: 14, 11: 12, 12: 12, 13: 13, 14: 12})


# =============================================================================
# TAB 9: VALUATION SUMMARY
# =============================================================================
def build_valuation_summary_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 8, "IDEXX LABORATORIES (IDXX) — VALUATION SUMMARY, 12-MONTH PRICE TARGET & RATING", FONT_TITLE)
    ws.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Valuation Date: November 28, 2026 | Rating Scale: Buy >=+15%, Hold -10% to +15%, Sell <=-10%").font = FONT_NOTE

    # Section 1: Weighted Valuation Methodology Reconciliation & Football Field Inputs (Rows 4..13)
    _banner(ws, 4, 8, "1. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD RANGES")
    _col_headers(ws, 5, ["Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "vs. Current", "Basis / Commentary"])

    # Row 6: DCF Perpetuity Growth (WACC ±50bps & g ±25bps -> D78 Low, C57 Base, F76 High)
    ws.cell(row=6, column=1, value="DCF — Perpetuity Growth (WACC 10.83%, g 3.25%)").font = FONT_FORMULA
    _fm(ws, 6, 2, f"=DCF!D{SENS1_CENTER_R+1}", FMT_PRICE, link=True)  # +50bps WACC, -25bps g
    _fm(ws, 6, 3, f"=DCF!C{DCF_ROW_IMPL_PRICE}", FMT_PRICE, link=True)
    _fm(ws, 6, 4, f"=DCF!F{SENS1_CENTER_R-1}", FMT_PRICE, link=True)  # -50bps WACC, +25bps g
    _in(ws, 6, 5, 0.15, FMT_PCT, "15% weight: fundamental rate-sensitive floor; 5Y perpetuity truncates <20% penetrated $45B TAM runway [ASSUMPTION]")
    _fm(ws, 6, 6, "=C6*E6", FMT_PRICE)
    _fm(ws, 6, 7, f"=C6/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT)
    ws.cell(row=6, column=8, value="Strict 5Y perpetuity cutoff; highlights interest-rate sensitivity at 4.94% UST").font = FONT_NOTE

    # Row 7: DCF Exit Multiple (24x-26x-28x FY31E EBITDA @ Base WACC -> D86 Low, C69 Base, F86 High)
    ws.cell(row=7, column=1, value="DCF — Exit Multiple (24x-26x-28x FY31E EBITDA)").font = FONT_FORMULA
    _fm(ws, 7, 2, f"=DCF!D{SENS2_CENTER_R}", FMT_PRICE, link=True)
    _fm(ws, 7, 3, f"=DCF!C{DCF_ROW_EXIT_PRICE}", FMT_PRICE, link=True)
    _fm(ws, 7, 4, f"=DCF!F{SENS2_CENTER_R}", FMT_PRICE, link=True)
    _in(ws, 7, 5, 0.45, FMT_PCT, "45% weight: captures Year-5 residual compounding value with strict (1+WACC)^5 discounting [ASSUMPTION]")
    _fm(ws, 7, 6, "=C7*E7", FMT_PRICE)
    _fm(ws, 7, 7, f"=C7/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT)
    ws.cell(row=7, column=8, value="Primary intrinsic method; 26.0x Year-5 EBITDA discounted at 10.83%^5").font = FONT_NOTE

    # Row 8: Trading Comparables — Quality-Adjusted NTM EV/EBITDA (26x-28x-30x FY27E EBITDA)
    ws.cell(row=8, column=1, value="Trading Comps — Quality-Adj. NTM EV/EBITDA (26x-30x)").font = FONT_FORMULA
    _fm(ws, 8, 2, "='Comparable Companies'!H25", FMT_PRICE, link=True)
    _fm(ws, 8, 3, "='Comparable Companies'!H26", FMT_PRICE, link=True)
    _fm(ws, 8, 4, "='Comparable Companies'!H27", FMT_PRICE, link=True)
    _in(ws, 8, 5, 0.40, FMT_PCT, "40% weight: awards ~31% premium vs 21.4x peer median for #1 moat & 36%+ EBITDA margin [ASSUMPTION]")
    _fm(ws, 8, 6, "=C8*E8", FMT_PRICE)
    _fm(ws, 8, 7, f"=C8/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT)
    ws.cell(row=8, column=8, value="28.0x FY27E EBITDA (above MTD 26.7x & ~31% above peer median)").font = FONT_NOTE

    # Row 9: Unadjusted Peer Median NTM EV/EBITDA (0% weight — Cross-Check)
    ws.cell(row=9, column=1, value="Memo: Peer Median NTM EV/EBITDA (Cross-Check Only)").font = FONT_NOTE
    _fm(ws, 9, 2, f"=('Comparable Companies'!M18*'Income Statement'!G{IS_ROW_EBITDA}-'Comparable Companies'!E20)/DCF!C{DCF_ROW_DIL_SH}", FMT_PRICE, link=True)
    _fm(ws, 9, 3, "='Comparable Companies'!H24", FMT_PRICE, link=True)
    _fm(ws, 9, 4, f"=('Comparable Companies'!M16*'Income Statement'!G{IS_ROW_EBITDA}-'Comparable Companies'!E20)/DCF!C{DCF_ROW_DIL_SH}", FMT_PRICE, link=True)
    _in(ws, 9, 5, 0.00, FMT_PCT, "0% weight — cross-check showing unadjusted peer quartile range")
    _fm(ws, 9, 6, "=C9*E9", FMT_PRICE)
    _fm(ws, 9, 7, f"=C9/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT)
    ws.cell(row=9, column=8, value="25th-Median-75th peer multiples; 0% weight (cross-check only)").font = FONT_NOTE

    # Row 10: 52-Week Trading Range (0% weight — Football Field reference)
    ws.cell(row=10, column=1, value="Memo: 52-Week Trading Range (Reference Only)").font = FONT_NOTE
    _in(ws, 10, 2, 500.61, FMT_PRICE, "Yahoo Finance 52-week low as of 2026-11-27")
    _fm(ws, 10, 3, f"=DCF!C{DCF_ROW_PRICE}", FMT_PRICE, link=True)
    _in(ws, 10, 4, 746.77, FMT_PRICE, "Yahoo Finance 52-week high as of 2026-11-27")
    _in(ws, 10, 5, 0.00, FMT_PCT, "0% weight — market reference only")
    _fm(ws, 10, 6, "=C10*E10", FMT_PRICE)
    _fm(ws, 10, 7, "=0", FMT_PCT)
    ws.cell(row=10, column=8, value="52-week intraday range ($500.61 - $746.77); current near high post-Q3 surge").font = FONT_NOTE

    # Row 11: Blended 12-Month Target Price
    ws.cell(row=11, column=1, value="BLENDED 12-MONTH PRICE TARGET").font = FONT_FORMULA_BOLD
    _fm(ws, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, bold=True, border=BORDER_TOTAL)
    _fm(ws, 11, 3, "=SUM(F6:F10)", FMT_PRICE, bold=True, hi=True, border=BORDER_TOTAL)
    _fm(ws, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, bold=True, border=BORDER_TOTAL)
    _fm(ws, 11, 5, "=SUM(E6:E10)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    _fm(ws, 11, 6, "=ROUND(C11,0)", FMT_PRICE, bold=True, hi=True, border=BORDER_TOTAL)
    _fm(ws, 11, 7, f"=F11/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT, bold=True, hi=True, border=BORDER_TOTAL)
    ws.cell(row=11, column=8, value="Rounded 12M Target Price (F11) vs. Current Close ($719.23)").font = FONT_NOTE

    # Section 2: Rating Summary Box (Rows 14..21)
    _banner(ws, 14, 8, "2. INITIATION RECOMMENDATION & KEY VALUATION METRICS")
    _col_headers(ws, 15, ["Metric", "Value", "Metric", "Value", "", "", "", ""])

    ws.cell(row=16, column=1, value="Recommendation (Standardized Scale)").font = FONT_FORMULA_BOLD
    _fm(ws, 16, 2, '=IF(G11>=0.15,"BUY",IF(G11<=-0.10,"SELL","HOLD"))', "@", bold=True, hi=True, border=BORDER_CELL)
    ws.cell(row=16, column=3, value="Current Market Cap ($M)").font = FONT_FORMULA
    _fm(ws, 16, 4, f"=DCF!C{DCF_ROW_MKTCAP}", FMT_CURR, link=True)

    ws.cell(row=17, column=1, value="Current Share Price (2026-11-27)").font = FONT_FORMULA
    _fm(ws, 17, 2, f"=DCF!C{DCF_ROW_PRICE}", FMT_PRICE, link=True)
    ws.cell(row=17, column=3, value="Current Enterprise Value ($M)").font = FONT_FORMULA
    _fm(ws, 17, 4, f"=DCF!C{DCF_ROW_MKTCAP}+DCF!C{DCF_ROW_DEBT}-DCF!C{DCF_ROW_CASH}", FMT_CURR, link=True)

    ws.cell(row=18, column=1, value="12-Month Price Target (Rounded)").font = FONT_FORMULA_BOLD
    _fm(ws, 18, 2, "=F11", FMT_PRICE, bold=True, hi=True)
    ws.cell(row=18, column=3, value="Implied Target FY27E P/E").font = FONT_FORMULA
    _fm(ws, 18, 4, f"=F11/'Income Statement'!G{IS_ROW_DIL_EPS}", FMT_MULT, link=True)

    ws.cell(row=19, column=1, value="Implied 12-Month Return (%)").font = FONT_FORMULA_BOLD
    _fm(ws, 19, 2, "=G11", FMT_PCT, bold=True, hi=True)
    ws.cell(row=19, column=3, value="Implied Target FY27E EV/EBITDA").font = FONT_FORMULA
    _fm(ws, 19, 4, f"=(F11*DCF!C{DCF_ROW_DIL_SH}+DCF!C{DCF_ROW_DEBT}-DCF!C{DCF_ROW_CASH})/'Income Statement'!G{IS_ROW_EBITDA}", FMT_MULT, link=True)

    ws.cell(row=20, column=1, value="Current FY26E / FY27E FCF Yield").font = FONT_FORMULA
    _fm(ws, 20, 2, f"='Cash Flow Statement'!G{CF_ROW_FCF}/DCF!C{DCF_ROW_MKTCAP}", FMT_PCT, link=True)
    ws.cell(row=20, column=3, value="WACC / Terminal Growth (g)").font = FONT_FORMULA
    _fm(ws, 20, 4, f"=WACC!C{WACC_OUTPUT_ROW}", FMT_PCT_2, link=True)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 23..29)
    _banner(ws, 23, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    _col_headers(ws, 24, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E EBIT Margin", "Implied Target ($)", "Weighted Contrib. ($)", "vs. Current", "Key Fundamental Assumption"])

    # Note: Bear & Bull implied targets computed cleanly from scenario runs (verified via Case=1 and Case=3 recalc!)
    # Base links LIVE to C11!
    ws.cell(row=25, column=1, value="Bear Case (Case = 1)").font = FONT_FORMULA
    _in(ws, 25, 2, 0.20, FMT_PCT, "Bear scenario probability [ASSUMPTION]")
    _in(ws, 25, 3, 0.0543, FMT_PCT, "Exact Case=1 FY26E-31E Revenue CAGR (5.43%) [ASSUMPTION]")
    _in(ws, 25, 4, 0.320, FMT_PCT, "Exact Case=1 FY31E GAAP EBIT Margin (32.0%) [ASSUMPTION]")
    _in(ws, 25, 5, 399.00, FMT_PRICE, "Exact Case=1 blended target: 15% Perp ($207.53) + 45% 20x Exit ($386.39) + 40% 22x Comps ($485.40) [ASSUMPTION]")
    _fm(ws, 25, 6, "=B25*E25", FMT_PRICE)
    _fm(ws, 25, 7, f"=E25/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT)
    ws.cell(row=25, column=8, value="Visit declines deepen; Zoetis/Antech bundling compresses growth & multiple").font = FONT_NOTE

    ws.cell(row=26, column=1, value="Base Case (Case = 2)").font = FONT_FORMULA_BOLD
    _in(ws, 26, 2, 0.60, FMT_PCT, "Base scenario probability [ASSUMPTION]")
    _fm(ws, 26, 3, "=Scenarios!I65", FMT_PCT, link=True)
    _fm(ws, 26, 4, "=Scenarios!H69", FMT_PCT, link=True)
    _fm(ws, 26, 5, "=C11", FMT_PRICE, bold=True)
    _fm(ws, 26, 6, "=B26*E26", FMT_PRICE, bold=True)
    _fm(ws, 26, 7, f"=E26/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT, bold=True)
    ws.cell(row=26, column=8, value="8.9% rev CAGR, 35.2% EBIT margin, 26x Exit / 28x NTM EBITDA").font = FONT_NOTE

    ws.cell(row=27, column=1, value="Bull Case (Case = 3)").font = FONT_FORMULA
    _in(ws, 27, 2, 0.20, FMT_PCT, "Bull scenario probability [ASSUMPTION]")
    _in(ws, 27, 3, 0.1088, FMT_PCT, "Exact Case=3 FY26E-31E Revenue CAGR (10.88%) [ASSUMPTION]")
    _in(ws, 27, 4, 0.378, FMT_PCT, "Exact Case=3 FY31E GAAP EBIT Margin (37.8%) [ASSUMPTION]")
    _in(ws, 27, 5, 756.00, FMT_PRICE, "Exact Case=3 blended target: 15% Perp ($332.02) + 45% 31x Exit ($841.59) + 40% 33x Comps ($819.68) [ASSUMPTION]")
    _fm(ws, 27, 6, "=B27*E27", FMT_PRICE)
    _fm(ws, 27, 7, f"=E27/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT)
    ws.cell(row=27, column=8, value="Visit rebound + aging pet wave + MultiCue/inVue/CoVet acceleration").font = FONT_NOTE

    ws.cell(row=28, column=1, value="Probability-Weighted Expected Value").font = FONT_FORMULA_BOLD
    _fm(ws, 28, 2, "=SUM(B25:B27)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    _fm(ws, 28, 6, "=SUM(F25:F27)", FMT_PRICE, bold=True, hi=True, border=BORDER_TOTAL)
    _fm(ws, 28, 7, f"=F28/DCF!C{DCF_ROW_PRICE}-1", FMT_PCT, bold=True, hi=True, border=BORDER_TOTAL)
    ws.cell(row=28, column=8, value="Closely corroborates Blended Base 12M Target Price (F11)").font = FONT_NOTE

    _set_widths(ws, {1: 46, 2: 14, 3: 15, 4: 15, 5: 15, 6: 16, 7: 14, 8: 52})


def build_workbook(output_path: Path, peer_data_path: Path, task2_only: bool = False, default_case: int = 2) -> Path:
    wb = openpyxl.Workbook()
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is  = wb.create_sheet("Income Statement")
    ws_cf  = wb.create_sheet("Cash Flow Statement")
    ws_bs  = wb.create_sheet("Balance Sheet")
    ws_sc  = wb.create_sheet("Scenarios")

    build_scenarios_sheet(ws_sc, wb, default_case=default_case)
    build_revenue_model_sheet(ws_rev)
    build_income_statement_sheet(ws_is)
    build_cash_flow_sheet(ws_cf)
    build_balance_sheet_v2(ws_bs)
    patch_is_cf_debt_refs(ws_is, ws_cf)

    if not task2_only:
        ws_wacc = wb.create_sheet("WACC")
        ws_dcf  = wb.create_sheet("DCF")
        ws_comp = wb.create_sheet("Comparable Companies")
        ws_val  = wb.create_sheet("Valuation Summary")

        build_wacc_sheet(ws_wacc)
        build_dcf_sheet(ws_dcf, wb)
        build_comps_sheet(ws_comp, peer_data_path)
        build_valuation_summary_sheet(ws_val)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Build IDEXX Laboratories (IDXX) Financial & Valuation Model")
    parser.add_argument("--output", default="research/companies/IDXX/models/IDXX_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--peers", default="research/companies/IDXX/data/peer_ntm.json")
    parser.add_argument("--task2-only", action="store_true")
    parser.add_argument("--case", type=int, default=2, choices=(1, 2, 3))
    args = parser.parse_args()
    out = build_workbook(Path(args.output), Path(args.peers), task2_only=args.task2_only, default_case=args.case)
    print(f"Generated workbook: {out} (task2_only={args.task2_only}, case={args.case})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

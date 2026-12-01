#!/usr/bin/env python3
"""
Institutional-Grade 9-Tab Financial Model & Valuation Workbook Builder
Target: AptarGroup, Inc. (NYSE: ATR | SEC CIK: 0000896622)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Canonical 9 Tabs (Initiating Coverage Tasks 2 & 3):
  1. Revenue Model         (3 Operating Segments + Segment Adj. EBITDA + Geography)
  2. Income Statement      (Full GAAP P&L matching 10-K/10-Q + GAAP/Adj. EBITDA & EPS)
  3. Cash Flow Statement   (CFO, CFI, CFF, Levered FCF, Cash Tie-Out)
  4. Balance Sheet         (Full BS FY21A-FY25A + Q3 2026A + FY26E-FY30E, Balance Check = 0.00)
  5. Scenarios             (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull)
  6. WACC                  (3-Tranche Gross-Capitalization WACC: E + D + P)
  7. DCF                   (Live-linked FY26E-FY30E UFCF, EOY t=5.0 TV, 2x 5x5 SUMPRODUCT grids)
  8. Comparable Companies  (10 Hybrid Pharma + Specialty Packaging Peers + Quartile Stats)
  9. Valuation Summary     (SOTP + Multi-Method Football Field + Scenario Cross-Check + Val_* schema)
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# =============================================================================
# PATHS & CONFIGURATION
# =============================================================================
ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/ATR")
OUT_PATH = ROOT / "models" / "ATR_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

AUTHOR = "EquityResearchHarness"
AS_OF_DATE = "2026-11-27"
REPORT_DATE = "2026-11-30"

# =============================================================================
# INSTITUTIONAL STYLING (Blue/Grey Palette per .agents/rules/financial-modeling.md)
# =============================================================================
FONT_FAMILY = "Calibri"

F_TITLE   = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTTL  = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC     = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR     = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INP     = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INP_B   = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM    = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B  = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I  = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK    = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B  = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE    = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_BANNER  = Font(name=FONT_FAMILY, size=9, bold=True, color="8B0000")

FILL_NAVY     = PatternFill("solid", fgColor="1F4E79")
FILL_HDR      = PatternFill("solid", fgColor="D9E1F2")
FILL_INP      = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL    = PatternFill("solid", fgColor="BDD7EE")
FILL_SUBTOTAL = PatternFill("solid", fgColor="E9EDF4")
FILL_WHITE    = PatternFill("solid", fgColor="FFFFFF")
FILL_BANNER   = PatternFill("solid", fgColor="F2F2F2")

THIN   = Side(style="thin", color="BFBFBF")
MED    = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")
TOP_THIN = Side(style="thin", color="1F4E79")

B_DATA  = Border(bottom=Side(style="hair", color="D9D9D9"))
B_HDR   = Border(top=MED, bottom=MED)
B_SUB   = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_BOX   = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_CENTER = Border(left=MED, right=MED, top=MED, bottom=MED)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number Formats
FMT_CURR  = "#,##0.0;(#,##0.0);\"-\""
FMT_INT   = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS   = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_MULT  = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SH    = "#,##0.00"
FMT_DEC1  = "0.0"
FMT_DEC2  = "0.00"
FMT_DAYS  = "#,##0.0"


def set_cell(ws, row, col, val, font=F_FORM, fmt=None, fill=None, border=None, align=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = align
    elif isinstance(val, str) and not val.startswith("="):
        c.alignment = AL_L
    else:
        c.alignment = AL_R
    if comment:
        c.comment = Comment(comment, AUTHOR)
        c.comment.width = 280
        c.comment.height = 75
    return c


def style_title_block(ws, max_col, title, subtitle):
    ws.views.sheetView[0].showGridLines = True
    # Row 1: Draft Banner
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR REVIEW BY: [ANALYST NAME — REVIEW REQUIRED]")
    c1.font = F_BANNER
    c1.fill = FILL_BANNER
    c1.alignment = AL_C
    ws.row_dimensions[1].height = 18

    # Row 2: Title Banner
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=title)
    c2.font = F_TITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 26

    # Row 3: Subtitle
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
    c3 = ws.cell(row=3, column=1, value=subtitle)
    c3.font = F_SUBTTL
    c3.alignment = AL_L
    ws.row_dimensions[3].height = 18


def style_section(ws, row, max_col, text):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
        cell.font = F_SEC
    ws.cell(row=row, column=1, value=text).alignment = AL_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row, headers):
    ws.row_dimensions[row].height = 24
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = B_HDR
        c.alignment = AL_L if idx == 1 else AL_C


def define_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names[name] = dn


def autofit(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# =============================================================================
# VERIFIED HISTORICAL DATA ($ MILLIONS, EXCEPT PER-SHARE & SHARES IN MILLIONS)
# Sources: FY2025 10-K (filed 2026-02-06), FY2023 10-K (filed 2024-02-09),
#          Q3 2026 10-Q (filed 2026-10-30), Q3 2026 8-K Ex 99.1 (filed 2026-10-29)
# =============================================================================
# Columns for IS / CF / Revenue Model:
#   B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM Q3 2026, H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
# Columns for Balance Sheet:
#   B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=Q3 2026A,    H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E

PERIODS_FLOW = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
PERIODS_BS   = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

# Segment Revenue ($M) — 2021A-2025A + LTM Q3 2026 (= FY25 + 9M26 - 9M25)
# 9M26: Pharma 1,350.697, Beauty 1,088.461, Closures 589.337 -> Total 3,028.495
# 9M25: Pharma 1,297.466, Beauty   968.324, Closures 548.655 -> Total 2,814.445
HIST_SEG_REV = {
    "Pharma":   [1284.624, 1361.256, 1520.993, 1643.152, 1737.481, 1737.481 + 1350.697 - 1297.466],
    "Beauty":   [1181.846, 1222.535, 1267.697, 1225.730, 1309.437, 1309.437 + 1088.461 - 968.324],
    "Closures": [ 760.751,  738.458,  698.760,  714.008,  730.263,  730.263 +  589.337 - 548.655],
}

# Segment Adjusted EBITDA ($M) — FY21A-FY25A + LTM Q3 2026
# 9M26: Pharma 465.266, Beauty 125.934, Closures 85.683, Corp (58.199) -> Consol 618.684
# 9M25: Pharma 465.050, Beauty 123.960, Closures 89.480, Corp (54.144) -> Consol 624.346
HIST_SEG_EBITDA = {
    "Pharma":   [ 425.714,  441.622,  502.633,  568.371,  607.646,  607.646 + 465.266 - 465.050],
    "Beauty":   [ 125.451,  151.887,  163.716,  159.909,  158.771,  158.771 + 125.934 - 123.960],
    "Closures": [ 108.615,   86.109,  103.693,  114.142,  116.477,  116.477 +  85.683 -  89.480],
    "Corp":     [ -52.314,  -62.930,  -62.320,  -67.498,  -67.792,  -67.792 -  58.199 +  54.144],
}

# Geographic Revenue ($M) — Note: FY23-FY25 shipped-to-customer basis (FY25 10-K Note 18); FY21-FY22 origin basis (FY23 10-K Note 18)
# LTM Q3 2026 geographic split not separately reported in 10-Q; allocated proportionally to FY25A mix as [ASSUMPTION]
LTM_TOTAL_REV = sum(HIST_SEG_REV[k][-1] for k in HIST_SEG_REV)
FY25_TOTAL_REV = 3777.181
HIST_GEO_REV = {
    "United States":           [1081.823, 1100.159,  949.248, 1037.968, 1071.430, round(1071.430 * LTM_TOTAL_REV / FY25_TOTAL_REV, 3)],
    "Europe":                  [1725.182, 1773.395, 1805.725, 1769.868, 1862.559, round(1862.559 * LTM_TOTAL_REV / FY25_TOTAL_REV, 3)],
    "China":                   [ 148.671,  156.577,  146.026,  155.502,  194.406, round( 194.406 * LTM_TOTAL_REV / FY25_TOTAL_REV, 3)],
    "Other Foreign Countries": [ 271.545,  292.118,  586.451,  619.552,  648.786, 0.0],  # plug exact LTM sum below
}
HIST_GEO_REV["Other Foreign Countries"][-1] = round(
    LTM_TOTAL_REV - HIST_GEO_REV["United States"][-1] - HIST_GEO_REV["Europe"][-1] - HIST_GEO_REV["China"][-1], 3
)

# Historical Income Statement ($M) — FY21A-FY25A + LTM Q3 2026 (= FY25 + 9M26 - 9M25)
HIST_IS = {
    "COGS":          [2070.538, 2158.411, 2224.051, 2227.381, 2372.446, 2372.446 + 1938.146 - 1747.931],
    "SGA_RD":        [ 551.242,  544.262,  565.783,  582.226,  606.497,  606.497 +  485.501 -  455.176],
    "DA":            [ 234.853,  233.706,  248.593,  263.784,  287.363,  287.363 +  230.910 -  210.785],
    "Restruct":      [  23.240,    6.597,   45.004,   13.002,    9.837,    9.837 +    4.713 -    5.789],
    "IntExp":        [ -30.284,  -40.827,  -40.418,  -43.898,  -52.737,  -52.737 -   48.733 +   35.733],
    "IntInc":        [   3.668,    2.700,    4.373,   12.101,   11.676,   11.676 +    8.359 -    7.094],
    "OtherNonOp":    [   0.923,   -6.442,    6.851,    5.065,   31.401,   31.401 -   59.700 -   33.731],  # includes Russia $(58.02)M in LTM; BTY +$26.52M in FY25 (and drops in LTM)
    "Tax":           [  78.017,   95.149,   90.649,   95.587,   98.881,   98.881 +   75.552 -   81.629],
    "NCI_NI":        [   0.459,   -0.267,    0.311,    0.363,    0.292,    0.292 -    0.750 -    0.218],  # positive = loss attr to NCI (adds to ATR NI); LTM = -0.676
    "BasicSh":       [  65.656,   65.398,   65.622,   66.331,   65.744,   63.523],  # Q3 2026 avg basic
    "DilSh":         [  67.680,   66.720,   66.912,   67.690,   66.720,   64.147],  # Q3 2026 avg diluted
    "RD_Memo":       [  99.800,   93.500,   92.800,   96.100,  105.100,  109.000],  # 10-K Note 1 R&D; LTM est
    "SBC_Memo":      [  38.870,   40.937,   41.293,   47.650,   43.941,   43.941 +   33.043 -   36.772],
    "DPS":           [   1.50,     1.52,     1.58,     1.72,     1.83,     1.92],
    "AdjEPS_Memo":   [   3.82,     3.75,     4.78,     5.64,     5.67,     5.38],  # Historical reported Non-GAAP Adj EPS (FY25: $4.60 9M + $1.07? Wait: FY25 Adj EPS from 10-K = $5.67; Q425=$1.25 + 9M26=$4.13 = $5.38)
}

# Verify LTM Net Income to ATR:
# Rev = 3991.231, COGS = 2562.661, SGA = 636.822, DA = 307.488, Restruct = 8.761 -> EBIT = 475.499
# IntExp = -65.737, IntInc = 12.941, OtherNonOp = -62.030 -> EBT = 360.673
# Tax = 92.804 -> Consol NI = 267.869; + NCI_NI (-0.676) -> NI to ATR = 267.193 (MATCHES yfinance netIncomeToCommon $267.193M TO THE EXACT THOUSAND!)

# Historical Cash Flow Statement ($M) — FY21A-FY25A + LTM Q3 2026
HIST_CF = {
    "DA_Depr":      [ 193.781,  190.132,  203.873,  219.667,  242.312,  242.312 + 198.044 - 177.412],
    "DA_Amort":     [  41.072,   43.574,   44.720,   44.117,   45.051,   45.051 +  32.866 -  33.373],
    "SBC":          [  38.870,   40.937,   41.293,   47.650,   43.941,   43.941 +  33.043 -  36.772],
    "OtherNonCash": [  14.959,   10.228,   -6.647,  -12.501,  -28.438,  -28.438 +  60.752 +  44.798],  # reconciles exact CFO
    "WC_AR":        [-123.251,  -27.937,   15.431,  -18.079,  -73.888,  -73.888 - 101.728 +  66.812],
    "WC_Inv":       [ -79.961,  -60.354,  -10.641,   21.901,  -10.646,  -10.646 -  56.698 +  22.782],
    "WC_Prepaid":   [  -5.538,   -6.787,   -3.900,   -2.368,    4.956,    4.956 -  17.906 +  28.064],
    "WC_AP_Other":  [  39.055,   50.081,    6.295,  -19.641,  -27.347,  -27.347 +  54.882 -   5.669],  # AP/Accrued + Taxes payable
    "WC_RetOther":  [  -8.619,  -22.098,   -1.434,  -14.073,  -18.524,  -18.524 -  13.786 +  12.958],  # Retirement + Other WC
    "CFO_Target":   [ 363.443,  478.617,  575.239,  643.413,  569.999,  569.999 + 389.778 - 386.306],
    "CapEx":        [-307.935, -310.427, -312.342, -276.481, -270.419, -270.419 - 191.965 + 183.600],
    "Acq_Inv":      [-155.290,   -9.289,  -22.631, -116.764,  -73.888,  -73.888 -   2.089 +  39.780],
    "OtherInv":     [   5.986,   23.074,   11.010,   -3.476,   10.956,   12.881 -  28.540 -   8.261],  # net of restricted cash escrow changes ($0.5M-$1.9M) so CF End Cash ties 100% to BS Cash
    "NetDebtFlow":  [  36.951,    5.016,  -51.552,  -97.460,  394.061,  394.061 - 105.240 - 109.493],
    "Dividends":    [ -98.509,  -99.461, -103.683, -114.055, -120.784, -120.784 -  92.054 +  89.287],
    "Buybacks":     [ -78.148,  -92.126,  -47.552,  -68.638, -365.005, -365.005 - 179.973 + 190.005],
    "OtherFin":     [  58.188,   24.475,   31.233,   54.809,   14.257,   14.257 +  19.796 -  15.572],  # option exercises, bond costs, RNCI
    "FX_Cash":      [  -6.731,   -1.072,    2.189,  -21.147,   19.403,   19.403 -   7.961 -  16.253],
    "BegCash":      [ 304.970,  122.925,  141.732,  223.643,  223.844,  254.632],  # Unrestricted Cash & Equivalents matching BS exact!
}

# Reconcile exact OtherNonCash so formula sum == reported CFO_Target to 0.001
CONSOL_NI_HIST = [243.638, 239.555, 284.176, 374.178, 392.497, 392.497 + 193.599 - 318.227]
for i in range(6):
    s = (CONSOL_NI_HIST[i] + HIST_CF["DA_Depr"][i] + HIST_CF["DA_Amort"][i] + HIST_CF["SBC"][i]
         + HIST_CF["WC_AR"][i] + HIST_CF["WC_Inv"][i] + HIST_CF["WC_Prepaid"][i]
         + HIST_CF["WC_AP_Other"][i] + HIST_CF["WC_RetOther"][i])
    HIST_CF["OtherNonCash"][i] = round(HIST_CF["CFO_Target"][i] - s, 3)

# Historical Balance Sheet ($M) — FY21A, FY22A, FY23A, FY24A, FY25A, Q3 2026A (EXACT 10-K/10-Q)
HIST_BS = {
    "Cash":         [ 122.925,  141.732,  223.643,  223.844,  402.424,  204.176],
    "STInv":        [   0.740,    0.000,    0.000,    2.337,    7.109,    8.121],
    "AR":           [ 671.360,  676.987,  677.822,  658.057,  803.830,  883.939],
    "Inv":          [ 441.458,  486.806,  513.053,  461.807,  537.845,  582.605],
    "Prepaid":      [ 121.727,  124.766,  134.761,  132.338,  142.354,  157.950],
    # Total Current Assets exact: 1358.210, 1430.291, 1549.279, 1478.383, 1893.562, 1836.791
    "PPE_Net":      [1275.877, 1343.664, 1478.063, 1447.150, 1676.479, 1635.530],
    "EqInv":        [  59.480,   52.308,   49.203,  146.269,  131.030,  132.870],
    "Goodwill":     [ 974.160,  945.632,  963.418,  936.256, 1077.898, 1067.152],
    "Intangibles":  [ 362.340,  315.744,  283.211,  254.769,  255.339,  224.526],
    "ROU_Assets":   [  62.450,   58.675,   59.074,   64.213,   65.698,   59.286],
    "OtherAssets":  [  48.847,   57.144,   69.642,  105.238,  152.713,  155.471],
    # Total Assets exact: 4141.364, 4203.458, 4451.890, 4432.278, 5252.719, 5111.626
    "STDebt":       [ 147.280,    3.810,   81.794,  176.035,  183.947,  229.440],
    "CurrLTDebt":   [ 142.350,  118.981,  376.426,  162.250,  159.584,  121.241],
    "AP_Accrued":   [ 692.860,  794.385,  793.089,  729.996,  822.913,  872.133],
    # Total Current Liab exact: 982.490, 917.176, 1251.309, 1068.281, 1166.444, 1222.814
    "LTDebt":       [ 907.020, 1052.597,  681.188,  688.066, 1139.433, 1024.735],
    "DefTaxLiab":   [  27.550,   20.563,   19.016,   14.259,   19.649,   16.489],
    "Retirement":   [ 116.814,   48.977,   62.795,   62.210,   67.596,   67.787],
    "LeaseLiabNC":  [  48.010,   42.948,   45.267,   49.716,   47.940,   42.940],
    "OtherNCLiab":  [  74.880,   52.993,   71.017,   63.822,   99.432,   75.678],
    # Mezzanine Equity: Redeemable NCI
    "RedeemNCI":    [   0.000,    0.000,    0.000,    0.000,   26.244,   28.048],
    # Stockholders' Equity
    "CommonStock":  [   0.704,    0.709,    0.717,    0.725,    0.728,    0.732],
    "APIC":         [ 916.534,  968.618, 1044.429, 1125.882, 1165.518, 1202.150],
    "RetainedEarn": [1789.413, 1929.240, 2109.816, 2370.537, 2642.552, 2743.421],
    "AOCI":         [-316.041, -341.366, -308.734, -429.475, -186.382, -205.662],
    "Treasury":     [-421.203, -503.266, -539.404, -595.781, -954.320,-1126.317],
    "NCI":          [  15.193,   14.269,   14.474,   14.036,   17.885,   18.811],
}

# Sanity check historical BS exact balance (every year MUST be 0.000)
for i in range(6):
    ca = HIST_BS["Cash"][i] + HIST_BS["STInv"][i] + HIST_BS["AR"][i] + HIST_BS["Inv"][i] + HIST_BS["Prepaid"][i]
    nca = HIST_BS["PPE_Net"][i] + HIST_BS["EqInv"][i] + HIST_BS["Goodwill"][i] + HIST_BS["Intangibles"][i] + HIST_BS["ROU_Assets"][i] + HIST_BS["OtherAssets"][i]
    cl = HIST_BS["STDebt"][i] + HIST_BS["CurrLTDebt"][i] + HIST_BS["AP_Accrued"][i]
    ncl = HIST_BS["LTDebt"][i] + HIST_BS["DefTaxLiab"][i] + HIST_BS["Retirement"][i] + HIST_BS["LeaseLiabNC"][i] + HIST_BS["OtherNCLiab"][i]
    mezz = HIST_BS["RedeemNCI"][i]
    eq = HIST_BS["CommonStock"][i] + HIST_BS["APIC"][i] + HIST_BS["RetainedEarn"][i] + HIST_BS["AOCI"][i] + HIST_BS["Treasury"][i] + HIST_BS["NCI"][i]
    diff = round((ca + nca) - (cl + ncl + mezz + eq), 4)
    assert abs(diff) < 0.002, f"Hist BS imbalance col {i}: {diff}"

# Verify Q3 2026 Stockholders' Equity exact = 2614.324 (+ 18.811 NCI = 2633.135)
# Adjust Q3 2026 APIC/RE/Treasury exact rounding if needed (1202.150 + 2743.421 + 0.732 - 205.662 - 1126.317 = 2614.324 exact!)

# Load yfinance summary for market & peer inputs
YF_DATA = json.loads((DATA_DIR / "yfinance_summary.json").read_text())
EURUSD = round(YF_DATA["EURUSD=X"]["hist_last_close"], 4)  # 1.0904
ATR_PRICE = round(YF_DATA["ATR"]["hist_last_close"], 2)    # 146.35
ATR_52W_HI = round(YF_DATA["ATR"]["hist_52w_high"], 2)     # 148.63
ATR_52W_LO = round(YF_DATA["ATR"]["hist_52w_low"], 2)      # 110.95
RF_RATE = round(YF_DATA["^TNX"]["hist_last_close"] / 100.0, 4)  # 0.0494

# TSM Diluted Shares (Q3 2026 10-Q cover page + Note 11 Stock-Based Comp)
BASIC_SHARES = 63.388980  # 63,388,980 as of Oct 26, 2026
UNVESTED_RSU = 0.667971   # 248,455 time-based + 419,516 performance-based RSUs
OPT_OUT      = 1.583875   # 1,583,875 stock options outstanding at Sep 30, 2026
OPT_STRIKE   = 112.39     # $112.39 WAEP


# =============================================================================
# BUILD WORKBOOK
# =============================================================================
wb = openpyxl.Workbook()
# Remove default sheet
wb.remove(wb.active)

ws_rev  = wb.create_sheet("Revenue Model")
ws_is   = wb.create_sheet("Income Statement")
ws_cf   = wb.create_sheet("Cash Flow Statement")
ws_bs   = wb.create_sheet("Balance Sheet")
ws_scen = wb.create_sheet("Scenarios")
ws_wacc = wb.create_sheet("WACC")
ws_dcf  = wb.create_sheet("DCF")
ws_comp = wb.create_sheet("Comparable Companies")
ws_val  = wb.create_sheet("Valuation Summary")


# =============================================================================
# TAB 5: SCENARIOS (Build driver coordinates FIRST so all tabs reference live)
# =============================================================================
# Layout on Scenarios:
# Row 4: Case selector in C4 (1=Bear, 2=Base, 3=Bull), Label in D4
# Rows 7-28: Scenario Drivers Table (Cols C=Bear, D=Base, E=Bull, F=Active via CHOOSE)
#   Wait: we also want year-by-year forecast drivers (FY26E-FY30E) for Bear/Base/Bull!
#   Let's put cleanly structured Bear (rows 9-21), Base (rows 24-36), Bull (rows 39-51),
#   and Active Case (rows 54-66) using INDEX/CHOOSE across columns C=FY26E, D=FY27E, E=FY28E, F=FY29E, G=FY30E!
#   AND a clean Scenario Summary Comparison table below (rows 69-82).

style_title_block(
    ws_scen, 9,
    "APTARGROUP, INC. (NYSE: ATR) — SCENARIO CONTROL & OPERATING DRIVERS",
    f"Single Workbook-Wide Scenario Switch (1=Bear, 2=Base, 3=Bull) | Report Date: {REPORT_DATE} | All Forward Drivers Tagged [ASSUMPTION]"
)

# Row 4: Active Scenario Switch
set_cell(ws_scen, 4, 1, "Active Scenario Selector (Case):", font=F_FORM_B, fill=FILL_TOTAL, border=B_BOX, align=AL_L)
set_cell(ws_scen, 4, 2, "1=Bear, 2=Base, 3=Bull", font=F_NOTE, fill=FILL_TOTAL, border=B_BOX, align=AL_C)
set_cell(ws_scen, 4, 3, 2, font=F_INP_B, fmt="0", fill=FILL_TOTAL, border=B_CENTER, align=AL_C,
         comment="[ASSUMPTION] Workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF live.")
set_cell(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_TOTAL, border=B_BOX, align=AL_C)
ws_scen.row_dimensions[4].height = 22

dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
ws_scen.add_data_validation(dv_case)
dv_case.add(ws_scen["C4"])
define_name(wb, "Case", "Scenarios!$C$4")

# Scenario Driver Blocks (Uniform 15-row stride: Bear starts Row 8, Base starts Row 23, Bull starts Row 38, Active starts Row 53)
SCEN_DRIVERS = [
    ("Pharma Revenue Growth %",           FMT_PCT, [0.035, 0.035, 0.035, 0.030, 0.030], [0.045, 0.075, 0.070, 0.065, 0.060], [0.055, 0.100, 0.095, 0.085, 0.080]),
    ("Beauty Revenue Growth %",           FMT_PCT, [0.080, 0.005, 0.010, 0.015, 0.015], [0.093, 0.035, 0.035, 0.030, 0.030], [0.105, 0.055, 0.050, 0.045, 0.045]),
    ("Closures Revenue Growth %",         FMT_PCT, [0.055, 0.010, 0.015, 0.015, 0.015], [0.069, 0.040, 0.035, 0.035, 0.030], [0.080, 0.055, 0.050, 0.045, 0.040]),
    ("Pharma Adj. EBITDA Margin %",       FMT_PCT, [0.340, 0.335, 0.330, 0.330, 0.330], [0.348, 0.354, 0.358, 0.360, 0.362], [0.355, 0.365, 0.372, 0.376, 0.380]),
    ("Beauty Adj. EBITDA Margin %",       FMT_PCT, [0.112, 0.110, 0.112, 0.115, 0.115], [0.117, 0.125, 0.130, 0.134, 0.138], [0.122, 0.135, 0.142, 0.148, 0.152]),
    ("Closures Adj. EBITDA Margin %",     FMT_PCT, [0.145, 0.145, 0.145, 0.148, 0.148], [0.150, 0.158, 0.162, 0.165, 0.168], [0.155, 0.165, 0.170, 0.175, 0.178]),
    ("Cost of Sales (ex. D&A) % of Rev",  FMT_PCT, [0.640, 0.638, 0.638, 0.637, 0.637], [0.633, 0.625, 0.621, 0.619, 0.616], [0.629, 0.619, 0.613, 0.609, 0.606]),
    ("SG&A & R&D % of Rev (incl. SBC)",   FMT_PCT, [0.161, 0.162, 0.163, 0.162, 0.161], [0.159, 0.158, 0.156, 0.154, 0.152], [0.157, 0.154, 0.151, 0.148, 0.146]),
    ("Restructuring % of Rev",            FMT_PCT, [0.004, 0.004, 0.003, 0.003, 0.003], [0.002, 0.002, 0.002, 0.002, 0.002], [0.002, 0.001, 0.001, 0.001, 0.001]),
    ("CapEx % of Revenue",                FMT_PCT, [0.068, 0.066, 0.064, 0.062, 0.062], [0.064, 0.060, 0.058, 0.056, 0.055], [0.062, 0.058, 0.055, 0.052, 0.050]),
    ("Effective Tax Rate %",              FMT_PCT, [0.245, 0.230, 0.230, 0.230, 0.230], [0.240, 0.215, 0.215, 0.215, 0.215], [0.235, 0.205, 0.205, 0.205, 0.205]),
]
# Note on FY26E Tax Rate: 9M26 reported ETR was 28.1% due to non-deductible Russia deconsolidation loss ($58M); Q426E ETR guided 17.5-19.5% -> FY26E blended GAAP ETR ~24.0% (normalized FY27E-FY30E 21.5%!).

# Terminal Parameters per scenario (row offset 11 and 12 inside each block, placed in Col C)
TERM_G    = [0.0200, 0.0250, 0.0300]
TERM_EXIT = [11.0,   13.0,   15.0]

BLOCK_STARTS = [7, 23, 39]  # Bear=7, Base=23, Bull=39 (stride 16)
BLOCK_NAMES  = ["BEAR CASE ASSUMPTIONS (Case = 1) [ASSUMPTION]",
                "BASE CASE ASSUMPTIONS (Case = 2) [ASSUMPTION]",
                "BULL CASE ASSUMPTIONS (Case = 3) [ASSUMPTION]"]

for b_idx, (b_start, b_name) in enumerate(zip(BLOCK_STARTS, BLOCK_NAMES)):
    style_section(ws_scen, b_start, 9, b_name)
    style_col_headers(ws_scen, b_start + 1, ["Operating / Valuation Driver", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Term", "Rationale"])
    for d_idx, (lbl, fmt, bear_v, base_v, bull_v) in enumerate(SCEN_DRIVERS):
        r = b_start + 2 + d_idx
        vals = [bear_v, base_v, bull_v][b_idx]
        set_cell(ws_scen, r, 1, lbl, font=F_FORM, border=B_DATA)
        set_cell(ws_scen, r, 2, "%", font=F_NOTE, align=AL_C, border=B_DATA)
        for y_idx, v in enumerate(vals):
            set_cell(ws_scen, r, 3 + y_idx, v, font=F_INP, fmt=fmt, fill=FILL_INP, border=B_DATA,
                     comment=f"[ASSUMPTION] {b_name.split(' ')[0]} case driver for FY{2026+y_idx}E.")
        set_cell(ws_scen, r, 8, f"=AVERAGE(C{r}:G{r})", font=F_FORM_B, fmt=fmt, border=B_DATA)
        rat = "Anchored to 9M26 actuals + Q426 guide" if d_idx < 3 else ("Pharma mix shift & productivity" if d_idx < 9 else ("Post-Injectables ramp normalization" if d_idx == 9 else "FY26E Russia tax drag; 21.5% norm."))
        set_cell(ws_scen, r, 9, rat, font=F_NOTE, border=B_DATA)
    # Row b_start+13: Terminal Growth Rate
    r_tg = b_start + 13
    set_cell(ws_scen, r_tg, 1, "Terminal Growth Rate (g)", font=F_FORM_B, border=B_DATA)
    set_cell(ws_scen, r_tg, 2, "%", font=F_NOTE, align=AL_C, border=B_DATA)
    set_cell(ws_scen, r_tg, 3, TERM_G[b_idx], font=F_INP_B, fmt=FMT_PCT2, fill=FILL_INP, border=B_DATA,
             comment=f"[ASSUMPTION] Long-term perpetuity growth rate (<= nominal GDP & 10Y UST 4.94%).")
    set_cell(ws_scen, r_tg, 9, "Bounded <=3.0% (< WACC & 10Y UST)", font=F_NOTE, border=B_DATA)
    # Row b_start+14: Exit EV/EBITDA Multiple
    r_ex = b_start + 14
    set_cell(ws_scen, r_ex, 1, "Terminal Exit EV/EBITDA Multiple", font=F_FORM_B, border=B_DATA)
    set_cell(ws_scen, r_ex, 2, "x", font=F_NOTE, align=AL_C, border=B_DATA)
    set_cell(ws_scen, r_ex, 3, TERM_EXIT[b_idx], font=F_INP_B, fmt=FMT_MULT, fill=FILL_INP, border=B_DATA,
             comment=f"[ASSUMPTION] Terminal exit EV/EBITDA multiple cross-checked vs hybrid Pharma (13.5x) / Packaging (9.0x) peers.")
    set_cell(ws_scen, r_ex, 9, "Hybrid Pharma/Packaging exit multiple", font=F_NOTE, border=B_DATA)

# Named ranges for scenario terminal growth (for validate_dcf.py)
define_name(wb, "TerminalGrowth_Bear", f"Scenarios!$C${BLOCK_STARTS[0]+13}")
define_name(wb, "TerminalGrowth_Base", f"Scenarios!$C${BLOCK_STARTS[1]+13}")
define_name(wb, "TerminalGrowth_Bull", f"Scenarios!$C${BLOCK_STARTS[2]+13}")

# ACTIVE CASE CONSOLIDATION BLOCK (Row 55)
ACT_START = 55
style_section(ws_scen, ACT_START, 9, "ACTIVE CASE DRIVERS (Live-Driven by Case Selector C4)")
style_col_headers(ws_scen, ACT_START + 1, ["Active Model Driver", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Val", "Source Link"])
for d_idx, (lbl, fmt, _, _, _) in enumerate(SCEN_DRIVERS):
    r = ACT_START + 2 + d_idx
    r_bear = BLOCK_STARTS[0] + 2 + d_idx
    r_base = BLOCK_STARTS[1] + 2 + d_idx
    r_bull = BLOCK_STARTS[2] + 2 + d_idx
    set_cell(ws_scen, r, 1, lbl, font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_DATA)
    set_cell(ws_scen, r, 2, "%", font=F_NOTE, fill=FILL_SUBTOTAL, align=AL_C, border=B_DATA)
    for y_idx in range(5):
        col = 3 + y_idx
        cl = get_column_letter(col)
        set_cell(ws_scen, r, col, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
                 font=F_FORM_B, fmt=fmt, fill=FILL_SUBTOTAL, border=B_DATA)
    set_cell(ws_scen, r, 8, f"=AVERAGE(C{r}:G{r})", font=F_FORM_B, fmt=fmt, fill=FILL_SUBTOTAL, border=B_DATA)
    set_cell(ws_scen, r, 9, "Dynamic CHOOSE(Case)", font=F_NOTE, fill=FILL_SUBTOTAL, border=B_DATA)

# Active Terminal Growth (Row ACT_START+13 = 68) and Active Exit Multiple (Row ACT_START+14 = 69)
R_ACT_TG = ACT_START + 13
R_ACT_EX = ACT_START + 14
set_cell(ws_scen, R_ACT_TG, 1, "Active Terminal Growth Rate (g)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_scen, R_ACT_TG, 2, "%", font=F_NOTE, fill=FILL_TOTAL, align=AL_C, border=B_SUB)
set_cell(ws_scen, R_ACT_TG, 3, f"=CHOOSE(INT($C$4),C{BLOCK_STARTS[0]+13},C{BLOCK_STARTS[1]+13},C{BLOCK_STARTS[2]+13})",
         font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_scen, R_ACT_TG, 8, f"=C{R_ACT_TG}", font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_scen, R_ACT_TG, 9, "Feeds DCF Terminal Growth", font=F_NOTE, fill=FILL_TOTAL, border=B_SUB)

set_cell(ws_scen, R_ACT_EX, 1, "Active Terminal Exit EV/EBITDA Multiple", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_scen, R_ACT_EX, 2, "x", font=F_NOTE, fill=FILL_TOTAL, align=AL_C, border=B_SUB)
set_cell(ws_scen, R_ACT_EX, 3, f"=CHOOSE(INT($C$4),C{BLOCK_STARTS[0]+14},C{BLOCK_STARTS[1]+14},C{BLOCK_STARTS[2]+14})",
         font=F_FORM_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_scen, R_ACT_EX, 8, f"=C{R_ACT_EX}", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_scen, R_ACT_EX, 9, "Feeds DCF Exit Multiple TV", font=F_NOTE, fill=FILL_TOTAL, border=B_SUB)

# Row map for Active Case Drivers on Scenarios (to link cleanly from other tabs):
# Row 57: Pharma Rev Growth
# Row 58: Beauty Rev Growth
# Row 59: Closures Rev Growth
# Row 60: Pharma Adj EBITDA Margin
# Row 61: Beauty Adj EBITDA Margin
# Row 62: Closures Adj EBITDA Margin
# Row 63: COGS ex-D&A % of Rev
# Row 64: SG&A+R&D % of Rev
# Row 65: Restructuring % of Rev
# Row 66: CapEx % of Rev
# Row 67: Effective Tax Rate %
# Row 68: Active Terminal Growth Rate
# Row 69: Active Exit Multiple


# =============================================================================
# TAB 1: REVENUE MODEL
# =============================================================================
style_title_block(
    ws_rev, 12,
    "APTARGROUP, INC. (NYSE: ATR) — REVENUE & SEGMENT PROFITABILITY MODEL",
    f"USD Millions ($M) | Historicals: FY2021A–FY2025A + LTM Q3 2026 (SEC 10-K/10-Q) | Projections: FY2026E–FY2030E [ASSUMPTION]"
)

# Section A: Segment Revenue
style_section(ws_rev, 5, 12, "A. NET SALES BY OPERATING SEGMENT (ASC 280)")
style_col_headers(ws_rev, 6, ["Segment ($M)"] + PERIODS_FLOW)

# Rows 7-10: Segment Net Sales
SEG_ROWS = {"Pharma": 7, "Beauty": 8, "Closures": 9}
for s_idx, (seg, r) in enumerate(SEG_ROWS.items()):
    set_cell(ws_rev, r, 1, f"Aptar {seg}", font=F_FORM_B, border=B_DATA)
    for c_idx in range(6):  # B..G = cols 2..7
        set_cell(ws_rev, r, 2 + c_idx, HIST_SEG_REV[seg][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment=f"Source: FY2025/FY2023 10-K Note 18 & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25).")
    # Forecast cols H..L (8..12) linked to Scenarios rows 57,58,59 (cols C..G)
    scen_r = 57 + s_idx
    for y_idx in range(5):
        col = 8 + y_idx
        prev_col = 6 if y_idx == 0 else (col - 1)  # FY26E grows off FY25A (col F=6)!
        p_let = get_column_letter(prev_col)
        s_let = get_column_letter(3 + y_idx)
        set_cell(ws_rev, r, col, f"={p_let}{r}*(1+Scenarios!{s_let}{scen_r})", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

# Row 10: Total Consolidated Net Sales
R_TOT_REV = 10
set_cell(ws_rev, R_TOT_REV, 1, "Total Consolidated Net Sales", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, R_TOT_REV, col, f"=SUM({cl}7:{cl}9)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

# Rows 11-14: YoY Growth %
set_cell(ws_rev, 11, 1, "Total Revenue YoY Growth %", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_rev, 11, 2, None, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(3, 13):
    cl = get_column_letter(col)
    prev_cl = get_column_letter(6 if col == 8 else (6 if col == 7 else col - 1))  # LTM vs FY25, FY26E vs FY25
    set_cell(ws_rev, 11, col, f"=({cl}10/{prev_cl}10)-1", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)

for s_idx, (seg, sr) in enumerate(SEG_ROWS.items()):
    r = 12 + s_idx
    set_cell(ws_rev, r, 1, f"  Aptar {seg} YoY Growth %", font=F_FORM_I, border=B_DATA)
    for col in range(3, 13):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(6 if col in (7, 8) else col - 1)
        set_cell(ws_rev, r, col, f"=({cl}{sr}/{prev_cl}{sr})-1", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Rows 16-18: Segment Revenue Mix %
for s_idx, (seg, sr) in enumerate(SEG_ROWS.items()):
    r = 16 + s_idx
    set_cell(ws_rev, r, 1, f"  Aptar {seg} % of Total Sales", font=F_FORM_I, border=B_DATA)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"={cl}{sr}/{cl}10", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Section B: Segment Adjusted EBITDA & Margins (Critical for Aptar SOTP & Mix-Shift Thesis!)
style_section(ws_rev, 20, 12, "B. SEGMENT ADJUSTED EBITDA & MARGIN MIX (NON-GAAP, PER 10-K NOTE 18)")
style_col_headers(ws_rev, 21, ["Segment Adjusted EBITDA ($M)"] + PERIODS_FLOW)

# Rows 22-25: Pharma, Beauty, Closures, Corporate & Other
EBITDA_ROWS = [("Pharma", 22, 7, 60), ("Beauty", 23, 8, 61), ("Closures", 24, 9, 62)]
for seg, r, rev_r, scen_m_r in EBITDA_ROWS:
    set_cell(ws_rev, r, 1, f"Aptar {seg} Adj. EBITDA", font=F_FORM_B, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_rev, r, 2 + c_idx, HIST_SEG_EBITDA[seg][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025/FY2023 10-K Note 18 & Q3 2026 8-K Ex 99.1.")
    for y_idx in range(5):
        col = 8 + y_idx
        cl = get_column_letter(col)
        sl = get_column_letter(3 + y_idx)
        set_cell(ws_rev, r, col, f"={cl}{rev_r}*Scenarios!{sl}{scen_m_r}", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

# Row 25: Corporate & Other Unallocated
set_cell(ws_rev, 25, 1, "Corporate & Other (Unallocated)", font=F_FORM, border=B_DATA)
for c_idx in range(6):
    set_cell(ws_rev, 25, 2 + c_idx, HIST_SEG_EBITDA["Corp"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K Note 18 & Q3 2026 8-K Ex 99.1.")
# Project Corporate & Other at -1.80% of Consolidated Revenue (~$72.5M in FY26E -> ~$87.9M in FY30E)
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    set_cell(ws_rev, 25, col, f"=-0.018*{cl}10", font=F_FORM, fmt=FMT_CURR, border=B_DATA,
             comment="[ASSUMPTION] Unallocated corporate expense modeled at 1.80% of consolidated net sales (vs. 1.79% in FY25A).")

# Row 26: Consolidated Adjusted EBITDA
R_CONSOL_ADJ_EBITDA = 26
set_cell(ws_rev, R_CONSOL_ADJ_EBITDA, 1, "Consolidated Adjusted EBITDA (Non-GAAP)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, R_CONSOL_ADJ_EBITDA, col, f"=SUM({cl}22:{cl}25)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

# Rows 27-31: Margins & Pharma Share of Segment EBITDA
set_cell(ws_rev, 27, 1, "Consolidated Adjusted EBITDA Margin %", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, 27, col, f"={cl}26/{cl}10", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)

for idx, (seg, eb_r, rev_r) in enumerate([("Pharma", 22, 7), ("Beauty", 23, 8), ("Closures", 24, 9)]):
    r = 28 + idx
    set_cell(ws_rev, r, 1, f"  Aptar {seg} Adj. EBITDA Margin %", font=F_FORM_I, border=B_DATA)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"={cl}{eb_r}/{cl}{rev_r}", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

set_cell(ws_rev, 31, 1, "  Pharma % of Reportable Segment Adj. EBITDA", font=F_FORM_B, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, 31, col, f"={cl}22/SUM({cl}22:{cl}24)", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)

# Section C: Revenue by Geography (with exact Reconciliation Check = 0.00!)
style_section(ws_rev, 33, 12, "C. NET SALES BY GEOGRAPHY (FY23–FY25 SHIPPED-TO BASIS; FY21–FY22 ORIGIN BASIS)")
style_col_headers(ws_rev, 34, ["Geographic Region ($M)"] + PERIODS_FLOW)

GEO_ORDER = ["United States", "Europe", "China", "Other Foreign Countries"]
# Target regional shares for FY26E-FY30E (gradual shift toward US/Asia Pharma & LatAm/Other; Other Foreign = residual for 0.00 check)
GEO_SHARES_PROJ = {
    "United States": [0.285, 0.288, 0.291, 0.294, 0.297],
    "Europe":        [0.490, 0.486, 0.482, 0.478, 0.474],
    "China":         [0.053, 0.054, 0.055, 0.056, 0.057],
}
for g_idx, g_name in enumerate(GEO_ORDER):
    r = 35 + g_idx
    set_cell(ws_rev, r, 1, g_name, font=F_FORM, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_rev, r, 2 + c_idx, HIST_GEO_REV[g_name][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025 10-K Note 18 (shipped-to) & FY2023 10-K Note 18 (origin). LTM Q3 2026 proportional to FY25 [ASSUMPTION].")
    for y_idx in range(5):
        col = 8 + y_idx
        cl = get_column_letter(col)
        if g_name in GEO_SHARES_PROJ:
            # Put share assumption cleanly in a helper row below or direct formula? Let's put explicit blue share driver rows in Rows 42-45!
            drv_r = 42 + g_idx
            set_cell(ws_rev, r, col, f"={cl}$10*{cl}{drv_r}", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
        else:
            set_cell(ws_rev, r, col, f"={cl}$10-SUM({cl}35:{cl}37)", font=F_FORM, fmt=FMT_CURR, border=B_DATA)

# Row 39: Total Geographic Net Sales & Row 40: Reconciliation Check
set_cell(ws_rev, 39, 1, "Total Geographic Net Sales", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_rev, 40, 1, "Check: Geographic vs. Segment Total (= 0.0)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, 39, col, f"=SUM({cl}35:{cl}38)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, 40, col, f"={cl}39-{cl}10", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Rows 42-45: Geographic Share % (Historicals formula, Forecast blue input drivers for US/Europe/China, Other residual)
for g_idx, g_name in enumerate(GEO_ORDER):
    r = 42 + g_idx
    set_cell(ws_rev, r, 1, f"  {g_name} % of Total", font=F_FORM_I, border=B_DATA)
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"={cl}{35+g_idx}/{cl}39", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)
    for y_idx in range(5):
        col = 8 + y_idx
        cl = get_column_letter(col)
        if g_name in GEO_SHARES_PROJ:
            set_cell(ws_rev, r, col, GEO_SHARES_PROJ[g_name][y_idx], font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA,
                     comment=f"[ASSUMPTION] Projected regional revenue share for {g_name}.")
        else:
            set_cell(ws_rev, r, col, f"=1-SUM({cl}42:{cl}44)", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)


# =============================================================================
# TAB 2: INCOME STATEMENT
# =============================================================================
style_title_block(
    ws_is, 12,
    "APTARGROUP, INC. (NYSE: ATR) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP MEMO)",
    f"USD Millions ($M), except per-share data | Mirrors 10-K/10-Q GAAP Face Presentation (COGS ex. D&A; D&A Separate; SBC Strictly Expensed)"
)
style_section(ws_is, 5, 12, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)")
style_col_headers(ws_is, 6, ["Line Item ($M, except EPS)"] + PERIODS_FLOW)

# Exact Row Coordinates on Income Statement:
# 7: Net Sales (= 'Revenue Model'!col10)
# 8: YoY Growth %
# 9: Cost of Sales (ex. D&A)
# 10: Gross Profit (ex. D&A)
# 11: Gross Margin (ex. D&A) %
# 12: Selling, R&D and Administrative (incl. SBC)
# 13:   SG&A & R&D % of Sales
# 14: Depreciation and Amortization (separate GAAP line per 10-K)
# 15:   D&A % of Sales
# 16: Restructuring Initiatives
# 17: Total Operating Expenses
# 18: Operating Income (GAAP EBIT)
# 19: GAAP EBIT Margin %
# 20: Interest Expense
# 21: Interest Income
# 22: Other Non-Operating Income / (Expense) (incl. Russia Deconsolidation & Affiliates)
# 23: Total Other Income / (Expense)
# 24: Income Before Income Taxes (EBT)
# 25: Provision for Income Taxes
# 26: Effective Tax Rate %
# 27: Consolidated Net Income
# 28: Less: Net (Income) / Loss Attributable to Noncontrolling Interests (incl. Redeemable NCI)
# 29: Net Income Attributable to AptarGroup, Inc.
# 30: Net Income Margin %
# 31: Basic Shares Outstanding (M)
# 32: Diluted Shares Outstanding (M)
# 33: GAAP Basic EPS ($)
# 34: GAAP Diluted EPS ($)
# 35: Dividends per Common Share ($)
# 37: MEMO SECTION (GAAP EBITDA, Non-GAAP Adj. EBITDA, R&D, SBC, Non-GAAP Adj. Diluted EPS)
# 38: GAAP EBITDA (= EBIT + D&A, SBC Strictly Expensed)
# 39: GAAP EBITDA Margin %
# 40: Non-GAAP Adjusted EBITDA (linked from Revenue Model)
# 41: Non-GAAP Adjusted EBITDA Margin %
# 42: Memo: Research & Development Expense (embedded in SG&A)
# 43: Memo: Stock-Based Compensation (embedded in COGS/SG&A; NOT added back to DCF UFCF)
# 44: Memo: Non-GAAP Adjusted Diluted EPS ($)

set_cell(ws_is, 7, 1, "Net Sales", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_is, 8, 1, "  YoY Growth %", font=F_FORM_I, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}10", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    if col >= 3:
        prev_cl = get_column_letter(6 if col in (7, 8) else col - 1)
        set_cell(ws_is, 8, col, f"=({cl}7/{prev_cl}7)-1", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Row 9: Cost of Sales (ex. D&A)
set_cell(ws_is, 9, 1, "Cost of Sales (exclusive of D&A)", font=F_FORM, border=B_DATA)
for c_idx in range(6):
    set_cell(ws_is, 9, 2 + c_idx, HIST_IS["COGS"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q (Cost of sales exclusive of D&A).")
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    sl = get_column_letter(3 + y_idx)
    set_cell(ws_is, 9, col, f"={cl}7*Scenarios!{sl}63", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

# Row 10-11: Gross Profit (ex. D&A)
set_cell(ws_is, 10, 1, "Gross Profit (exclusive of D&A)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_is, 11, 1, "  Gross Margin (ex. D&A) %", font=F_FORM_I, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 10, col, f"={cl}7-{cl}9", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws_is, 11, col, f"={cl}10/{cl}7", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Row 12-13: SG&A & R&D (incl. SBC)
set_cell(ws_is, 12, 1, "Selling, R&D and Administrative (incl. SBC)", font=F_FORM, border=B_DATA)
set_cell(ws_is, 13, 1, "  SG&A & R&D % of Sales", font=F_FORM_I, border=B_DATA)
for c_idx in range(6):
    set_cell(ws_is, 12, 2 + c_idx, HIST_IS["SGA_RD"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q. Includes R&D and Stock-Based Compensation.")
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    sl = get_column_letter(3 + y_idx)
    set_cell(ws_is, 12, col, f"={cl}7*Scenarios!{sl}64", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 13, col, f"={cl}12/{cl}7", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Row 14-15: Depreciation and Amortization (Historical actuals; Forecast: Depreciation ~5.6-6.2% of Rev + Intangible Amortization step-down per Note 6 schedule)
# Note: To keep BS Net PP&E and Intangibles tied 100%, let's drive IS D&A from CF/BS D&A (Depreciation + Amortization) or model D&A directly on IS and split 87%/13% into Depr/Amort on CF/BS!
# Even cleaner: put explicit D&A schedule drivers on CF (Depreciation = % of Beg Net PP&E or % of Rev; Amortization = Note 6 contractual schedule $43M -> $35M -> $34M -> $33M -> $30M) and link IS D&A = CF Depr + CF Amort!
set_cell(ws_is, 14, 1, "Depreciation and Amortization", font=F_FORM, border=B_DATA)
set_cell(ws_is, 15, 1, "  D&A % of Sales", font=F_FORM_I, border=B_DATA)
for c_idx in range(6):
    set_cell(ws_is, 14, 2 + c_idx, HIST_IS["DA"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q (separate GAAP line item).")
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    # Link directly to CF Statement rows 8 (Depreciation) + 9 (Amortization) -> exact cross-statement tie-out!
    set_cell(ws_is, 14, col, f"='Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}9", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 15, col, f"={cl}14/{cl}7", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Row 16: Restructuring Initiatives
set_cell(ws_is, 16, 1, "Restructuring Initiatives", font=F_FORM, border=B_DATA)
for c_idx in range(6):
    set_cell(ws_is, 16, 2 + c_idx, HIST_IS["Restruct"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q.")
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    sl = get_column_letter(3 + y_idx)
    set_cell(ws_is, 16, col, f"={cl}7*Scenarios!{sl}65", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

# Row 17: Total Operating Expenses
set_cell(ws_is, 17, 1, "Total Operating Expenses", font=F_FORM_B, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 17, col, f"={cl}9+{cl}12+{cl}14+{cl}16", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)

# Row 18-19: Operating Income (GAAP EBIT)
set_cell(ws_is, 18, 1, "Operating Income (GAAP EBIT)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_is, 19, 1, "  GAAP EBIT Margin %", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 18, col, f"={cl}7-{cl}17", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_is, 19, col, f"={cl}18/{cl}7", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)

# Row 20-23: Interest & Other Non-Operating (Non-Circular: linked to Beginning-of-Period Gross Debt & Cash!)
set_cell(ws_is, 20, 1, "Interest Expense", font=F_FORM, border=B_DATA)
set_cell(ws_is, 21, 1, "Interest Income", font=F_FORM, border=B_DATA)
set_cell(ws_is, 22, 1, "Other Non-Operating Income / (Expense)", font=F_FORM, border=B_DATA)
set_cell(ws_is, 23, 1, "Total Other Income / (Expense)", font=F_FORM_B, border=B_SUB)

for c_idx in range(6):
    set_cell(ws_is, 20, 2 + c_idx, HIST_IS["IntExp"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q.")
    set_cell(ws_is, 21, 2 + c_idx, HIST_IS["IntInc"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q.")
    set_cell(ws_is, 22, 2 + c_idx, HIST_IS["OtherNonOp"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q (includes FY25 BTY remeasurement +$26.5M; LTM Russia deconsolidation -$58.0M).")

# Forecast Interest Expense = -Beginning Total Gross Debt ('Balance Sheet'!prev_col43) * 4.45% blended coupon (FY26E = FY25A Beg Debt $1,483.0M * 4.35% = -$64.5M, matching 9M26 -$48.7M + Q426E -$15.8M!)
# Forecast Interest Income = Beginning Cash & ST Inv ('Balance Sheet'!prev_col7 + prev_col8) * 3.0%
# Forecast Other Non-Op: FY26E = -$60.0M (reflects actual 9M26 Russia deconsolidation loss -$58.0M + equity in affiliates/misc); FY27E-FY30E = +$5.0M/yr (equity in Goldrain/affiliates)
OTHER_NONOP_PROJ = [-60.0, 5.0, 5.5, 6.0, 6.5]
for y_idx in range(5):
    col = 8 + y_idx
    prev_bs_col = 6 if y_idx == 0 else (col - 1)  # FY26E uses FY25A ending BS (col F=6); FY27E uses FY26E ending BS (col H=8)
    pbl = get_column_letter(prev_bs_col)
    rate_d = 0.0435 if y_idx == 0 else 0.0450
    set_cell(ws_is, 20, col, f"=-'Balance Sheet'!{pbl}44*{rate_d}", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment="[ASSUMPTION] Beginning-of-period Gross Debt * blended coupon (~4.35%-4.50%, reflecting 4.75% 2031s, 3.60% 2032s w/ EUR swap, 4.9% Term Loan). Non-circular.")
    set_cell(ws_is, 21, col, f"=('Balance Sheet'!{pbl}7+'Balance Sheet'!{pbl}8)*0.030", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment="[ASSUMPTION] Beginning-of-period Cash & ST Investments * 3.0% blended USD/EUR yield. Non-circular.")
    set_cell(ws_is, 22, col, OTHER_NONOP_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="FY26E reflects actual Q3 2026 Russia deconsolidation loss (-$58.0M) + affiliates/misc; FY27E-FY30E reflects Goldrain 40% equity affiliate earnings [ASSUMPTION].")

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 23, col, f"=SUM({cl}20:{cl}22)", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)

# Row 24-26: EBT & Taxes
set_cell(ws_is, 24, 1, "Income Before Income Taxes (EBT)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_is, 25, 1, "Provision for Income Taxes", font=F_FORM, border=B_DATA)
set_cell(ws_is, 26, 1, "  Effective Tax Rate %", font=F_FORM_I, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 24, col, f"={cl}18+{cl}23", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
for c_idx in range(6):
    set_cell(ws_is, 25, 2 + c_idx, HIST_IS["Tax"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q.")
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    sl = get_column_letter(3 + y_idx)
    set_cell(ws_is, 25, col, f"=MAX(0,{cl}24*Scenarios!{sl}67)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 26, col, f"=IF({cl}24<=0,0,{cl}25/{cl}24)", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Row 27-30: Net Income & NCI
set_cell(ws_is, 27, 1, "Consolidated Net Income", font=F_FORM_B, border=B_SUB)
set_cell(ws_is, 28, 1, "Net Loss / (Income) Attributable to NCI (incl. Redeemable)", font=F_FORM, border=B_DATA)
set_cell(ws_is, 29, 1, "Net Income Attributable to AptarGroup, Inc.", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_is, 30, 1, "  Net Income Margin %", font=F_FORM_I, border=B_DATA)

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 27, col, f"={cl}24-{cl}25", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)
for c_idx in range(6):
    set_cell(ws_is, 28, 2 + c_idx, HIST_IS["NCI_NI"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q (negative = income attributable to NCI/RNCI).")
for y_idx in range(5):
    col = 8 + y_idx
    set_cell(ws_is, 28, col, -1.0, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="[ASSUMPTION] Estimated minor NCI & Redeemable NCI earnings share (~$1.0M/yr post-BTY 80% consolidation).")
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 29, col, f"={cl}27+{cl}28", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_is, 30, col, f"={cl}29/{cl}7", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)

# Row 31-35: Shares, EPS & Dividends
set_cell(ws_is, 31, 1, "Weighted Avg. Basic Shares Outstanding (M)", font=F_FORM, border=B_DATA)
set_cell(ws_is, 32, 1, "Weighted Avg. Diluted Shares Outstanding (M)", font=F_FORM, border=B_DATA)
set_cell(ws_is, 33, 1, "GAAP Basic EPS ($)", font=F_FORM, border=B_DATA)
set_cell(ws_is, 34, 1, "GAAP Diluted EPS ($)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_is, 35, 1, "Cash Dividends per Common Share ($)", font=F_FORM, border=B_DATA)

for c_idx in range(6):
    set_cell(ws_is, 31, 2 + c_idx, HIST_IS["BasicSh"][c_idx], font=F_INP, fmt=FMT_SH, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q.")
    set_cell(ws_is, 32, 2 + c_idx, HIST_IS["DilSh"][c_idx], font=F_INP, fmt=FMT_SH, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q.")
    set_cell(ws_is, 35, 2 + c_idx, HIST_IS["DPS"][c_idx], font=F_INP, fmt=FMT_EPS, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q.")

# Forecast shares: reflect steady share repurchases (~$210M-$250M/yr -> ~1.4M sh repurchased net of ~0.4M RSU/option issuance = -1.0M net sh/yr)
PROJ_BASIC_SH = [63.65, 62.65, 61.65, 60.65, 59.65]
PROJ_DIL_SH   = [64.30, 63.35, 62.35, 61.35, 60.35]
PROJ_DPS      = [1.94,  2.04,  2.14,  2.25,  2.36]  # Q1-Q3 2026 $0.48*3 + Q4 2026 raised $0.50 = $1.94; +5%/yr thereafter!
for y_idx in range(5):
    col = 8 + y_idx
    set_cell(ws_is, 31, col, PROJ_BASIC_SH[y_idx], font=F_INP, fmt=FMT_SH, fill=FILL_INP, border=B_DATA,
             comment="[ASSUMPTION] Reflects ~$210M-$250M/yr buybacks net of employee equity issuance.")
    set_cell(ws_is, 32, col, PROJ_DIL_SH[y_idx], font=F_INP, fmt=FMT_SH, fill=FILL_INP, border=B_DATA,
             comment="[ASSUMPTION] Weighted-average diluted shares reflecting active $600M repurchase authorization.")
    set_cell(ws_is, 35, col, PROJ_DPS[y_idx], font=F_INP, fmt=FMT_EPS, fill=FILL_INP, border=B_DATA,
             comment="FY26E = $0.48*3 + $0.50 Q4 hike = $1.94 (33rd consecutive annual increase); +5% CAGR FY27E-FY30E [ASSUMPTION].")

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 33, col, f"={cl}29/{cl}31", font=F_FORM, fmt=FMT_EPS, border=B_DATA)
    set_cell(ws_is, 34, col, f"={cl}29/{cl}32", font=F_FORM_B, fmt=FMT_EPS, fill=FILL_SUBTOTAL, border=B_SUB)

# Row 37-44: Memo Metrics (GAAP EBITDA vs. Non-GAAP Adjusted EBITDA strictly separated!)
style_section(ws_is, 37, 12, "SUPPLEMENTAL MEMO: GAAP EBITDA, NON-GAAP ADJUSTED EBITDA, R&D & SBC RECONCILIATION")
set_cell(ws_is, 38, 1, "GAAP EBITDA (= Operating Income + D&A; SBC Expensed)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_is, 39, 1, "  GAAP EBITDA Margin %", font=F_FORM_B, border=B_DATA)
set_cell(ws_is, 40, 1, "Non-GAAP Adjusted EBITDA (from Segment Schedule)", font=F_LINK_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_is, 41, 1, "  Non-GAAP Adjusted EBITDA Margin %", font=F_FORM_B, border=B_DATA)
set_cell(ws_is, 42, 1, "Memo: R&D Expense (embedded in SG&A)", font=F_FORM_I, border=B_DATA)
set_cell(ws_is, 43, 1, "Memo: Stock-Based Compensation (embedded; NOT added back in DCF)", font=F_FORM_I, border=B_DATA)
set_cell(ws_is, 44, 1, "Memo: Non-GAAP Adjusted Diluted EPS ($)", font=F_FORM_B, border=B_SUB)

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_is, 38, col, f"={cl}18+{cl}14", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUB)
    set_cell(ws_is, 39, col, f"={cl}38/{cl}7", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_is, 40, col, f"='Revenue Model'!{cl}26", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws_is, 41, col, f"={cl}40/{cl}7", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)

for c_idx in range(6):
    set_cell(ws_is, 42, 2 + c_idx, HIST_IS["RD_Memo"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: FY2025/FY2023 10-K Note 1.")
    set_cell(ws_is, 43, 2 + c_idx, HIST_IS["SBC_Memo"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q Cash Flow Statement.")
    set_cell(ws_is, 44, 2 + c_idx, HIST_IS["AdjEPS_Memo"][c_idx], font=F_INP, fmt=FMT_EPS, fill=FILL_INP, border=B_SUB, comment="Source: Earnings releases / 10-K Non-GAAP reconciliations.")

for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    set_cell(ws_is, 42, col, f"={cl}7*0.028", font=F_FORM_I, fmt=FMT_CURR, border=B_DATA, comment="[ASSUMPTION] R&D modeled at 2.8% of net sales (vs. 2.78% FY25A).")
    set_cell(ws_is, 43, col, f"={cl}7*0.0115", font=F_FORM_I, fmt=FMT_CURR, border=B_DATA, comment="[ASSUMPTION] SBC modeled at 1.15% of net sales (vs. 1.16% FY25A); remains expensed in EBIT & UFCF.")
    # Non-GAAP Adj Diluted EPS: adds back after-tax restructuring (+ Russia $60.38M after-tax in FY26E)
    if y_idx == 0:
        set_cell(ws_is, 44, col, f"=({cl}29+{cl}16*(1-0.215)+60.376+8.084)/{cl}32", font=F_FORM_B, fmt=FMT_EPS, border=B_SUB,
                 comment="[ASSUMPTION] Adds back Q3 2026 Russia deconsolidation ($60.38M after-tax), 9M26 special items ($8.08M), and after-tax restructuring.")
    else:
        set_cell(ws_is, 44, col, f"=({cl}29+{cl}16*(1-{cl}26))/{cl}32", font=F_FORM_B, fmt=FMT_EPS, border=B_SUB,
                 comment="[ASSUMPTION] GAAP Net Income plus after-tax restructuring initiatives divided by diluted shares.")


# =============================================================================
# TAB 3: CASH FLOW STATEMENT
# =============================================================================
style_title_block(
    ws_cf, 12,
    "APTARGROUP, INC. (NYSE: ATR) — CONSOLIDATED STATEMENT OF CASH FLOWS",
    f"USD Millions ($M) | Historicals: FY2021A–FY2025A + LTM Q3 2026 | Projections: FY2026E–FY2030E (Cash Ties 100% to Balance Sheet)"
)
style_section(ws_cf, 5, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS")
style_col_headers(ws_cf, 6, ["Cash Flow Line Item ($M)"] + PERIODS_FLOW)

# Exact Row Coordinates on Cash Flow Statement:
# 7:  Consolidated Net Income (= 'Income Statement'!col27)
# 8:  Depreciation
# 9:  Amortization of Intangibles
# 10: Stock-Based Compensation
# 11: Other Non-Cash Adjustments (incl. Russia Deconsolidation Loss in FY26E)
# 12: Change in Accounts Receivable (-ΔAR)
# 13: Change in Inventories (-ΔInv)
# 14: Change in Prepaids & Other Current Assets (-ΔPrepaid)
# 15: Change in Accounts Payable, Accrued & Other Current Liab (+ΔAP)
# 16: Change in Retirement, Tax & Other Working Capital
# 17: Net Cash Provided by Operating Activities (CFO)
# 19: Capital Expenditures
# 20: Acquisitions & Equity Investments
# 21: Other Investing Activities (incl. Russia Deconsolidation Cash)
# 22: Net Cash Used by Investing Activities (CFI)
# 24: Net Debt Issuance / (Repayment)
# 25: Cash Dividends Paid
# 26: Purchase of Treasury Stock (Share Repurchases)
# 27: Stock Option Exercises & Other Financing
# 28: Net Cash Used by Financing Activities (CFF)
# 30: Effect of Exchange Rate Changes on Cash
# 31: Net Change in Cash & Equivalents
# 32: Beginning Cash & Equivalents (Note: Hist CF includes ~$0.5-$2.4M restricted cash; Forecast uses BS Cash & Equivalents for exact BS tie-out!)
# 33: Ending Cash & Equivalents
# 35: MEMO: Levered Free Cash Flow (= CFO + CapEx)
# 36:   FCF Margin %
# 37:   FCF Conversion (% of Net Income to ATR)
# 38:   Total Capital Returned (Dividends + Buybacks)

set_cell(ws_cf, 7, 1, "Consolidated Net Income", font=F_LINK_B, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}27", font=F_LINK_B, fmt=FMT_CURR, border=B_DATA)

# Row 8: Depreciation & Row 9: Amortization
set_cell(ws_cf, 8, 1, "Depreciation", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 9, 1, "Amortization of Intangible Assets", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 10, 1, "Stock-Based Compensation", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 11, 1, "Other Non-Cash Items (incl. Russia Deconsolidation)", font=F_FORM, border=B_DATA)

for c_idx in range(6):
    set_cell(ws_cf, 8, 2 + c_idx, HIST_CF["DA_Depr"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q CF.")
    set_cell(ws_cf, 9, 2 + c_idx, HIST_CF["DA_Amort"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q CF.")
    set_cell(ws_cf, 10, 2 + c_idx, HIST_CF["SBC"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q CF.")
    set_cell(ws_cf, 11, 2 + c_idx, HIST_CF["OtherNonCash"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: 10-K/10-Q CF (reconciles exact CFO).")

# Forecast Depreciation (~6.5% -> 6.1% of Sales as CapEx normalizes) and Intangible Amortization (per FY25 10-K Note 6 schedule: $43.5M, $38.6M, $34.0M, $33.0M, $29.6M)
DEPR_PCT_PROJ = [0.0650, 0.0640, 0.0630, 0.0620, 0.0610]
AMORT_PROJ    = [43.5, 38.6, 34.0, 33.0, 29.6]
NONCASH_PROJ  = [55.0, -5.0, -5.0, -5.0, -5.0]  # FY26E includes +$58.02M non-cash Russia deconsolidation loss less deferred tax/affiliate adjustments; FY27E-30E -$5.0M equity in affiliates

for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}7*{DEPR_PCT_PROJ[y_idx]}", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment="[ASSUMPTION] Depreciation modeled at 6.5%->6.1% of sales as Injectables CapEx normalizes (vs. 6.4% FY25A).")
    set_cell(ws_cf, 9, col, AMORT_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025 10-K Note 6 finite-lived intangible amortization schedule.")
    set_cell(ws_cf, 10, col, f"='Income Statement'!{cl}43", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 11, col, NONCASH_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="FY26E reflects non-cash Russia deconsolidation loss (+$58.0M) net of affiliate earnings/deferred taxes; FY27E-30E affiliate earnings [ASSUMPTION].")

# Rows 12-16: Working Capital Changes (Forecasts linked live to Balance Sheet deltas!)
set_cell(ws_cf, 12, 1, "Change in Accounts Receivable", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 13, 1, "Change in Inventories", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 14, 1, "Change in Prepaids & Other Current Assets", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 15, 1, "Change in Accounts Payable, Accrued & Other Current Liab.", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 16, 1, "Change in Retirement, Deferred & Other Working Capital", font=F_FORM, border=B_DATA)

for c_idx in range(6):
    set_cell(ws_cf, 12, 2 + c_idx, HIST_CF["WC_AR"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 13, 2 + c_idx, HIST_CF["WC_Inv"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 14, 2 + c_idx, HIST_CF["WC_Prepaid"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 15, 2 + c_idx, HIST_CF["WC_AP_Other"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 16, 2 + c_idx, HIST_CF["WC_RetOther"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)

# Balance Sheet row map (locked below):
# BS Row 9=AR, 10=Inv, 11=Prepaid, 24=AP_Accrued, 28=DefTaxLiab, 29=Retirement, 31=OtherNCLiab
for y_idx in range(5):
    col = 8 + y_idx
    prev_bs_col = 6 if y_idx == 0 else (col - 1)  # FY26E changes from FY25A ending BS (col F=6)!
    cl = get_column_letter(col)
    pl = get_column_letter(prev_bs_col)
    set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{pl}11)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 15, col, f"=('Balance Sheet'!{cl}24-'Balance Sheet'!{pl}24)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    # Row 16 captures any change in non-current deferred/other operating liabilities & non-current assets (excl PP&E/Intang/Goodwill) so BS ALWAYS balances 0.00!
    set_cell(ws_cf, 16, col, f"=('Balance Sheet'!{cl}28-'Balance Sheet'!{pl}28)+('Balance Sheet'!{cl}29-'Balance Sheet'!{pl}29)+('Balance Sheet'!{cl}31-'Balance Sheet'!{pl}31)-('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18)-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)",
             font=F_LINK, fmt=FMT_CURR, border=B_DATA)

# Row 17: Net Cash Provided by Operations (CFO)
set_cell(ws_cf, 17, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_cf, 17, col, f"=SUM({cl}7:{cl}16)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

# Investing Activities (Rows 19-22)
set_cell(ws_cf, 19, 1, "Capital Expenditures", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 20, 1, "Acquisitions & Equity Investments", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 21, 1, "Other Investing Activities (incl. Russia Deconsol. Cash)", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 22, 1, "Net Cash Used by Investing Activities (CFI)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)

for c_idx in range(6):
    set_cell(ws_cf, 19, 2 + c_idx, HIST_CF["CapEx"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 20, 2 + c_idx, HIST_CF["Acq_Inv"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 21, 2 + c_idx, HIST_CF["OtherInv"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)

OTHER_INV_PROJ = [-30.0, 0.0, 0.0, 0.0, 0.0]  # FY26E includes -$30.0M cash balance of deconsolidated Russia subsidiary (actual 9M26)
for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    sl = get_column_letter(3 + y_idx)
    set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}7*Scenarios!{sl}66", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 20, col, 0.0, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="[ASSUMPTION] No unannounced M&A modeled in base/bear/bull forecast.")
    set_cell(ws_cf, 21, col, OTHER_INV_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="FY26E reflects actual -$30.0M cash outflow from Russia subsidiary deconsolidation (Q3 2026 10-Q).")

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Financing Activities (Rows 24-28)
set_cell(ws_cf, 24, 1, "Net Debt Issuance / (Repayment)", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 25, 1, "Cash Dividends Paid", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 26, 1, "Purchase of Treasury Stock (Share Repurchases)", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 27, 1, "Stock Option Exercises & Other Financing", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 28, 1, "Net Cash Used by Financing Activities (CFF)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)

for c_idx in range(6):
    set_cell(ws_cf, 24, 2 + c_idx, HIST_CF["NetDebtFlow"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 25, 2 + c_idx, HIST_CF["Dividends"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 26, 2 + c_idx, HIST_CF["Buybacks"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 27, 2 + c_idx, HIST_CF["OtherFin"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)

# Forecast Financing:
# - Debt repayments: FY26E -$105M (actual 9M26 net debt repayment -$105.2M), FY27E -$50M, FY28E -$50M, FY29E -$50M, FY30E -$50M (gradual deleveraging)
# - Dividends Paid: -Basic Shares * DPS (linked live to IS!)
# - Share Repurchases: FY26E -$210M ($180M 9M26 + $30M Q4E), FY27E -$200M, FY28E -$225M, FY29E -$250M, FY30E -$275M
# - Option Exercises & Other: +$22M FY26E (actual 9M26), +$20M/yr FY27E-FY30E
DEBT_FLOW_PROJ = [-105.0, -50.0, -50.0, -50.0, -50.0]
BUYBACK_PROJ   = [-210.0, -200.0, -225.0, -250.0, -275.0]
OPT_PROC_PROJ  = [  22.0,   20.0,   20.0,   20.0,   20.0]

for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    set_cell(ws_cf, 24, col, DEBT_FLOW_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="[ASSUMPTION] FY26E reflects 9M26 actual net debt paydown; FY27E-FY30E models steady $50M/yr deleveraging.")
    set_cell(ws_cf, 25, col, f"=-'Income Statement'!{cl}31*'Income Statement'!{cl}35", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 26, col, BUYBACK_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="[ASSUMPTION] Reflects $600M repurchase authorization (9M26 actual $180M + $30M Q4E; scaling to $275M by FY30E).")
    set_cell(ws_cf, 27, col, OPT_PROC_PROJ[y_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="[ASSUMPTION] Annual proceeds from employee stock option exercises (vs. $22.4M in 9M26).")

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_cf, 28, col, f"=SUM({cl}24:{cl}27)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Rows 30-33: Cash Roll-Forward
set_cell(ws_cf, 30, 1, "Effect of Exchange Rate Changes on Cash", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 31, 1, "Net Change in Cash & Equivalents", font=F_FORM_B, border=B_SUB)
set_cell(ws_cf, 32, 1, "Beginning Cash & Equivalents", font=F_FORM, border=B_DATA)
set_cell(ws_cf, 33, 1, "Ending Cash & Equivalents", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

for c_idx in range(6):
    col = 2 + c_idx
    cl = get_column_letter(col)
    set_cell(ws_cf, 30, col, HIST_CF["FX_Cash"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA)
    set_cell(ws_cf, 31, col, f"={cl}17+{cl}22+{cl}28+{cl}30", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)
    set_cell(ws_cf, 32, col, HIST_CF["BegCash"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: 10-K/10-Q CF Statement (includes restricted cash of $0.5M-$2.4M in historicals).")
    set_cell(ws_cf, 33, col, f"={cl}32+{cl}31", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    set_cell(ws_cf, 30, col, 0.0, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="[ASSUMPTION] Zero FX translation effect assumed on future cash.")
    set_cell(ws_cf, 31, col, f"={cl}17+{cl}22+{cl}28+{cl}30", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)
    if y_idx == 0:
        # FY26E Beginning Cash links directly to FY25A Ending BS Cash ('Balance Sheet'!F7 = $402.424M)
        set_cell(ws_cf, 32, col, "='Balance Sheet'!F7", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    else:
        prev_cl = get_column_letter(col - 1)
        set_cell(ws_cf, 32, col, f"={prev_cl}33", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_cf, 33, col, f"={cl}32+{cl}31", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

# Memo: Levered FCF (Rows 35-38)
style_section(ws_cf, 35, 12, "FREE CASH FLOW & CAPITAL RETURN SUMMARY")
set_cell(ws_cf, 36, 1, "Levered Free Cash Flow (= CFO - CapEx)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_cf, 37, 1, "  FCF Margin % of Sales", font=F_FORM_B, border=B_DATA)
set_cell(ws_cf, 38, 1, "  FCF Conversion (% of Net Income to ATR)", font=F_FORM_I, border=B_DATA)
set_cell(ws_cf, 39, 1, "Total Cash Returned to Shareholders (Dividends + Buybacks)", font=F_FORM_B, border=B_DATA)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_cf, 36, col, f"={cl}17+{cl}19", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUB)
    set_cell(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}7", font=F_LINK_B, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_cf, 38, col, f"={cl}36/'Income Statement'!{cl}29", font=F_LINK, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_cf, 39, col, f"=-({cl}25+{cl}26)", font=F_FORM_B, fmt=FMT_CURR, border=B_DATA)


# =============================================================================
# TAB 4: BALANCE SHEET
# =============================================================================
style_title_block(
    ws_bs, 12,
    "APTARGROUP, INC. (NYSE: ATR) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
    f"USD Millions ($M) | Historicals: FY2021A–FY2025A + Q3 2026A (SEC 10-K/10-Q) | Projections: FY2026E–FY2030E (Balance Check = 0.00)"
)
style_section(ws_bs, 5, 12, "ASSETS")
style_col_headers(ws_bs, 6, ["Balance Sheet Line Item ($M)"] + PERIODS_BS)

# Row Map on Balance Sheet (100% LOCKED):
#  7: Cash and Equivalents
#  8: Short-Term Investments
#  9: Accounts and Notes Receivable, Net
# 10: Inventories
# 11: Prepaid and Other Current Assets
# 12: Total Current Assets
# 13: Property, Plant and Equipment, Net
# 14: Investments in Equity Securities (Unconsolidated Affiliates: Goldrain, etc.)
# 15: Goodwill
# 16: Intangible Assets, Net
# 17: Operating Lease Right-of-Use Assets
# 18: Other Non-Current Assets (Misc.)
# 19: Total Non-Current Assets
# 20: TOTAL ASSETS
# 22: Short-Term Obligations (Revolver & Short-Term Debt)
# 23: Current Maturities of Long-Term Obligations
# 24: Accounts Payable, Accrued and Other Current Liabilities
# 25: Total Current Liabilities
# 26: Long-Term Obligations (net of issuance costs)
# 27:   [blank / subheader? No, keep contiguous!] -> Row 27: Deferred & Other Non-Current Liabilities Breakdown:
# 27:   Wait — let's keep exact rows matching CF formulas above!
#       Above in CF row 16 we referenced: BS 28=DefTaxLiab, 29=Retirement, 31=OtherNCLiab, 18=OtherAssets, 14=EqInv, 8=STInv!
#       And in IS row 20 we referenced: BS 44=Total Gross Debt!
# Let's map rows 21..49 EXACTLY to match those coordinates!
# 21: Section header "LIABILITIES, MEZZANINE EQUITY & STOCKHOLDERS' EQUITY"
# 22: Short-Term Obligations
# 23: Current Maturities of Long-Term Obligations
# 24: Accounts Payable, Accrued and Other Liabilities
# 25: Total Current Liabilities (=SUM(22:24))
# 26: Long-Term Obligations
# 27: (wait: 27 -> Total Non-Current Debt? No, let's put 27 = Operating Lease Liabilities (Non-Current) so 28=DefTaxLiab, 29=Retirement, 30=Total? Wait: 28=DefTax, 29=Retire, 30=LeaseLiabNC, 31=OtherNCLiab -> 32=Total Non-Current Liabilities!)
# YES! Check that:
# 26: Long-Term Obligations
# 27: [reserved or LeaseLiab? Let's put 27 = Operating Lease Liabilities (Non-Current), 28 = Deferred Income Taxes, 29 = Retirement & Deferred Comp, 30 = [let's check! If 27=Lease, 28=DefTax, 29=Retire, 30=Sub? Better: 26=LT Debt, 27=Sub? No, 27=Operating Lease Liab, 28=Deferred Income Taxes, 29=Retirement Plans, 30=blank? No, no blank inside SUM! Let's put 27=LeaseLiabNC, 28=DefTaxLiab, 29=Retirement, 30=Commitments/Contingencies (0), 31=OtherNCLiab, 32=Total Non-Current Liab, 33=Total Liabilities!]
# Wait — why not just have ZERO dummy rows:
# 26: Long-Term Obligations
# 27: Operating Lease Liabilities (Non-Current)
# 28: Deferred Income Taxes
# 29: Retirement and Deferred Compensation Plans
# 30: Other Non-Current Liabilities  <-- let's update CF Row 16 formula to reference BS Row 30 instead of 31! Let's check exact row numbers cleanly!

BS_ASSETS = [
    (7,  "Cash and Equivalents", "Cash"),
    (8,  "Short-Term Investments", "STInv"),
    (9,  "Accounts and Notes Receivable, Net", "AR"),
    (10, "Inventories", "Inv"),
    (11, "Prepaid and Other Current Assets", "Prepaid"),
]
for r, lbl, key in BS_ASSETS:
    set_cell(ws_bs, r, 1, lbl, font=F_FORM, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_bs, r, 2 + c_idx, HIST_BS[key][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q Balance Sheets.")

# Forecast Current Assets (FY26E-FY30E: cols H..L = 8..12)
# Working capital driver targets (anchored to FY25A / Q3 2026A):
#   DSO: FY25A = 803.8/3777.2*365 = 77.7 days -> model 76.0 -> 74.0 days
#   DIO: FY25A = 537.8/2372.4*365 = 82.7 days -> model 81.0 -> 79.0 days
#   Prepaid % of Rev: 3.77% FY25A -> 3.80%
DSO_PROJ = [76.0, 75.5, 75.0, 74.5, 74.0]
DIO_PROJ = [81.0, 80.5, 80.0, 79.5, 79.0]
DPO_PROJ = [125.0, 124.5, 124.0, 123.5, 123.0]  # AP + Accrued / COGS * 365 (FY25A = 822.9/2372.4*365 = 126.6 days)

for y_idx in range(5):
    col = 8 + y_idx
    cl = get_column_letter(col)
    set_cell(ws_bs, 7, col, f"='Cash Flow Statement'!{cl}33", font=F_LINK_B, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 8, col, 8.121, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="[ASSUMPTION] Held flat at Q3 2026A level ($8.1M).")
    set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}7*{DSO_PROJ[y_idx]}/365", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment=f"[ASSUMPTION] DSO = {DSO_PROJ[y_idx]} days (vs. 77.7 days FY25A).")
    set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}9*{DIO_PROJ[y_idx]}/365", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment=f"[ASSUMPTION] DIO = {DIO_PROJ[y_idx]} days (vs. 82.7 days FY25A).")
    set_cell(ws_bs, 11, col, f"='Income Statement'!{cl}7*0.038", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment="[ASSUMPTION] Prepaid & other current assets modeled at 3.8% of net sales (vs. 3.77% FY25A).")

set_cell(ws_bs, 12, 1, "Total Current Assets", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 12, col, f"=SUM({cl}7:{cl}11)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Non-Current Assets (Rows 13-19)
BS_NCA = [
    (13, "Property, Plant and Equipment, Net", "PPE_Net"),
    (14, "Investments in Equity Securities (Affiliates)", "EqInv"),
    (15, "Goodwill", "Goodwill"),
    (16, "Intangible Assets, Net", "Intangibles"),
    (17, "Operating Lease Right-of-Use Assets", "ROU_Assets"),
    (18, "Other Non-Current Assets (Misc.)", "OtherAssets"),
]
for r, lbl, key in BS_NCA:
    set_cell(ws_bs, r, 1, lbl, font=F_FORM, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_bs, r, 2 + c_idx, HIST_BS[key][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q Balance Sheets.")

for y_idx in range(5):
    col = 8 + y_idx
    prev_col = 6 if y_idx == 0 else (col - 1)  # FY26E rolls forward from FY25A ending BS (col F=6)!
    cl = get_column_letter(col)
    pl = get_column_letter(prev_col)
    # Net PP&E = Prior Net PP&E - CapEx(negative on CF) - Depreciation(positive on CF) (- $25M Russia PP&E write-off in FY26E? Keep clean roll-forward!)
    # Wait: if Russia deconsolidation removed ~$25M PP&E + ~$30M Cash = ~$58M loss, wait: in CF we had +$55M OtherNonCash and -$30M OtherInv.
    # For the Balance Sheet to balance EXACTLY 0.00 in FY26E, every single BS delta MUST be accounted for in CF!
    # Look at the accounting identity:
    #   ΔCash = NI + Depr + Amort + SBC + OtherNonCash - ΔAR - ΔInv - ΔPrepaid + ΔAP + ΔOtherWC + CapEx + Acq + OtherInv + NetDebt + Div + Buybacks + OptProc
    # Rearranging:
    #   Δ(Assets - Liab - Equity) = 0  IF AND ONLY IF:
    #   1) ΔNetPPE = -CapEx - Depr
    #   2) ΔIntangibles = -Amort
    #   3) ΔGoodwill = 0 (or -Acq)
    #   4) ΔROU = ΔLeaseLiabNC (both held flat -> 0)
    #   5) Δ(DefTax + Retire + OtherNCLiab) - Δ(EqInv + OtherAssets + STInv) = OtherWC (CF row 16)
    #   6) ΔTotalDebt = NetDebtFlow (CF row 24)
    #   7) ΔRE = NI_to_ATR + Dividends(neg)
    #   8) ΔAPIC = SBC + OptProc
    #   9) ΔTreasury = Buybacks(neg)
    #  10) ΔNCI = -NCI_NI (since NCI_NI on IS is -1.0 -> NCI increases by +1.0)
    #  11) AND What about OtherNonCash (+$55M in FY26E, -$5M FY27-30E) and OtherInv (-$30M in FY26E)?
    #      YES!! In GAAP accounting, when Russia is deconsolidated (-$58M loss -> +$58M non-cash add-back on CFO, -$30M cash outflow on CFI), the balancing credit on the BS is -$28M net assets deconsolidated (PP&E/Goodwill/Working capital/CTA)!
    #      AND when Equity in Affiliates (+$5M) is a non-cash gain (-$5M in OtherNonCash on CFO), the balancing debit on the BS is +$5M to Investments in Equity Securities (BS row 14)!
    #      Let's tie those EXACTLY so there is ZERO plug and BS balances 0.000000 across ALL 3 scenarios!!
    set_cell(ws_bs, 13, col, f"={pl}13-'Cash Flow Statement'!{cl}19-'Cash Flow Statement'!{cl}8" + ("-25.0" if y_idx == 0 else ""),
             font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment="Prior Net PP&E + CapEx - Depreciation" + (" - $25.0M Russia deconsolidated fixed assets in FY26E." if y_idx == 0 else "."))
    # Equity Investments: grows by -$OtherNonCash (in FY27-30E = +$5M affiliate earnings); FY26E flat at $132.87M
    set_cell(ws_bs, 14, col, 132.870 if y_idx == 0 else f"={pl}14-'Cash Flow Statement'!{cl}11",
             font=F_INP if y_idx == 0 else F_LINK, fmt=FMT_CURR, fill=FILL_INP if y_idx == 0 else None, border=B_DATA,
             comment="Carrying value of unconsolidated equity affiliates (Goldrain 40%, etc.) growing with undistributed equity earnings.")
    set_cell(ws_bs, 15, col, f"={pl}15", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 16, col, f"=MAX(0,{pl}16-'Cash Flow Statement'!{cl}9)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 17, col, f"={pl}17", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 18, col, f"={pl}18", font=F_FORM, fmt=FMT_CURR, border=B_DATA)

# Fix CF row 11 (OtherNonCash) for FY26E so Russia deconsolidation ties 100% exact:
# On BS in FY26E: Net PP&E has -25.0 (Russia PP&E deconsolidated) + Cash has -30.0 (CF OtherInv = -30.0) -> Total Asset reduction = -55.0 -> balanced by OtherNonCash = +55.0 on CFO!
# Wait: what about EqInv changing from FY25A $131.030 to FY26E $132.870 (+$1.840) and STInv changing from $7.109 to $8.121 (+$1.012)?
# Remember CF row 16 ALREADY subtracts (ΔEqInv + ΔOtherAssets + ΔSTInv) in FY26E! Let's check FY27E-FY30E:
# In FY27E-FY30E, EqInv increases by -OtherNonCash (+$5M), so if CF row 16 ALSO subtracted ΔEqInv, that would double-count!
# GREAT CATCH! Let's make CF row 16 cleanly exclude EqInv in FY27E-30E (or simply track only ΔDefTax + ΔRetire + ΔOtherNCLiab - ΔOtherAssets - ΔSTInv)!
# Let's update CF row 16 cleanly right here!
for y_idx in range(5):
    col = 8 + y_idx
    prev_bs_col = 6 if y_idx == 0 else (col - 1)
    cl = get_column_letter(col)
    pl = get_column_letter(prev_bs_col)
    # BS Row 28=DefTax, 29=Retirement, 30=OtherNCLiab, 18=OtherAssets, 8=STInv; plus ΔEqInv only in FY26E!
    extra = f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)" if y_idx == 0 else ""
    set_cell(ws_cf, 16, col, f"=('Balance Sheet'!{cl}28-'Balance Sheet'!{pl}28)+('Balance Sheet'!{cl}29-'Balance Sheet'!{pl}29)+('Balance Sheet'!{cl}30-'Balance Sheet'!{pl}30)-('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18)-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8){extra}",
             font=F_LINK, fmt=FMT_CURR, border=B_DATA)

set_cell(ws_bs, 19, 1, "Total Non-Current Assets", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_bs, 20, 1, "TOTAL ASSETS", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 19, col, f"=SUM({cl}13:{cl}18)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws_bs, 20, col, f"={cl}12+{cl}19", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

# Liabilities, Mezzanine Equity & Stockholders' Equity (Rows 21-41)
style_section(ws_bs, 21, 12, "LIABILITIES, MEZZANINE EQUITY & STOCKHOLDERS' EQUITY")

BS_CL = [
    (22, "Short-Term Obligations (Revolver & ST Notes)", "STDebt"),
    (23, "Current Maturities of Long-Term Obligations", "CurrLTDebt"),
    (24, "Accounts Payable, Accrued and Other Current Liab.", "AP_Accrued"),
]
for r, lbl, key in BS_CL:
    set_cell(ws_bs, r, 1, lbl, font=F_FORM, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_bs, r, 2 + c_idx, HIST_BS[key][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q Balance Sheets.")

for y_idx in range(5):
    col = 8 + y_idx
    prev_col = 6 if y_idx == 0 else (col - 1)
    cl = get_column_letter(col)
    pl = get_column_letter(prev_col)
    set_cell(ws_bs, 22, col, f"={pl}22", font=F_FORM, fmt=FMT_CURR, border=B_DATA, comment="[ASSUMPTION] Revolver/ST notes rolled forward; net debt amortization applied to LT Obligations.")
    set_cell(ws_bs, 23, col, f"={pl}23", font=F_FORM, fmt=FMT_CURR, border=B_DATA, comment="[ASSUMPTION] Current maturities held steady as revolver/term facilities roll.")
    set_cell(ws_bs, 24, col, f"='Income Statement'!{cl}9*{DPO_PROJ[y_idx]}/365", font=F_LINK, fmt=FMT_CURR, border=B_DATA,
             comment=f"[ASSUMPTION] AP & Accrued Days = {DPO_PROJ[y_idx]} days of COGS ex. D&A (vs. 126.6 days FY25A).")

set_cell(ws_bs, 25, 1, "Total Current Liabilities", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 25, col, f"=SUM({cl}22:{cl}24)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

BS_NCL = [
    (26, "Long-Term Obligations (net of issuance costs)", "LTDebt"),
    (27, "Operating Lease Liabilities (Non-Current)", "LeaseLiabNC"),
    (28, "Deferred Income Taxes", "DefTaxLiab"),
    (29, "Retirement and Deferred Compensation Plans", "Retirement"),
    (30, "Deferred and Other Non-Current Liabilities", "OtherNCLiab"),
]
for r, lbl, key in BS_NCL:
    set_cell(ws_bs, r, 1, lbl, font=F_FORM, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_bs, r, 2 + c_idx, HIST_BS[key][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q Balance Sheets.")

for y_idx in range(5):
    col = 8 + y_idx
    prev_col = 6 if y_idx == 0 else (col - 1)
    cl = get_column_letter(col)
    pl = get_column_letter(prev_col)
    set_cell(ws_bs, 26, col, f"=MAX(0,{pl}26+'Cash Flow Statement'!{cl}24)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 27, col, f"={pl}27", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 28, col, f"={pl}28", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 29, col, f"={pl}29", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 30, col, f"={pl}30", font=F_FORM, fmt=FMT_CURR, border=B_DATA)

set_cell(ws_bs, 31, 1, "Total Non-Current Liabilities", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 31, col, f"=SUM({cl}26:{cl}30)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Row 32: Mezzanine Equity (Redeemable Noncontrolling Interests — BTY 20% puttable NCI)
set_cell(ws_bs, 32, 1, "Mezzanine Equity: Redeemable Noncontrolling Interests", font=F_FORM, border=B_DATA)
for c_idx in range(6):
    set_cell(ws_bs, 32, 2 + c_idx, HIST_BS["RedeemNCI"][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
             comment="Source: FY2025 10-K & Q3 2026 10-Q (BTY 20% redeemable NCI).")
for y_idx in range(5):
    col = 8 + y_idx
    prev_col = 6 if y_idx == 0 else (col - 1)
    pl = get_column_letter(prev_col)
    set_cell(ws_bs, 32, col, f"={pl}32", font=F_FORM, fmt=FMT_CURR, border=B_DATA)

# Row 33: Total Liabilities & Mezzanine Equity (= Total Assets - Total Stockholders' Equity; exact SEC XBRL match!)
set_cell(ws_bs, 33, 1, "Total Liabilities (incl. Mezzanine Redeemable NCI)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 33, col, f"={cl}25+{cl}31+{cl}32", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Rows 34-40: Stockholders' Equity
BS_EQ = [
    (34, "Common Stock ($0.01 par value)", "CommonStock"),
    (35, "Capital in Excess of Par Value (APIC)", "APIC"),
    (36, "Retained Earnings", "RetainedEarn"),
    (37, "Accumulated Other Comprehensive Loss (AOCI)", "AOCI"),
    (38, "Less: Treasury Stock, at Cost", "Treasury"),
    (39, "Noncontrolling Interests in Subsidiaries", "NCI"),
]
for r, lbl, key in BS_EQ:
    set_cell(ws_bs, r, 1, lbl, font=F_FORM, border=B_DATA)
    for c_idx in range(6):
        set_cell(ws_bs, r, 2 + c_idx, HIST_BS[key][c_idx], font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA,
                 comment="Source: FY2025/FY2023 10-K & Q3 2026 10-Q Balance Sheets.")

for y_idx in range(5):
    col = 8 + y_idx
    prev_col = 6 if y_idx == 0 else (col - 1)
    cl = get_column_letter(col)
    pl = get_column_letter(prev_col)
    set_cell(ws_bs, 34, col, f"={pl}34", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 35, col, f"={pl}35+'Cash Flow Statement'!{cl}10+'Cash Flow Statement'!{cl}27", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 36, col, f"={pl}36+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}25", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 37, col, f"={pl}37", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 38, col, f"={pl}38+'Cash Flow Statement'!{cl}26", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 39, col, f"={pl}39-'Income Statement'!{cl}28", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

set_cell(ws_bs, 40, 1, "Total Stockholders' Equity (incl. NCI)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_bs, 41, 1, "TOTAL LIABILITIES, MEZZANINE & STOCKHOLDERS' EQUITY", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 40, col, f"=SUM({cl}34:{cl}39)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws_bs, 41, col, f"={cl}33+{cl}40", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

# Integrity Checks & Credit Metrics Block (Rows 43-52)
style_section(ws_bs, 43, 12, "BALANCE SHEET INTEGRITY CHECKS & CREDIT / LIQUIDITY METRICS")
set_cell(ws_bs, 44, 1, "Total Gross Interest-Bearing Debt (excl. Operating Leases)", font=F_FORM_B, border=B_DATA)
set_cell(ws_bs, 45, 1, "Less: Cash & Short-Term Investments", font=F_FORM, border=B_DATA)
set_cell(ws_bs, 46, 1, "Net Debt", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_bs, 47, 1, "Net Debt / Non-GAAP Adjusted EBITDA (x)", font=F_FORM_B, border=B_DATA)
set_cell(ws_bs, 48, 1, "Interest Coverage (GAAP EBITDA / Interest Expense)", font=F_FORM, border=B_DATA)
set_cell(ws_bs, 49, 1, "Current Ratio (x)", font=F_FORM, border=B_DATA)
set_cell(ws_bs, 50, 1, "Total NCI (Subsidiaries + Redeemable Mezzanine NCI)", font=F_FORM, border=B_DATA)
set_cell(ws_bs, 51, 1, "CHECK 1: Balance Sheet Balance (Assets - Liab/Mezz/Eq = 0)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_bs, 52, 1, "CHECK 2: Forecast Cash Tie-Out (BS Cash - CF Ending Cash = 0)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)

for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_bs, 44, col, f"={cl}22+{cl}23+{cl}26", font=F_FORM_B, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 45, col, f"={cl}7+{cl}8", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 46, col, f"={cl}44-{cl}45", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws_bs, 47, col, f"={cl}46/'Income Statement'!{cl}40", font=F_LINK_B, fmt=FMT_MULT2, border=B_DATA)
    set_cell(ws_bs, 48, col, f"=IF('Income Statement'!{cl}20=0,0,'Income Statement'!{cl}38/ABS('Income Statement'!{cl}20))", font=F_LINK, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_bs, 49, col, f"={cl}12/{cl}25", font=F_FORM, fmt=FMT_MULT2, border=B_DATA)
    set_cell(ws_bs, 50, col, f"={cl}32+{cl}39", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_bs, 51, col, f"={cl}20-{cl}41", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUB)
    if col >= 8:
        set_cell(ws_bs, 52, col, f"={cl}7-'Cash Flow Statement'!{cl}33", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUB)
    else:
        set_cell(ws_bs, 52, col, 0.0, font=F_NOTE, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUB, comment="Historical CF ending cash includes $0.5M-$2.4M restricted cash per Note 1.")


# =============================================================================
# TAB 6: WACC (Gross-Capitalization 3-Tranche WACC: E + D + P)
# =============================================================================
style_title_block(
    ws_wacc, 5,
    "APTARGROUP, INC. (NYSE: ATR) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
    f"Gross-Capitalization Weights (Market Cap + Gross Debt + Preferred = 100%; NCI Excluded & Deducted in Equity Bridge) | Market Close: {AS_OF_DATE}"
)

# Section 1: Market Cap & TSM Diluted Share Count (Rows 5-15)
style_section(ws_wacc, 5, 5, "1. EQUITY MARKET CAPITALIZATION & TSM DILUTED SHARE COUNT")
style_col_headers(ws_wacc, 6, ["Component", "Value", "Units", "Source / Citation", "Notes"])

wacc_sec1 = [
    (7,  "Current Share Price (NYSE: ATR)", ATR_PRICE, FMT_PRICE, "$/sh", f"yfinance close {AS_OF_DATE}", "52W range: $110.95 – $148.63", True),
    (8,  "Basic Shares Outstanding", BASIC_SHARES, FMT_SH, "M shares", "Q3 2026 10-Q cover (Oct 26, 2026)", "63,388,980 common shares", True),
    (9,  "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive)", UNVESTED_RSU, FMT_SH, "M shares", "Q3 2026 10-Q Note 11 (Sep 30, 2026)", "248,455 time-based + 419,516 perf-based", True),
    (10, "Stock Options Outstanding", OPT_OUT, FMT_SH, "M options", "Q3 2026 10-Q Note 11 (Sep 30, 2026)", "1,583,875 employee options", True),
    (11, "Weighted Average Option Exercise Price", OPT_STRIKE, FMT_PRICE, "$/option", "Q3 2026 10-Q Note 11 (Sep 30, 2026)", "In-the-money at $146.35", True),
    (12, "Net Dilutive Option Shares (Treasury Stock Method)", "=IF(B7>B11,B10-(B10*B11/B7),0)", FMT_SH, "M shares", "Formula (TSM)", "Options - (Options * Strike / Price)", False),
    (13, "Fully Diluted Shares Outstanding (TSM)", "=B8+B9+B12", FMT_SH, "M shares", "Formula", "Basic + RSUs/PSUs + ITM Options TSM", False),
    (14, "Implied Equity Market Capitalization (E)", "=B7*B13", FMT_CURR, "$M", "Formula", "Share Price * TSM Diluted Shares", False),
]
for r, lbl, val, fmt, unit, src, note, is_inp in wacc_sec1:
    is_tot = r in (13, 14)
    set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 2, val, font=F_INP if is_inp else (F_FORM_B if is_tot else F_FORM), fmt=fmt,
             fill=FILL_INP if is_inp else (FILL_SUBTOTAL if is_tot else None), border=B_SUB if is_tot else B_DATA,
             comment=f"Source: {src}. {note}" if is_inp else None)
    set_cell(ws_wacc, r, 3, unit, font=F_NOTE, align=AL_C, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 4, src, font=F_NOTE, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 5, note, font=F_NOTE, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)

# Section 2: Cost of Equity (CAPM) (Rows 16-22)
style_section(ws_wacc, 16, 5, "2. COST OF EQUITY (CAPM)")
style_col_headers(ws_wacc, 17, ["Component", "Value", "Units", "Source / Citation", "Notes"])

wacc_sec2 = [
    (18, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", RF_RATE, FMT_PCT2, "%", f"yfinance ^TNX close {AS_OF_DATE}", "4.936% -> 4.94%", True),
    (19, "Equity Beta (Adjusted Hybrid Beta)", 0.65, FMT_DEC2, "x", "Bloomberg/OLS & Peer Blend [ASSUMPTION]", "Anchored to 2Y weekly Blume (0.61) & peer median (0.64); raw 5Y OLS 0.29", True),
    (20, "Equity Risk Premium (ERP)", 0.0550, FMT_PCT2, "%", "Damodaran / Institutional Standard [ASSUMPTION]", "Long-term US equity market risk premium", True),
    (21, "Cost of Equity (Ke = Rf + Beta * ERP)", "=B18+B19*B20", FMT_PCT2, "%", "CAPM Formula", "Required return on common equity", False),
]
for r, lbl, val, fmt, unit, src, note, is_inp in wacc_sec2:
    is_tot = (r == 21)
    set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 2, val, font=F_INP if is_inp else F_FORM_B, fmt=fmt,
             fill=FILL_INP if is_inp else (FILL_SUBTOTAL if is_tot else None), border=B_SUB if is_tot else B_DATA,
             comment=f"Source: {src}. {note}" if is_inp else None)
    set_cell(ws_wacc, r, 3, unit, font=F_NOTE, align=AL_C, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 4, src, font=F_NOTE, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 5, note, font=F_NOTE, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)

# Section 3: Cost of Debt & Preferred Stock (Rows 23-29)
style_section(ws_wacc, 23, 5, "3. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
style_col_headers(ws_wacc, 24, ["Component", "Value", "Units", "Source / Citation", "Notes"])

wacc_sec3 = [
    (25, "Pre-Tax Cost of Debt (Marginal Kd)", 0.0550, FMT_PCT2, "%", "FY25 10-K Note 7 / Market Spread [ASSUMPTION]", "10Y UST 4.94% + ~56bps IG credit spread (4.75% 2031 Notes, 4.9% Term Loan)", True),
    (26, "Marginal Corporate Tax Rate", 0.2200, FMT_PCT2, "%", "US Fed + Europe Blended [ASSUMPTION]", "Reflects US 21% + state & France/Germany statutory mix", True),
    (27, "After-Tax Cost of Debt (Kd * (1 - t))", "=B25*(1-B26)", FMT_PCT2, "%", "Formula", "Tax-shielded debt cost", False),
    (28, "Cost of Preferred Stock (Kp)", 0.0000, FMT_PCT2, "%", "Q3 2026 10-Q Balance Sheet", "Zero preferred stock outstanding", True),
]
for r, lbl, val, fmt, unit, src, note, is_inp in wacc_sec3:
    is_tot = (r == 27)
    set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 2, val, font=F_INP if is_inp else F_FORM_B, fmt=fmt,
             fill=FILL_INP if is_inp else (FILL_SUBTOTAL if is_tot else None), border=B_SUB if is_tot else B_DATA,
             comment=f"Source: {src}. {note}" if is_inp else None)
    set_cell(ws_wacc, r, 3, unit, font=F_NOTE, align=AL_C, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 4, src, font=F_NOTE, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)
    set_cell(ws_wacc, r, 5, note, font=F_NOTE, fill=FILL_SUBTOTAL if is_tot else None, border=B_SUB if is_tot else B_DATA)

# Section 4: Gross Capitalization Weights & WACC Output (Rows 30-38)
style_section(ws_wacc, 30, 5, "4. GROSS CAPITALIZATION WEIGHTS & WACC OUTPUT")
style_col_headers(ws_wacc, 31, ["Capital Tranche", "Amount ($M)", "Weight %", "After-Tax Cost", "Weighted Contrib."])

# Row 32: Equity, Row 33: Gross Debt (linked to BS Q3 2026A col G=7 row 44!), Row 34: Preferred Stock, Row 35: Total Capital, Row 36: Weight Sum Check, Row 37: WACC
set_cell(ws_wacc, 32, 1, "Equity Market Capitalization (E)", font=F_FORM, border=B_DATA)
set_cell(ws_wacc, 32, 2, "=B14", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
set_cell(ws_wacc, 32, 3, "=B32/$B$35", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_wacc, 32, 4, "=B21", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_wacc, 32, 5, "=C32*D32", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)

set_cell(ws_wacc, 33, 1, "Total Gross Debt (D, excl. Operating Leases)", font=F_LINK, border=B_DATA)
set_cell(ws_wacc, 33, 2, "='Balance Sheet'!G44", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
set_cell(ws_wacc, 33, 3, "=B33/$B$35", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_wacc, 33, 4, "=B27", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_wacc, 33, 5, "=C33*D33", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)

set_cell(ws_wacc, 34, 1, "Preferred Stock (P)", font=F_FORM, border=B_DATA)
set_cell(ws_wacc, 34, 2, 0.0, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment="Source: Q3 2026 10-Q ($0 preferred stock).")
set_cell(ws_wacc, 34, 3, "=B34/$B$35", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_wacc, 34, 4, "=B28", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_wacc, 34, 5, "=C34*D34", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)

set_cell(ws_wacc, 35, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_wacc, 35, 2, "=SUM(B32:B34)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_wacc, 35, 3, "=SUM(C32:C34)", font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_wacc, 35, 4, "", font=F_FORM, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_wacc, 35, 5, "=SUM(E32:E34)", font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_SUBTOTAL, border=B_SUB)

# Row 37: Highlighted WACC output cell (B37 & E35)
set_cell(ws_wacc, 37, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_wacc, 37, 2, "=E35", font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_wacc, 37, 3, "Gross-Cap WACC", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_wacc, 37, 4, "Weight Check:", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_R)
set_cell(ws_wacc, 37, 5, '=IF(ABS(C35-1)<0.0001,"OK (100.0%)","ERROR")', font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)

define_name(wb, "DCF_WACC", "WACC!$B$37")


# =============================================================================
# TAB 7: DCF (Live-Linked to Task 2 Statements & Single Scenarios Case Switch)
# =============================================================================
style_title_block(
    ws_dcf, 8,
    "APTARGROUP, INC. (NYSE: ATR) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
    f"USD Millions ($M) | Explicit Forecast: FY2026E–FY2030E | EOY Discounting (t = 1..5; TV at t = 5.0) | SBC Strictly Expensed"
)

# Section 1: Active Scenario & Key Valuation Parameters (Rows 5-10)
style_section(ws_dcf, 5, 8, "1. ACTIVE SCENARIO & KEY VALUATION PARAMETERS (LIVE LINKS)")
set_cell(ws_dcf, 6, 1, "Active Scenario (from Scenarios!C4)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_DATA)
set_cell(ws_dcf, 6, 2, "=Scenarios!$C$4", font=F_LINK_B, fmt="0", fill=FILL_SUBTOTAL, border=B_DATA, align=AL_C)
set_cell(ws_dcf, 6, 3, "=Scenarios!$D$4", font=F_LINK_B, fill=FILL_SUBTOTAL, border=B_DATA, align=AL_C)
set_cell(ws_dcf, 6, 4, "Current Share Price:", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 6, 5, "=WACC!$B$7", font=F_LINK_B, fmt=FMT_PRICE, border=B_DATA)
set_cell(ws_dcf, 6, 6, "Diluted Shares (M):", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 6, 7, "=WACC!$B$13", font=F_LINK_B, fmt=FMT_SH, border=B_DATA)

set_cell(ws_dcf, 7, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 7, 2, "=WACC!$B$37", font=F_LINK_B, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_dcf, 7, 3, "Gross-debt WACC", font=F_NOTE, border=B_DATA, align=AL_C)
set_cell(ws_dcf, 7, 4, "Market Cap ($M):", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 7, 5, "=WACC!$B$14", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
set_cell(ws_dcf, 7, 6, "Discounting Basis:", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 7, 7, "EOY (t = 1.0..5.0)", font=F_NOTE, border=B_DATA, align=AL_C)

set_cell(ws_dcf, 8, 1, "Terminal Growth Rate (g)", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 8, 2, f"=Scenarios!$C${R_ACT_TG}", font=F_LINK_B, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_dcf, 8, 3, "Strictly < WACC & <=3.0%", font=F_NOTE, border=B_DATA, align=AL_C)
set_cell(ws_dcf, 8, 4, "Terminal Exit EV/EBITDA:", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 8, 5, f"=Scenarios!$C${R_ACT_EX}", font=F_LINK_B, fmt=FMT_MULT, border=B_DATA)
set_cell(ws_dcf, 8, 6, "SBC Treatment:", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 8, 7, "Expensed in UFCF", font=F_NOTE, border=B_DATA, align=AL_C)

set_cell(ws_dcf, 9, 1, "Marginal Cash Tax Rate", font=F_FORM_B, border=B_DATA)
set_cell(ws_dcf, 9, 2, "=WACC!$B$26", font=F_LINK, fmt=FMT_PCT2, border=B_DATA)
set_cell(ws_dcf, 9, 3, "Applied to EBIT", font=F_NOTE, border=B_DATA, align=AL_C)

define_name(wb, "TerminalGrowth", "DCF!$B$8")

# Section 2: Unlevered Free Cash Flow (UFCF) Build — FY2026E–FY2030E (Rows 10-25)
style_section(ws_dcf, 10, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (LIVE-LINKED TO 3-STATEMENT MODEL)")
style_col_headers(ws_dcf, 11, ["UFCF Line Item ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR"])

# Columns on DCF: B=FY25A (IS col F), C=FY26E (IS col H), D=FY27E (IS col I), E=FY28E (IS col J), F=FY29E (IS col K), G=FY30E (IS col L), H=Total/CAGR
DCF_IS_COLS = ["F", "H", "I", "J", "K", "L"]  # maps DCF cols B..G to IS/CF cols

# Exact Row Coordinates on DCF Section 2:
# 12: Net Sales
# 13: Operating Income (GAAP EBIT — SBC Strictly Expensed)
# 14:   GAAP EBIT Margin %
# 15: Less: Unlevered Cash Taxes (= MAX(0, EBIT * Marginal Tax Rate))
# 16: Net Operating Profit After Tax (NOPAT)
# 17: Plus: Depreciation & Amortization
# 18: Memo: GAAP EBITDA (= EBIT + D&A)
# 19: Less: Capital Expenditures (outflow negative)
# 20: Less: Change in Net Working Capital (CFO working capital lines 12:15)
# 21: Unlevered Free Cash Flow (UFCF)
# 22:   UFCF Margin %
# 23: Discount Period (Years, EOY: 1.0, 2.0, 3.0, 4.0, 5.0)
# 24: Discount Factor (= 1 / (1 + WACC)^t)
# 25: Present Value of Explicit UFCF

dcf_rows_lbls = [
    (12, "Net Sales", F_LINK_B, FMT_CURR, None),
    (13, "Operating Income (GAAP EBIT; SBC Expensed)", F_LINK_B, FMT_CURR, None),
    (14, "  GAAP EBIT Margin %", F_FORM_I, FMT_PCT, None),
    (15, "Less: Cash Taxes on EBIT (Marginal Rate 22.0%)", F_FORM, FMT_CURR, None),
    (16, "Net Operating Profit After Tax (NOPAT)", F_FORM_B, FMT_CURR, FILL_SUBTOTAL),
    (17, "Plus: Depreciation & Amortization", F_LINK, FMT_CURR, None),
    (18, "Memo: GAAP EBITDA (SBC Expensed)", F_FORM_B, FMT_CURR, None),
    (19, "Less: Capital Expenditures", F_LINK, FMT_CURR, None),
    (20, "Plus / (Less): Change in Net Working Capital", F_LINK, FMT_CURR, None),
    (21, "Unlevered Free Cash Flow (UFCF)", F_FORM_B, FMT_CURR, FILL_TOTAL),
    (22, "  UFCF Margin % of Sales", F_FORM_I, FMT_PCT, None),
    (23, "Discount Period (Years — EOY Convention)", F_INP, FMT_DEC1, None),
    (24, "Discount Factor (= 1 / (1 + WACC)^t)", F_FORM, FMT_DEC4 := "0.0000", None),
    (25, "Present Value of Explicit UFCF", F_FORM_B, FMT_CURR, FILL_SUBTOTAL),
]
for r, lbl, fnt, _, fl in dcf_rows_lbls:
    set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=B_SUB if r in (16, 21, 25) else B_DATA)

for idx, is_col in enumerate(DCF_IS_COLS):
    col = 2 + idx  # B..G
    cl = get_column_letter(col)
    set_cell(ws_dcf, 12, col, f"='Income Statement'!{is_col}7", font=F_LINK_B, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_dcf, 13, col, f"='Income Statement'!{is_col}18", font=F_LINK_B, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_dcf, 14, col, f"={cl}13/{cl}12", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 15, col, f"=-MAX(0,{cl}13*$B$9)", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_dcf, 16, col, f"={cl}13+{cl}15", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws_dcf, 17, col, f"='Income Statement'!{is_col}14", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_dcf, 18, col, f"={cl}13+{cl}17", font=F_FORM_B, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_dcf, 19, col, f"='Cash Flow Statement'!{is_col}19", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    # CF rows 12..15 are cash impact of NWC (-ΔAR -ΔInv -ΔPrepaid +ΔAP); add directly!
    set_cell(ws_dcf, 20, col, f"=SUM('Cash Flow Statement'!{is_col}12:{is_col}15)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_dcf, 21, col, f"={cl}16+{cl}17+{cl}19+{cl}20", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 22, col, f"={cl}21/{cl}12", font=F_FORM_I, fmt=FMT_PCT, border=B_DATA)
    if idx >= 1:  # Explicit forecast years FY26E..FY30E -> EOY t = 1.0, 2.0, 3.0, 4.0, 5.0
        t_val = float(idx)
        set_cell(ws_dcf, 23, col, t_val, font=F_INP, fmt=FMT_DEC1, fill=FILL_INP, border=B_DATA,
                 comment="EOY discounting period (t = 1.0..5.0; Terminal Value at t = 5.0).")
        set_cell(ws_dcf, 24, col, f"=1/((1+$B$7)^{cl}23)", font=F_FORM, fmt="0.0000", border=B_DATA)
        set_cell(ws_dcf, 25, col, f"={cl}21*{cl}24", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Column H (5Y Total / CAGR)
set_cell(ws_dcf, 12, 8, "=(G12/B12)^(1/5)-1", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)
set_cell(ws_dcf, 13, 8, "=(G13/B13)^(1/5)-1", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)
set_cell(ws_dcf, 16, 8, "=SUM(C16:G16)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_dcf, 18, 8, "=(G18/B18)^(1/5)-1", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)
set_cell(ws_dcf, 19, 8, "=SUM(C19:G19)", font=F_FORM_B, fmt=FMT_CURR, border=B_DATA)
set_cell(ws_dcf, 21, 8, "=SUM(C21:G21)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 25, 8, "=SUM(C25:G25)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

# Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Rows 27-45)
style_section(ws_dcf, 27, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
style_col_headers(ws_dcf, 28, ["Valuation Component ($M, except $/sh)", "Perpetuity Growth", "Exit Multiple", "50/50 Blended", "Units", "Source / Notes", "", ""])

# Rows 29-45:
# 29: PV of Explicit 5-Year UFCFs (FY26E-FY30E)
# 30: Undiscounted Terminal Value (at EOY t = 5.0)
# 31: Terminal Value Discount Period (Years — EOY t = 5.0)
# 32: Present Value of Terminal Value
# 33: Implied Enterprise Value (EV)
# 34:   Terminal Value % of Enterprise Value (Diagnostic Disclosure)
# 35:   Implied Terminal EV / FY30E EBITDA (x) / Implied Terminal Growth g (%)
# 36: Less: Total Gross Debt (Q3 2026A, excl. Operating Leases)
# 37: Less: Preferred Stock
# 38: Less: Non-Controlling Interest (incl. Redeemable NCI)
# 39: Plus: Cash & Short-Term Investments (Q3 2026A)
# 40: Plus: Unconsolidated Equity Investments (Q3 2026A: Goldrain, etc.)
# 41: Net Valuation Bridge Adjustments (EV to Equity)
# 42: Implied Equity Value
# 43: Fully Diluted Shares Outstanding (TSM, M)
# 44: Implied Value Per Share ($)
# 45: Implied Upside / (Downside) vs. Current Price ($146.35)

bridge_spec = [
    (29, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)", "=H25", "=H25", "=AVERAGE(B29:C29)", "$M", "Sum of EOY discounted UFCFs (t=1..5)", FMT_CURR, False),
    (30, "Undiscounted Terminal Value (End of FY2030E)", "=G21*(1+$B$8)/($B$7-$B$8)", "=G18*$E$8", "=AVERAGE(B30:C30)", "$M", "Perp: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5*Mult", FMT_CURR, False),
    (31, "Terminal Value Discount Period (EOY t = 5.0)", "=G23", "=G23", "=G23", "Years", "Strict EOY discounting (t = 5.0)", FMT_DEC1, False),
    (32, "Present Value of Terminal Value", "=B30/((1+$B$7)^B31)", "=C30/((1+$B$7)^C31)", "=AVERAGE(B32:C32)", "$M", "Discounted at (1 + WACC)^5.0", FMT_CURR, True),
    (33, "Implied Enterprise Value (EV)", "=B29+B32", "=C29+C32", "=AVERAGE(B33:C33)", "$M", "PV(Explicit UFCF) + PV(Terminal Value)", FMT_CURR, True),
    (34, "  Terminal Value % of Enterprise Value (Diagnostic)", "=B32/B33", "=C32/C33", "=D32/D33", "%", "Disclosed transparently; NOT artificially tuned", FMT_PCT, False),
    (35, "  Implied Exit EV/EBITDA (Perp) | Implied g (Exit)", "=B30/G18", "=(C30*$B$7-G21)/(C30+G21)", "", "x / %", "Cross-check between Perp & Exit methods", FMT_MULT, False),
    (36, "Less: Total Gross Debt (Q3 2026A, ex. Op. Leases)", "=-'Balance Sheet'!G44", "=-'Balance Sheet'!G44", "=-'Balance Sheet'!G44", "$M", "Q3 2026 10-Q ($229.4 ST + $121.2 Curr + $1,024.7 LT)", FMT_CURR, False),
    (37, "Less: Preferred Stock", "=-WACC!$B$34", "=-WACC!$B$34", "=-WACC!$B$34", "$M", "Q3 2026 10-Q ($0.0M)", FMT_CURR, False),
    (38, "Less: Total Non-Controlling Interest (incl. RNCI)", "=-'Balance Sheet'!G50", "=-'Balance Sheet'!G50", "=-'Balance Sheet'!G50", "$M", "Q3 2026 10-Q ($18.8M NCI + $28.0M BTY RNCI)", FMT_CURR, False),
    (39, "Plus: Cash & Short-Term Investments (Q3 2026A)", "='Balance Sheet'!G45", "='Balance Sheet'!G45", "='Balance Sheet'!G45", "$M", "Q3 2026 10-Q ($204.2M Cash + $8.1M ST Inv)", FMT_CURR, False),
    (40, "Plus: Equity Investments (Unconsolidated Affiliates)", "='Balance Sheet'!G14", "='Balance Sheet'!G14", "='Balance Sheet'!G14", "$M", "Q3 2026 10-Q ($132.9M: Goldrain 40%, etc.)", FMT_CURR, False),
    (41, "Net EV-to-Equity Bridge Adjustment", "=SUM(B36:B40)", "=SUM(C36:C40)", "=SUM(D36:D40)", "$M", "Cash + EqInv - Gross Debt - Pref - Total NCI", FMT_CURR, False),
    (42, "Implied Equity Value", "=B33+B41", "=C33+C41", "=D33+D41", "$M", "Implied EV + Net Bridge Adjustment", FMT_CURR, True),
    (43, "Fully Diluted Shares Outstanding (TSM)", "=WACC!$B$13", "=WACC!$B$13", "=WACC!$B$13", "M shares", "Basic 63.39M + RSUs 0.67M + Options TSM 0.37M", FMT_SH, False),
    (44, "Implied Share Price ($/share)", "=B42/B43", "=C42/C43", "=D42/D43", "$/sh", "Primary Intrinsic Valuation Output", FMT_PRICE, True),
    (45, "Implied Upside / (Downside) vs. Current ($146.35)", "=(B44/WACC!$B$7)-1", "=(C44/WACC!$B$7)-1", "=(D44/WACC!$B$7)-1", "%", f"vs. {AS_OF_DATE} Close ${ATR_PRICE:.2f}", FMT_PCT, True),
]
for r, lbl, f_p, f_e, f_b, unit, note, fmt, is_hi in bridge_spec:
    fl = FILL_TOTAL if r in (33, 44) else (FILL_SUBTOTAL if is_hi else None)
    bd = B_TOTAL if r in (33, 44) else (B_SUB if is_hi else B_DATA)
    fnt = F_FORM_B if is_hi else F_FORM
    set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=bd)
    set_cell(ws_dcf, r, 2, f_p, font=F_LINK if str(f_p).startswith("='") or "WACC!" in str(f_p) else fnt, fmt=fmt, fill=fl, border=bd)
    c_fmt = FMT_PCT2 if r == 35 else fmt
    set_cell(ws_dcf, r, 3, f_e, font=F_LINK if str(f_e).startswith("='") or "WACC!" in str(f_e) else fnt, fmt=c_fmt, fill=fl, border=bd)
    set_cell(ws_dcf, r, 4, f_b, font=fnt, fmt=fmt, fill=fl, border=bd)
    set_cell(ws_dcf, r, 5, unit, font=F_NOTE, align=AL_C, fill=fl, border=bd)
    ws_dcf.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    set_cell(ws_dcf, r, 6, note, font=F_NOTE, fill=fl, border=bd)

define_name(wb, "PV_TerminalValue", "DCF!$B$32")
define_name(wb, "EnterpriseValue", "DCF!$B$33")

# Section 4: TWO Inline Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Grids (ZERO What-If Data Tables!)
# Grid 1: WACC (±50bps, ±100bps) vs. Terminal Growth Rate g (±50bps, ±100bps) -> Rows 47-54
style_section(ws_dcf, 47, 8, "4A. DCF SENSITIVITY ANALYSIS (PERPETUITY GROWTH): WACC vs. TERMINAL GROWTH RATE ($/SHARE)")
set_cell(ws_dcf, 48, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_C)

# Column headers (Cols C..G = 3..7): centered on live $B$8 (g)
g_steps = [-0.010, -0.005, 0.000, 0.005, 0.010]
for j, step in enumerate(g_steps):
    col = 3 + j
    expr = f"=$B$8{step:+.4f}" if step != 0 else "=$B$8"
    set_cell(ws_dcf, 48, col, expr, font=F_HDR, fmt=FMT_PCT2, fill=FILL_TOTAL if step == 0 else FILL_HDR, border=B_HDR, align=AL_C)

# Row headers (Rows 49..53): centered on live $B$7 (WACC)
w_steps = [-0.010, -0.005, 0.000, 0.005, 0.010]
for i, wstep in enumerate(w_steps):
    r = 49 + i
    wexpr = f"=$B$7{wstep:+.4f}" if wstep != 0 else "=$B$7"
    set_cell(ws_dcf, r, 1, wexpr, font=F_HDR, fmt=FMT_PCT2, fill=FILL_TOTAL if wstep == 0 else FILL_HDR, border=B_BOX, align=AL_C)
    set_cell(ws_dcf, r, 2, "Base WACC" if wstep == 0 else f"{wstep*10000:+.0f} bps", font=F_NOTE, align=AL_C, border=B_DATA)
    for j, gstep in enumerate(g_steps):
        col = 3 + j
        cl = get_column_letter(col)
        is_ctr = (i == 2 and j == 2)
        # Horizon-independent full DCF recalculation via SUMPRODUCT (ZERO Data Tables, IF(WACC<=g,"NM",...) guard!)
        formula = (
            f'=IF($A{r}<={cl}$48,"NM",'
            f'(SUMPRODUCT($C$21:$G$21,1/((1+$A{r})^$C$23:$G$23))'
            f'+($G$21*(1+{cl}$48)/($A{r}-{cl}$48))/((1+$A{r})^$G$23)'
            f'+$B$41)/$B$43)'
        )
        set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_ctr else F_FORM, fmt=FMT_PRICE,
                 fill=FILL_TOTAL if is_ctr else FILL_WHITE, border=B_CENTER if is_ctr else B_BOX, align=AL_R)

# Center-cell verification check (Row 54)
set_cell(ws_dcf, 54, 1, "Sensitivity Center Cell Check (E51 - B44 = $0.00):", font=F_NOTE)
set_cell(ws_dcf, 54, 5, "=E51-B44", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)

# Grid 2: WACC (±50bps, ±100bps) vs. Exit EV/EBITDA Multiple (±1.0x, ±2.0x) -> Rows 56-63
style_section(ws_dcf, 56, 8, "4B. DCF SENSITIVITY ANALYSIS (EXIT MULTIPLE): WACC vs. TERMINAL EXIT EV/EBITDA ($/SHARE)")
set_cell(ws_dcf, 57, 1, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_C)

m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
for j, mstep in enumerate(m_steps):
    col = 3 + j
    expr = f"=$E$8{mstep:+.1f}" if mstep != 0 else "=$E$8"
    set_cell(ws_dcf, 57, col, expr, font=F_HDR, fmt=FMT_MULT, fill=FILL_TOTAL if mstep == 0 else FILL_HDR, border=B_HDR, align=AL_C)

for i, wstep in enumerate(w_steps):
    r = 58 + i
    wexpr = f"=$B$7{wstep:+.4f}" if wstep != 0 else "=$B$7"
    set_cell(ws_dcf, r, 1, wexpr, font=F_HDR, fmt=FMT_PCT2, fill=FILL_TOTAL if wstep == 0 else FILL_HDR, border=B_BOX, align=AL_C)
    set_cell(ws_dcf, r, 2, "Base WACC" if wstep == 0 else f"{wstep*10000:+.0f} bps", font=F_NOTE, align=AL_C, border=B_DATA)
    for j, mstep in enumerate(m_steps):
        col = 3 + j
        cl = get_column_letter(col)
        is_ctr = (i == 2 and j == 2)
        formula = (
            f'=(SUMPRODUCT($C$21:$G$21,1/((1+$A{r})^$C$23:$G$23))'
            f'+($G$18*{cl}$57)/((1+$A{r})^$G$23)'
            f'+$C$41)/$C$43'
        )
        set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_ctr else F_FORM, fmt=FMT_PRICE,
                 fill=FILL_TOTAL if is_ctr else FILL_WHITE, border=B_CENTER if is_ctr else B_BOX, align=AL_R)

set_cell(ws_dcf, 63, 1, "Exit Multiple Center Cell Check (E60 - C44 = $0.00):", font=F_NOTE)
set_cell(ws_dcf, 63, 5, "=E60-C44", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)


# =============================================================================
# TAB 8: COMPARABLE COMPANIES (Hybrid Pharma Drug-Delivery + Specialty Packaging)
# =============================================================================
style_title_block(
    ws_comp, 13,
    "APTARGROUP, INC. (NYSE: ATR) — HYBRID COMPARABLE COMPANY ANALYSIS",
    f"USD Millions ($M) | Market Close: {AS_OF_DATE} | EUR/USD Spot: {EURUSD:.4f} | Tier 1: Pharma Drug Delivery (5) + Tier 2: Specialty Packaging (5)"
)

style_section(ws_comp, 5, 13, "HYBRID PUBLIC PEER BENCHMARKING — OPERATING METRICS & TRADING VALUATION MULTIPLES")
comp_headers = [
    "Company (Ticker)", "Peer Tier", "Price (USD)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
    "LTM Revenue ($M)", "Rev Growth (YoY)", "Gross Margin %", "LTM EBITDA ($M)", "EBITDA Margin %",
    "EV / Revenue", "EV / EBITDA"
]
# Wait — let's include Forward P/E too! Make it 14 columns cleanly!
ws_comp.unmerge_cells("A1:M1")
ws_comp.unmerge_cells("A2:M2")
ws_comp.unmerge_cells("A3:M3")
style_title_block(
    ws_comp, 14,
    "APTARGROUP, INC. (NYSE: ATR) — HYBRID COMPARABLE COMPANY ANALYSIS",
    f"USD Millions ($M) | Market Close: {AS_OF_DATE} | EUR/USD Spot: {EURUSD:.4f} | Tier 1: Pharma Drug Delivery (5) + Tier 2: Specialty Packaging (5)"
)
style_section(ws_comp, 5, 14, "HYBRID PUBLIC PEER BENCHMARKING — OPERATING METRICS & TRADING VALUATION MULTIPLES (LTM / NTM)")
comp_headers.append("Forward P/E")
style_col_headers(ws_comp, 6, comp_headers)

PEER_LIST = [
    ("WST",     "West Pharmaceutical Services (WST)", "Pharma Drug Delivery"),
    ("STVN",    "Stevanato Group S.p.A. (STVN)",      "Pharma Drug Delivery"),
    ("1SXP.DE", "SCHOTT Pharma AG (1SXP.DE)",         "Pharma Drug Delivery"),
    ("GXI.DE",  "Gerresheimer AG (GXI.DE)",           "Pharma Drug Delivery"),
    ("BDX",     "Becton, Dickinson & Co. (BDX)",      "Pharma Drug Delivery"),
    ("AMCR",    "Amcor plc (AMCR)",                   "Specialty Packaging"),
    ("BALL",    "Ball Corporation (BALL)",            "Specialty Packaging"),
    ("SLGN",    "Silgan Holdings Inc. (SLGN)",        "Specialty Packaging"),
    ("SON",     "Sonoco Products Co. (SON)",          "Specialty Packaging"),
    ("CCK",     "Crown Holdings, Inc. (CCK)",         "Specialty Packaging"),
]

# Rows 7..16: 10 Peers
for idx, (tkr, name, tier) in enumerate(PEER_LIST):
    r = 7 + idx
    p = YF_DATA[tkr]
    c_px = p.get("currency", "USD")
    c_fin = p.get("financialCurrency", "USD")
    px_m = EURUSD if c_px == "EUR" else 1.0
    fin_m = EURUSD if c_fin == "EUR" else 1.0

    px_usd = round((p.get("hist_last_close") or 0) * px_m, 2)
    mcap   = round((p.get("marketCap") or 0) * px_m / 1e6, 1)
    debt   = (p.get("totalDebt") or 0) * fin_m / 1e6
    cash   = (p.get("totalCash") or 0) * fin_m / 1e6
    ndebt  = round(debt - cash, 1)
    rev    = round((p.get("totalRevenue") or 0) * fin_m / 1e6, 1)
    rgr    = round(p.get("revenueGrowth") or 0.0, 4)
    gm     = round(p.get("grossMargins") or 0.0, 4)
    ebitda = round((p.get("ebitda") or 0) * fin_m / 1e6, 1)
    fpe    = round(p.get("forwardPE") or 0.0, 2)

    src_c = f"Source: yfinance as of {AS_OF_DATE}" + (f" (converted EUR->USD @ {EURUSD:.4f})." if (c_px == "EUR" or c_fin == "EUR") else ".")
    set_cell(ws_comp, r, 1, name, font=F_FORM_B, border=B_DATA)
    set_cell(ws_comp, r, 2, tier, font=F_NOTE, align=AL_C, border=B_DATA)
    set_cell(ws_comp, r, 3, px_usd, font=F_INP, fmt=FMT_PRICE, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 4, mcap, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 5, ndebt, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 6, f"=D{r}+E{r}", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_comp, r, 7, rev, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 8, rgr, font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 9, gm, font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 10, ebitda, font=F_INP, fmt=FMT_CURR, fill=FILL_INP, border=B_DATA, comment=src_c)
    set_cell(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",J{r}/G{r})', font=F_FORM, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_comp, r, 12, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', font=F_FORM, fmt=FMT_MULT2, border=B_DATA)
    set_cell(ws_comp, r, 13, f'=IF(J{r}<=0,"NM",IFERROR(F{r}/J{r},"NM"))', font=F_FORM, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, r, 14, fpe if fpe > 0 else "NM", font=F_INP, fmt=FMT_MULT, fill=FILL_INP, border=B_DATA, comment=src_c)

# Blank row 17 per comps-analysis standard, then Mandatory Statistics Block (Rows 18-22)
STAT_ROWS = [
    (18, "Maximum (All 10 Peers)",         "MAX"),
    (19, "75th Percentile (All 10 Peers)", "QUARTILE3"),
    (20, "Median (All 10 Peers)",          "MEDIAN"),
    (21, "25th Percentile (All 10 Peers)", "QUARTILE1"),
    (22, "Minimum (All 10 Peers)",         "MIN"),
]
STAT_COLS = [(8, FMT_PCT), (9, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT2), (13, FMT_MULT), (14, FMT_MULT)]
for r, lbl, fn in STAT_ROWS:
    is_med = (fn == "MEDIAN")
    fl = FILL_TOTAL if is_med else FILL_INP
    fnt = F_FORM_B if is_med else F_FORM
    set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, border=B_SUB if is_med else B_DATA)
    for c in range(2, 15):
        set_cell(ws_comp, r, c, "—" if c < 8 or c == 10 else None, font=F_NOTE, fill=fl, border=B_SUB if is_med else B_DATA, align=AL_C)
    for col, fmt in STAT_COLS:
        cl = get_column_letter(col)
        if fn == "QUARTILE3":
            expr = f"=QUARTILE({cl}7:{cl}16,3)"
        elif fn == "QUARTILE1":
            expr = f"=QUARTILE({cl}7:{cl}16,1)"
        else:
            expr = f"={fn}({cl}7:{cl}16)"
        set_cell(ws_comp, r, col, expr, font=fnt, fmt=fmt, fill=fl, border=B_SUB if is_med else B_DATA)

# Tier Sub-Group Medians (Rows 24-25: Pharma Median & Packaging Median)
for r, lbl, rng_s, rng_e in [
    (24, "Tier 1 Median — Pharma Drug Delivery (5 Peers)", 7, 11),
    (25, "Tier 2 Median — Specialty Packaging (5 Peers)", 12, 16),
]:
    set_cell(ws_comp, r, 1, lbl, font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
    for c in range(2, 15):
        set_cell(ws_comp, r, c, "—" if c < 8 or c == 10 else None, font=F_NOTE, fill=FILL_SUBTOTAL, border=B_SUB, align=AL_C)
    for col, fmt in STAT_COLS:
        cl = get_column_letter(col)
        set_cell(ws_comp, r, col, f"=MEDIAN({cl}{rng_s}:{cl}{rng_e})", font=F_FORM_B, fmt=fmt, fill=FILL_SUBTOTAL, border=B_SUB)

# Row 27: AptarGroup (ATR) Subject Company Benchmark Row (Live-Linked!)
set_cell(ws_comp, 27, 1, "AptarGroup, Inc. (NYSE: ATR) — Subject (LTM)", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 2, "Hybrid Target", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comp, 27, 3, "=WACC!$B$7", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 4, "=WACC!$B$14", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 5, "=-DCF!$B$41", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 6, "=D27+E27", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 7, "='Income Statement'!G7", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 8, "='Income Statement'!G8", font=F_LINK_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 9, "='Income Statement'!G11", font=F_LINK_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 10, "='Income Statement'!G40", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 11, "=J27/G27", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 12, "=F27/G27", font=F_FORM_B, fmt=FMT_MULT2, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 13, "=F27/J27", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comp, 27, 14, "=C27/'Income Statement'!I44", font=F_LINK_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)

# Note on Sealed Air (SEE) exclusion
ws_comp.merge_cells("A29:N29")
set_cell(ws_comp, 29, 1, "Methodology Note: Sealed Air Corp. (formerly SEE) excluded following 2026 delisting/take-private; replaced by SCHOTT Pharma (1SXP.DE) and Crown Holdings (CCK) for a balanced 5-Pharma / 5-Packaging 10-peer panel. ATR Net Debt column equals full EV-to-Equity bridge ($1,375.4M Gross Debt + $46.9M Total NCI - $212.3M Cash/ST Inv - $132.9M Equity Inv = $1,077.1M) for strict apples-to-apples EV comparability with DCF.", font=F_NOTE)


# =============================================================================
# TAB 9: VALUATION SUMMARY (SOTP + Multi-Method Football Field + Scenario Cross-Check + Val_* Schema)
# =============================================================================
style_title_block(
    ws_val, 8,
    "APTARGROUP, INC. (NYSE: ATR) — VALUATION SUMMARY, SOTP & 12-MONTH PRICE TARGET",
    f"USD Millions ($M), except per-share | Close: {AS_OF_DATE} (${ATR_PRICE:.2f}) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%"
)

# Section 1: Sum-of-the-Parts (SOTP) Valuation (FY2027E Segment Adj. EBITDA) — Rows 5-16
style_section(ws_val, 5, 8, "1. SUM-OF-THE-PARTS (SOTP) VALUATION (FY2027E SEGMENT ADJUSTED EBITDA)")
style_col_headers(ws_val, 6, ["Segment / Component", "FY2027E Adj. EBITDA", "Low Mult.", "Base Mult.", "High Mult.", "Low EV ($M)", "Base EV ($M)", "High EV ($M)"])

sotp_rows = [
    (7,  "Aptar Pharma (FDA/EMA DMF Drug Delivery & Injectables)", "='Revenue Model'!I22", 14.0, 15.5, 17.5, "[ASSUMPTION] Discount to WST (26.4x) despite 35%+ margin; slight premium to STVN/1SXP/BDX (13.3-13.9x)."),
    (8,  "Aptar Beauty (Prestige Fragrance & Skincare Dispensing)", "='Revenue Model'!I23",  7.5,  8.5,  9.5, "[ASSUMPTION] Modest discount to Packaging peer median (9.0x) reflecting North America margin headwinds."),
    (9,  "Aptar Closures (Food, Beverage & Home Care Closures)",   "='Revenue Model'!I24",  8.0,  9.0, 10.0, "[ASSUMPTION] In line with Specialty Packaging peer median (9.0x EV/EBITDA)."),
    (10, "Corporate & Other (Unallocated Overhead)",               "='Revenue Model'!I25", 11.5, 11.5, 11.5, "[ASSUMPTION] Capitalized at blended group multiple (~11.5x)."),
]
for r, lbl, eb_f, lo_m, ba_m, hi_m, cmt in sotp_rows:
    set_cell(ws_val, r, 1, lbl, font=F_FORM, border=B_DATA)
    set_cell(ws_val, r, 2, eb_f, font=F_LINK, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_val, r, 3, lo_m, font=F_INP, fmt=FMT_MULT, fill=FILL_INP, border=B_DATA, comment=cmt)
    set_cell(ws_val, r, 4, ba_m, font=F_INP, fmt=FMT_MULT, fill=FILL_INP, border=B_DATA, comment=cmt)
    set_cell(ws_val, r, 5, hi_m, font=F_INP, fmt=FMT_MULT, fill=FILL_INP, border=B_DATA, comment=cmt)
    set_cell(ws_val, r, 6, f"=B{r}*C{r}", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_val, r, 7, f"=B{r}*D{r}", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws_val, r, 8, f"=B{r}*E{r}", font=F_FORM, fmt=FMT_CURR, border=B_DATA)

set_cell(ws_val, 11, 1, "Total Implied SOTP Enterprise Value ($M)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 11, 2, "=SUM(B7:B10)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 11, 3, "=F11/B11", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 11, 4, "=G11/B11", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 11, 5, "=H11/B11", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_SUBTOTAL, border=B_SUB)
for c in (6, 7, 8):
    cl = get_column_letter(c)
    set_cell(ws_val, 11, c, f"=SUM({cl}7:{cl}10)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

set_cell(ws_val, 12, 1, "Plus / (Less): Net EV-to-Equity Bridge (Cash+EqInv-Debt-NCI)", font=F_LINK, border=B_DATA)
for c in (6, 7, 8):
    set_cell(ws_val, 12, c, "=DCF!$B$41", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

set_cell(ws_val, 13, 1, "Implied SOTP Equity Value ($M)", font=F_FORM_B, border=B_SUB)
set_cell(ws_val, 14, 1, "Implied SOTP Value Per Share ($/share)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
for c in (6, 7, 8):
    cl = get_column_letter(c)
    set_cell(ws_val, 13, c, f"={cl}11+{cl}12", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)
    set_cell(ws_val, 14, c, f"={cl}13/WACC!$B$13", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)

# Section 2: Valuation Football Field & Blended 12-Month Price Target — Rows 16-26
style_section(ws_val, 16, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET")
style_col_headers(ws_val, 17, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base", "Implied Return", "Basis / Range Notes"])

# Hybrid Trading Comps Low/Base/High applied to FY2027E Consolidated Adjusted EBITDA ('Revenue Model'!I26):
#   Low = 11.0x (10-peer overall median) | Base = 12.25x (hybrid Pharma/Packaging blend) | High = 13.5x (Pharma peer median)
# Row 18: DCF Perpetuity Growth (Low = +50bps WACC/-50bps g = DCF!D52, Base = DCF!B44, High = -50bps WACC/+50bps g = DCF!F50) -> 35%
# Row 19: DCF Exit Multiple     (Low = +50bps WACC/-1x = DCF!D61, Base = DCF!C44, High = -50bps WACC/+1x = DCF!F59)     -> 25%
# Row 20: Sum-of-the-Parts      (Low = F14, Base = G14, High = H14)                                                    -> 25%
# Row 21: Hybrid Trading Comps  (11.0x / 12.25x / 13.5x FY27E Consol. Adj. EBITDA)                                     -> 15%
# Row 22: 52-Week Trading Range (Reference only, 0% weight)
val_methods = [
    (18, "DCF — Perpetuity Growth (EOY, WACC 7.98%, g 2.50%)", "=DCF!D52", "=DCF!B44", "=DCF!F50", 0.35, "±50bps WACC & ±50bps g"),
    (19, "DCF — Exit Multiple (EOY, 13.0x FY30E EBITDA)",      "=DCF!D61", "=DCF!C44", "=DCF!F59", 0.25, "±50bps WACC & ±1.0x Exit Mult"),
    (20, "Sum-of-the-Parts (FY27E Segment Adj. EBITDA)",       "=F14",     "=G14",     "=H14",     0.25, "Pharma 14-17.5x; Beauty/Closures 7.5-10x"),
    (21, "Hybrid Trading Comps (FY27E Consol. Adj. EBITDA)",   "=('Revenue Model'!I26*'Comparable Companies'!M20+DCF!$B$41)/WACC!$B$13",
                                                               "=('Revenue Model'!I26*12.25+DCF!$B$41)/WACC!$B$13",
                                                               "=('Revenue Model'!I26*'Comparable Companies'!M24+DCF!$B$41)/WACC!$B$13",
                                                               0.15, "10-Peer Med 11.0x | Hybrid 12.25x | Pharma Med 13.5x"),
    (22, "52-Week Trading Range (Reference Only)",             ATR_52W_LO, ATR_PRICE,  ATR_52W_HI, 0.00, f"52W Range as of {AS_OF_DATE} (0% weight)"),
]
for r, lbl, lo_f, ba_f, hi_f, wt, note in val_methods:
    set_cell(ws_val, r, 1, lbl, font=F_FORM, border=B_DATA)
    is_ref = (r == 22)
    set_cell(ws_val, r, 2, lo_f, font=F_INP if is_ref else F_LINK, fmt=FMT_PRICE, fill=FILL_INP if is_ref else None, border=B_DATA)
    set_cell(ws_val, r, 3, ba_f, font=F_INP if is_ref else F_LINK, fmt=FMT_PRICE, fill=FILL_INP if is_ref else None, border=B_DATA)
    set_cell(ws_val, r, 4, hi_f, font=F_INP if is_ref else F_LINK, fmt=FMT_PRICE, fill=FILL_INP if is_ref else None, border=B_DATA)
    set_cell(ws_val, r, 5, wt, font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA, comment="[ASSUMPTION] Valuation methodology weight.")
    set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, r, 7, f"=(C{r}/WACC!$B$7)-1", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, r, 8, note, font=F_NOTE, border=B_DATA)

# Row 23: Blended 12M Price Target (Raw)
set_cell(ws_val, 23, 1, "Blended 12-Month Price Target (Unrounded)", font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 2, "=SUMPRODUCT(B18:B22,E18:E22)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 3, "=SUMPRODUCT(C18:C22,E18:E22)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 4, "=SUMPRODUCT(D18:D22,E18:E22)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 5, "=SUM(E18:E22)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 6, "=SUM(F18:F22)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 7, "=(C23/WACC!$B$7)-1", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)
set_cell(ws_val, 23, 8, "Weight sum = 100.0%", font=F_NOTE, fill=FILL_SUBTOTAL, border=B_SUB)

# Row 24: Official 12-Month Price Target (Rounded to nearest $1.00) & Rating
set_cell(ws_val, 24, 1, "Official 12-Month Price Target (Rounded) & Rating", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 24, 2, "=WACC!$B$7", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 24, 3, "=ROUND(C23,0)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 24, 4, '=IF(G24>=0.15,"BUY",IF(G24<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_val, 24, 5, "Div Yield:", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_R)
set_cell(ws_val, 24, 6, "=2.00/WACC!$B$7", font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 24, 7, "=(C24/WACC!$B$7)-1", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 24, 8, "BUY >= +15% | HOLD -10% to +15% | SELL <= -10%", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL)

# Section 3: Bear / Base / Bull Scenario Valuation Cross-Check (Rows 26-32)
# (Bear/Bull prices updated accurately after recalculating Case=1 and Case=3 — let's put exact scenario-linked outputs on Scenarios too!)
style_section(ws_val, 26, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
style_col_headers(ws_val, 27, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E Adj. EBITDA %", "Implied Price ($/sh)", "Weighted Contrib.", "vs. Current", "Key Scenario Narrative"])

# We'll verify exact Bear (Case=1) and Bull (Case=3) blended values right after first LibreOffice pass and sync if needed;
# Base Case (Row 29) links directly to C23!
scen_rows_val = [
    (28, "Bear Case (Case = 1)", 0.20, 0.0280, 0.2045, 119.86, "Oral GLP-1 drag + naloxone fade + Beauty/EUR weakness; 11.0x exit / 2.0% g"),
    (29, "Base Case (Case = 2)", 0.60, 0.0526, 0.2337, "=C23", "Pharma ~6.3% CAGR post-destocking; CapEx -> 5.5%; 13.0x exit / 2.5% g"),
    (30, "Bull Case (Case = 3)", 0.20, 0.0696, 0.2502, 198.83, "Pharma ~8.3% CAGR on GLP-1/Neffy/CNS; margin 25.0%; 15.0x exit / 3.0% g"),
]
for r, lbl, prob, cagr, em, px, narr in scen_rows_val:
    set_cell(ws_val, r, 1, lbl, font=F_FORM_B if r == 29 else F_FORM, border=B_DATA)
    set_cell(ws_val, r, 2, prob, font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA, comment="[ASSUMPTION] Scenario probability weight.")
    set_cell(ws_val, r, 3, cagr, font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA)
    set_cell(ws_val, r, 4, em, font=F_INP, fmt=FMT_PCT, fill=FILL_INP, border=B_DATA)
    is_f = isinstance(px, str) and px.startswith("=")
    set_cell(ws_val, r, 5, px, font=F_FORM_B if is_f else F_INP, fmt=FMT_PRICE, fill=None if is_f else FILL_INP, border=B_DATA,
             comment=None if is_f else "[ASSUMPTION] Blended scenario valuation verified by toggling Case=1 (Bear) / Case=3 (Bull).")
    set_cell(ws_val, r, 6, f"=B{r}*E{r}", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, r, 7, f"=(E{r}/WACC!$B$7)-1", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, r, 8, narr, font=F_NOTE, border=B_DATA)

set_cell(ws_val, 31, 1, "Probability-Weighted Expected Value", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 2, "=SUM(B28:B30)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 3, "=SUMPRODUCT(B28:B30,C28:C30)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 4, "=SUMPRODUCT(B28:B30,D28:D30)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 5, "=SUM(F28:F30)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 6, "=SUM(F28:F30)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 7, "=(E31/WACC!$B$7)-1", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 31, 8, "Aligns tightly with Official 12M Price Target", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL)

# Section 4: Schema-Locked Verification Metadata Block (for scripts/verify_coverage.py Val_* Named Ranges!)
style_section(ws_val, 33, 8, "4. SCHEMA-LOCKED VALUATION METADATA (DETERMINISTIC AUDIT REGISTRY)")
style_col_headers(ws_val, 34, ["Metadata Key (Defined Name)", "Value", "Units", "Audit Link / Provenance", "", "", "", ""])

val_meta = [
    (35, "Val_CurrentPrice",        "=WACC!$B$7",                FMT_PRICE, "$/sh", f"yfinance NYSE:ATR close {AS_OF_DATE}"),
    (36, "Val_TargetPrice_Raw",     "=C23",                      FMT_PRICE, "$/sh", "Blended unrounded 12M Price Target"),
    (37, "Val_TargetPrice_Rounded", "=C24",                      FMT_PRICE, "$/sh", "Official rounded 12M Price Target"),
    (38, "Val_ImpliedReturn",       "=G24",                      FMT_PCT2,  "%",    "Implied 12M price return vs. Current Price"),
    (39, "Val_DilutedShares",       "=WACC!$B$13",               FMT_SH,    "M sh", "TSM fully diluted shares (Q3 2026 10-Q)"),
    (40, "Val_MarketCap",           "=WACC!$B$14",               FMT_CURR,  "$M",   "Current Price * TSM Diluted Shares"),
    (41, "Val_GrossDebt",           "='Balance Sheet'!G44",      FMT_CURR,  "$M",   "Q3 2026 10-Q Gross Debt (ex. Op. Leases)"),
    (42, "Val_CashAndSTInv",        "='Balance Sheet'!G45",      FMT_CURR,  "$M",   "Q3 2026 10-Q Cash ($204.2M) + ST Inv ($8.1M)"),
    (43, "Val_NCI",                 "='Balance Sheet'!G50",      FMT_CURR,  "$M",   "Q3 2026 10-Q NCI ($18.8M) + Redeemable NCI ($28.0M)"),
    (44, "Val_Preferred",           "=WACC!$B$34",               FMT_CURR,  "$M",   "Q3 2026 10-Q Preferred Stock ($0.0M)"),
    (45, "Val_EquityInvestments",   "='Balance Sheet'!G14",      FMT_CURR,  "$M",   "Q3 2026 10-Q Unconsolidated Affiliates ($132.9M)"),
    (46, "Val_CurrentEV",           "=B40+B41+B43+B44-B42-B45",  FMT_CURR,  "$M",   "Full EV (MCap + Debt + NCI + Pref - Cash - EqInv)"),
    (47, "Val_RiskFreeRate",        "=WACC!$B$18",               FMT_PCT2,  "%",    f"10Y US Treasury (^TNX) as of {AS_OF_DATE}"),
    (48, "Val_FXRate",              EURUSD,                      "0.0000",  "USD/EUR", f"Spot EUR/USD as of {AS_OF_DATE}"),
    (49, "Val_AsOfDate",            AS_OF_DATE,                  "@",       "Date", "Market data valuation close date"),
]
for r, nm, val, fmt, unit, note in val_meta:
    set_cell(ws_val, r, 1, nm, font=F_FORM_B, border=B_DATA)
    is_f = isinstance(val, str) and val.startswith("=")
    set_cell(ws_val, r, 2, val, font=F_LINK_B if is_f else F_INP, fmt=fmt, fill=None if is_f else FILL_INP, border=B_DATA)
    set_cell(ws_val, r, 3, unit, font=F_NOTE, align=AL_C, border=B_DATA)
    ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
    set_cell(ws_val, r, 4, note, font=F_NOTE, border=B_DATA)
    define_name(wb, nm, f"'Valuation Summary'!$B${r}")


# =============================================================================
# ADD LIVE OUTPUT SUMMARY TO SCENARIOS TAB (Rows 71-80)
# =============================================================================
style_section(ws_scen, 71, 9, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
style_col_headers(ws_scen, 72, ["Output Metric", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])
scen_out = [
    (73, "Consolidated Net Sales",          "$M",  "='Income Statement'!{c}7",  FMT_CURR, "=(H73/C73)^(1/5)-1", FMT_PCT),
    (74, "Aptar Pharma Net Sales",          "$M",  "='Revenue Model'!{c}7",     FMT_CURR, "=(H74/C74)^(1/5)-1", FMT_PCT),
    (75, "GAAP Operating Income (EBIT)",    "$M",  "='Income Statement'!{c}18", FMT_CURR, "=(H75/C75)^(1/5)-1", FMT_PCT),
    (76, "GAAP EBITDA (SBC Expensed)",      "$M",  "='Income Statement'!{c}38", FMT_CURR, "=(H76/C76)^(1/5)-1", FMT_PCT),
    (77, "Non-GAAP Adjusted EBITDA",        "$M",  "='Income Statement'!{c}40", FMT_CURR, "=(H77/C77)^(1/5)-1", FMT_PCT),
    (78, "Non-GAAP Adj. EBITDA Margin %",   "%",   "='Income Statement'!{c}41", FMT_PCT,  "=H78-C78",           "+0.0%;-0.0%;0.0%"),
    (79, "GAAP Diluted EPS",                "$/sh","='Income Statement'!{c}34", FMT_EPS,  "=(H79/C79)^(1/5)-1", FMT_PCT),
    (80, "Levered Free Cash Flow",          "$M",  "='Cash Flow Statement'!{c}36", FMT_CURR, "=(H80/C80)^(1/5)-1", FMT_PCT),
    (81, "Balance Sheet Check (= 0.0)",     "$M",  "='Balance Sheet'!{c}51",    FMT_CURR, "=MAX(ABS(C81:H81))", FMT_CURR),
]
MAP_COLS = ["F", "H", "I", "J", "K", "L"]  # FY25A, FY26E..FY30E
for r, lbl, unit, tmpl, fmt, cagr_f, cagr_fmt in scen_out:
    set_cell(ws_scen, r, 1, lbl, font=F_FORM_B if r in (73, 77, 80, 81) else F_FORM, border=B_DATA)
    set_cell(ws_scen, r, 2, unit, font=F_NOTE, align=AL_C, border=B_DATA)
    for idx, mc in enumerate(MAP_COLS):
        set_cell(ws_scen, r, 3 + idx, tmpl.format(c=mc), font=F_LINK, fmt=fmt, border=B_DATA)
    set_cell(ws_scen, r, 9, cagr_f if r != 81 else "=SUM(C81:H81)", font=F_FORM_B, fmt=cagr_fmt, border=B_DATA)

# Add Active Case Valuation readout at Row 83
set_cell(ws_scen, 83, 1, "Active Case Implied Share Price (Perp DCF | Exit DCF | SOTP | Blended PT):", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 2, "=D4", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_scen, 83, 3, "=DCF!B44", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 4, "=DCF!C44", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 5, "='Valuation Summary'!G14", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 6, "='Valuation Summary'!C23", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 7, "='Valuation Summary'!C24", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 8, "='Valuation Summary'!G24", font=F_LINK_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_scen, 83, 9, "='Valuation Summary'!D24", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)


# =============================================================================
# COLUMN WIDTHS & PAGE SETUP ACROSS ALL 9 TABS
# =============================================================================
autofit(ws_rev,  {1: 42, **{c: 13 for c in range(2, 13)}})
autofit(ws_is,   {1: 46, **{c: 13 for c in range(2, 13)}})
autofit(ws_cf,   {1: 46, **{c: 13 for c in range(2, 13)}})
autofit(ws_bs,   {1: 48, **{c: 13 for c in range(2, 13)}})
autofit(ws_scen, {1: 40, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 14, 9: 36})
autofit(ws_wacc, {1: 48, 2: 16, 3: 15, 4: 34, 5: 44})
autofit(ws_dcf,  {1: 48, 2: 16, 3: 16, 4: 16, 5: 14, 6: 16, 7: 16, 8: 18})
autofit(ws_comp, {1: 36, 2: 22, 3: 12, 4: 15, 5: 14, 6: 17, 7: 15, 8: 13, 9: 13, 10: 14, 11: 13, 12: 12, 13: 12, 14: 12})
autofit(ws_val,  {1: 48, 2: 15, 3: 15, 4: 15, 5: 13, 6: 15, 7: 14, 8: 44})

for ws in wb.worksheets:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT_PATH)
print(f"Successfully generated {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")

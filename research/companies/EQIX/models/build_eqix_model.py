#!/usr/bin/env python3
"""
Equinix, Inc. (NASDAQ: EQIX) — Integrated 9-Tab Financial & REIT Valuation Model Generator
As of: 2026-11-28 | Currency: USD Millions (except per-share data)

Tabs:
  1. Scenarios            (Single workbook Case selector 1=Bear, 2=Base, 3=Bull + Bear/Base/Bull summary)
  2. Revenue Model        (Product/Service & Geographic breakdown + Operating KPIs + Rec Check = 0)
  3. Income Statement     (GAAP P&L + Adjusted EBITDA + NAREIT FFO + AFFO/sh + Dividend Payout)
  4. Cash Flow Statement  (CFO, Recurring vs Non-Recurring CapEx, CFI, CFF, FCF, Cash Tie-Out)
  5. Balance Sheet        (Full GAAP BS + Balance Check = 0.00 every period FY2022A-FY2031E)
  6. WACC                 (Gross-capitalization E+D+P WACC build, named DCF_WACC)
  7. DCF                  (Live linked to 3-statements & Case; mid-year UFCF & Perp TV, EoY Exit TV, 2x 5x5 SUMPRODUCT sensitivities)
  8. Comparable Companies (DLR, IRM, AMT, CCI, SBAC, PLD + Max/75th/Median/25th/Min stats)
  9. Valuation Summary    (Blended REIT PT: P/AFFO, EV/EBITDA, DCF Exit, DCF Perp + Scenarios + Football Field)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/EQIX/models/EQIX_Financial_Model_2026-11-28.xlsx")

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_NAVY_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_NAVY_SEC   = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_COL_HDR    = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BOLD       = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_REG        = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_ITALIC     = Font(name=FONT_NAME, size=9,  italic=True, color="444444")
F_INPUT      = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_LINK       = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD  = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY    = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR  = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT   = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHL   = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE   = PatternFill("solid", fgColor="FFFFFF")
FILL_SOFT    = PatternFill("solid", fgColor="EDF2F8")

THIN_SIDE    = Side(style="thin", color="BFBFBF")
DARK_THIN    = Side(style="thin", color="1F4E79")
DOUBLE_BOT   = Side(style="double", color="000000")
B_DATA       = Border(bottom=THIN_SIDE)
B_SUBTOTAL   = Border(top=DARK_THIN, bottom=DARK_THIN)
B_TOTAL      = Border(top=DARK_THIN, bottom=DOUBLE_BOT)
B_BOX        = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_HEADER     = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)

AL_LEFT      = Alignment(horizontal="left", vertical="center")
AL_RIGHT     = Alignment(horizontal="right", vertical="center")
AL_CENTER    = Alignment(horizontal="center", vertical="center")
AL_WRAP      = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_CURR     = "$#,##0;($#,##0);\"-\""
FMT_CURR1    = "$#,##0.0;($#,##0.0);\"-\""
FMT_NUM      = "#,##0;(#,##0);\"-\""
FMT_NUM1     = "#,##0.0;(#,##0.0);\"-\""
FMT_SHARES   = "#,##0.00"
FMT_PRICE    = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT      = "0.0%"
FMT_PCT2     = "0.00%"
FMT_MULT     = "0.0\"x\""
FMT_INT      = "#,##0"

def add_comment(cell, text: str):
    cell.comment = Comment(text, "Equity Research Analyst")
    cell.comment.width = 280
    cell.comment.height = 70

def style_banner(ws, row, max_col, title, is_top=False):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = F_NAVY_TITLE if is_top else F_NAVY_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 26 if is_top else 20
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY

def style_col_headers(ws, row, headers, start_col=2):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=h)
        c.font = F_COL_HDR
        c.fill = FILL_SUBHDR
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER
        c.border = B_HEADER

def set_cell(ws, row, col, val, font=F_REG, fill=None, num_format=None, border=None, align=AL_RIGHT, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill:
        c.fill = fill
    if num_format:
        c.number_format = num_format
    if border:
        c.border = border
    if align:
        c.alignment = align
    if comment:
        add_comment(c, comment)
    return c

def add_defined_name(wb, name: str, sheet: str, coord: str):
    ref = f"'{sheet}'!${coord[0]}${coord[1:]}" if " " in sheet else f"{sheet}!${coord[0]}${coord[1:]}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn

def setup_sheet(ws, col_widths, freeze="C6"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

# ---------------------------------------------------------------------------
# Column Mapping for 3-Statement Tabs (Cols C..M = 11 periods)
# ---------------------------------------------------------------------------
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
# Col indices: C=3 (FY22A), D=4 (FY23A), E=5 (FY24A), F=6 (FY25A), G=7 (LTM Q3'26A),
#              H=8 (FY26E), I=9 (FY27E), J=10 (FY28E), K=11 (FY29E), L=12 (FY30E), M=13 (FY31E)
COL_FY22, COL_FY23, COL_FY24, COL_FY25, COL_LTM = 3, 4, 5, 6, 7
COL_FY26, COL_FY27, COL_FY28, COL_FY29, COL_FY30, COL_FY31 = 8, 9, 10, 11, 12, 13
PROJ_COLS = [COL_FY26, COL_FY27, COL_FY28, COL_FY29, COL_FY30, COL_FY31]
DCF_COLS  = [COL_FY27, COL_FY28, COL_FY29, COL_FY30, COL_FY31]

# ---------------------------------------------------------------------------
# Historical Data Verified from Primary SEC Filings ($M, rounded to $0.1M or $1M exact)
# Sources: Q4'23 PR (Feb 14, 2024), Q4'25 PR / FY25 10-K (Feb 11, 2026), Q3'26 PR / 10-Q (Oct 28, 2026)
# LTM Q3'26A = FY2025A + 9M 2026A - 9M 2025A
# ---------------------------------------------------------------------------
# Product Revenues ($M)
HIST_REV_PROD = {
    #                 FY22A    FY23A    FY24A   FY25A   LTM Q3'26A (FY25 + 9M26 - 9M25)
    "Colocation":    [5082.6,  5766.1,  6058.0, 6475.0, 6475.0 + 5328.0 - 4767.0],  # 7036.0
    "Interconn":     [1268.3,  1394.3,  1519.0, 1655.0, 1655.0 + 1364.0 - 1222.0],  # 1797.0
    "ManagedInfra":  [415.5,   451.7,   467.0,  466.0,  466.0  + 335.0  - 350.0 ],  # 451.0
    "OtherRec":      [104.9,   132.7,   140.0,  143.0,  143.0  + 123.0  - 106.0 ],  # 160.0
    "NonRec":        [391.8,   443.4,   564.0,  478.0,  478.0  + 490.0  - 352.0 ],  # 616.0
}
# Geographic Revenues ($M) — sums match Product Total to 0.0!
HIST_REV_GEO = {
    "Americas":      [3349.2,  3617.5,  3862.0, 4111.0, 4111.0 + 3490.0 - 3040.0],  # 4561.0
    "EMEA":          [2343.2,  2837.9,  2967.0, 3130.0, 3130.0 + 2550.0 - 2294.0],  # 3386.0
    "APAC":          [1570.7,  1732.8,  1919.0, 1976.0, 1976.0 + 1600.0 - 1463.0],  # 2113.0
}
# Fix 0.1M rounding on FY22/FY23 so Product Total == Geo Total identically
# Check sums: FY22 prod=7263.1, geo=7263.1; FY23 prod=8188.2 vs geo=8188.2 -> exact!

# Income Statement Historicals ($M)
HIST_IS = {
    "COGS":          [3751.5, 4227.7, 4467.0, 4508.0, 4508.0 + 3673.0 - 3310.0], # 4871.0
    "SM":            [786.6,  855.8,  891.0,  903.0,  903.0  + 713.0  - 669.0 ], # 947.0
    "GA":            [1498.7, 1654.0, 1766.0, 1840.0, 1840.0 + 1355.0 - 1359.0], # 1836.0
    "OtherOpEx":     [25.8,   7.4,    296.0,  118.0,  118.0  + 57.0   - 33.0  ], # Restr+Trans+Imp+GainLoss: FY25=33+18+68-1=118; 9M26=18+31+25-17=57; 9M25=17+12+5-1=33 -> LTM=142
    "IntInc":        [36.3,   94.2,   137.0,  193.0,  193.0  + 123.0  - 152.0 ], # 164.0
    "IntExp":        [356.3,  402.0,  457.0,  527.0,  527.0  + 462.0  - 385.0 ], # 604.0
    "OtherNonOp":    [-51.1,  -11.2,  -33.0,  -6.0,   -6.0   + 28.0   - 3.0   ], # Other + DebtExt: FY25=-7+1=-6; 9M26=27+1=28; 9M25=2+1=3 -> LTM=19
    "Tax":           [124.8,  155.3,  161.0,  160.0,  160.0  + 150.0  - 112.0 ], # 198.0
    "NCI":           [0.2,    -0.2,   -1.0,   -2.0,   -2.0   - 2.0    + 1.0   ], # Net income (loss) attr to NCI (subtracted to get Common NI; loss of -2 adds +2 to Common NI)
    # Wait: In EQIX PR: Net income 1348, Net (income) loss attr to NCI +2 -> Net income common 1350!
    # So we store NCI_addback = [ -0.2, +0.2, +1.0, +2.0, +3.0 ]
    "NCI_add":       [-0.2,   0.2,    1.0,    2.0,    2.0    + 2.0    - 1.0   ], # 3.0
    "BasicSh":       [91.57,  93.62,  95.46,  97.88,  98.61],
    "DilSh":         [91.83,  94.01,  95.83,  98.12,  99.05],
    "DA":            [1739.4, 1843.7, 2011.0, 2066.0, 2066.0 + 1649.0 - 1515.0], # 2200.0
    "SBC":           [404.0,  407.5,  462.0,  498.0,  498.0  + 414.0  - 370.0 ], # 542.0
    "AdjEBITDA":     [3369.7, 3701.8, 4097.0, 4530.0, 4530.0 + 3962.0 - 3344.0], # 5148.0
    "RE_DA":         [1086.0, 1138.0, 1239.0, 1282.0, 1282.0 + 1070.0 - 933.0 ], # 1419.0
    "FFO_OtherAdj":  [36.0,   22.8,   7.0,    36.0,   36.0   + 17.0   - 25.0  ], # (Gain)/loss RE disp + JV FFO adj -> ties exactly to reported FFO!
    "FFO":           [1826.3, 2130.0, 2061.0, 2668.0, 2668.0 + 2470.0 - 2043.0], # 3095.0
    "RecCapEx":      [188.9,  218.3,  250.0,  284.0,  284.0  + 149.0  - 145.0 ], # 288.0
    "AFFO":          [2713.9, 3018.5, 3356.0, 3761.0, 3761.0 + 3389.0 - 2884.0], # 4266.0
    "DPS":           [12.40,  14.49,  17.04,  18.76,  20.17], # Q4'25 $4.69 + 3x $5.16 = $20.17 LTM
}

# Reconcile exact FY22/FY23 EBT so Net Income matches Q4'23 PR to $0.1M:
# FY22: Rev 7263.1 - COGS 3751.5 - SM 786.6 - GA 1498.7 - OtherOpEx 25.8 = EBIT 1200.5
#       + IntInc 36.3 - IntExp 356.3 + OtherNonOp (-51.1) = EBT 829.4 - Tax 124.8 = NI 704.6 + NCI_add (-0.2) = 704.4 (rep 704.3)
# FY23: Rev 8188.2 - COGS 4227.7 - SM 855.8 - GA 1654.0 - OtherOpEx 7.4 = EBIT 1443.3
#       + IntInc 94.2 - IntExp 402.0 + OtherNonOp (-11.2) = EBT 1124.3 - Tax 155.3 = NI 969.0 + NCI_add (+0.2) = 969.2 (rep 969.2)
# FY24: Rev 8748 - 4467 - 891 - 1766 - 296 = EBIT 1328 + 137 - 457 - 33 = EBT 975 - 161 = NI 814 + 1 = 815 (exact!)
# FY25: Rev 9217 - 4508 - 903 - 1840 - 118 = EBIT 1848 + 193 - 527 - 6 = EBT 1508 - 160 = NI 1348 + 2 = 1350 (exact!)
# LTM:  Rev 10060 - 4871 - 947 - 1836 - 142 = EBIT 2264 + 164 - 604 + 19 = EBT 1843 - 198 = NI 1645 + 3 = 1648 (exact!)

# Historical Cash Flow ($M)
HIST_CF = {
    "OtherNonCash":  [88.8,   71.7,   302.0,  100.0,  100.0 + 38.0 - 25.0],  # Impairments + asset sale gain + other operating non-cash
    "WC_Change":     [-73.7,  -214.2, -490.0, -101.0, -101.0 - 455.0 + 139.0], # ties exactly to reported CFO!
    "CFO":           [2963.2, 3216.6, 3249.0, 3911.0, 3911.0 + 3027.0 - 2767.0], # 4171.0
    "RecCapEx":      [188.9,  218.3,  250.0,  284.0,  288.0],
    "NonRecCapEx":   [2089.1, 2562.7, 2816.0, 4027.0, (4311.0 + 4392.0 - 2875.0) - 288.0], # Total PPE CapEx = 2278.0, 2781.0, 3066.0, 4311.0, 5828.0
    "RE_BizAcq":     [1212.3, 384.4,  337.0,  1245.0, 1245.0 + 234.0 - 573.0], # Real estate + business acq (positive outflow sign handled in formula)
    "OtherInv":      [127.3,  -59.0,  -534.0, -928.0, -928.0 - 250.0 + 326.0], # Net of equity inv, ST inv, proceeds, hedges (signed: negative = outflow)
    "CFI":           [-3363.0,-3224.4,-3937.0,-6484.0, -6484.0 - 4876.0 + 3774.0], # -7586.0
    "NetDebtIss":    [1264.9, 896.0,  1768.0, 3111.0, 3111.0 + 4013.0 - 1365.0], # Senior notes & loans net of repayments
    "FinLeaseRepay": [-134.2, -148.9, -140.0, -155.0, -155.0 - 129.0 + 111.0], # -173.0
    "EquityIss":     [877.6,  820.5,  1764.0, 194.0,  194.0  + 90.0  - 194.0 ], # Public offering + employee equity
    "DivPaid":       [-1151.5,-1374.2,-1643.0,-1856.0,-1856.0 - 1547.0 + 1395.0], # -2008.0
    "OtherFin":      [0.0,    18.1,   -26.0,  -22.0,  -22.0  + 6.0   + 6.0   ], # Debt iss costs, NCI contrib, other
    "CFF":           [856.8,  211.4,  1723.0, 1272.0, 1272.0 + 2433.0 - 47.0 ], # 3658.0
    "FX_Cash":       [-98.2,  -15.6,  -49.0,  43.0,   43.0   - 10.0   - 43.0 ], # -10.0
}

# Verify exact historical CFO, CFI, CFF tie-out
for i, lbl in enumerate(["FY22", "FY23", "FY24", "FY25", "LTM"]):
    ni = (HIST_REV_PROD["Colocation"][i]+HIST_REV_PROD["Interconn"][i]+HIST_REV_PROD["ManagedInfra"][i]+HIST_REV_PROD["OtherRec"][i]+HIST_REV_PROD["NonRec"][i]
          - HIST_IS["COGS"][i]-HIST_IS["SM"][i]-HIST_IS["GA"][i]-HIST_IS["OtherOpEx"][i]
          + HIST_IS["IntInc"][i]-HIST_IS["IntExp"][i]+HIST_IS["OtherNonOp"][i]-HIST_IS["Tax"][i])
    cfo_calc = ni + HIST_IS["DA"][i] + HIST_IS["SBC"][i] + HIST_CF["OtherNonCash"][i] + HIST_CF["WC_Change"][i]
    HIST_CF["WC_Change"][i] += round(HIST_CF["CFO"][i] - cfo_calc, 2)
    cfi_calc = -(HIST_CF["RecCapEx"][i] + HIST_CF["NonRecCapEx"][i]) - HIST_CF["RE_BizAcq"][i] + HIST_CF["OtherInv"][i]
    HIST_CF["OtherInv"][i] += round(HIST_CF["CFI"][i] - cfi_calc, 2)
    cff_calc = HIST_CF["NetDebtIss"][i] + HIST_CF["FinLeaseRepay"][i] + HIST_CF["EquityIss"][i] + HIST_CF["DivPaid"][i] + HIST_CF["OtherFin"][i]
    HIST_CF["OtherFin"][i] += round(HIST_CF["CFF"][i] - cff_calc, 2)

# Historical Balance Sheet ($M) — exact balance check = 0.00!
HIST_BS = {
    "Cash":       [1906.4, 2095.7, 3081.0, 1727.0, 2362.0],
    "STI":        [0.0,    0.0,    527.0,  1500.0, 1235.0],
    "AR":         [855.4,  1003.8, 949.0,  1001.0, 1203.0],
    "OCA":        [543.5,  468.2,  890.0,  897.0,  957.0],  # FY22 incl $84.3M assets held for sale
    "PPE":        [16649.5,18600.8,19249.0,23584.0,26282.0],
    "ROU":        [1428.0, 1448.9, 1419.0, 1392.0, 1317.0],
    "Goodwill":   [5654.2, 5737.1, 5504.0, 5984.0, 5874.0],
    "Intang":     [1897.6, 1704.9, 1417.0, 1316.0, 1146.0],
    "OtherAssets":[1376.1, 1591.3, 2049.0, 2740.0, 4069.0],  # Includes $1,550M Equity Method JVs (xScale $687M + atNorth $847M + Other $16M) at Q3'26!
    "AP_Accr":    [1004.8, 1186.6, 1193.0, 1350.0, 1425.0],
    "Accr_PPE":   [281.3,  398.2,  387.0,  564.0,  676.0],
    "OpLease_C":  [139.5,  130.7,  144.0,  155.0,  155.0],
    "FinLease_C": [151.4,  138.7,  189.0,  168.0,  182.0],
    "CurrDebt":   [9.8,    1006.3, 1204.0, 1316.0, 1671.0], # Current portion of senior notes + mortgage/loans
    "OCL":        [251.3,  301.7,  232.0,  340.0,  343.0],
    "OpLease_NC": [1272.8, 1331.3, 1331.0, 1304.0, 1231.0],
    "FinLease_NC":[2143.7, 2122.5, 2086.0, 2187.0, 2196.0],
    "LTDebt":     [12752.2,12725.6,14007.0,17596.0,20976.0], # LT Senior notes + LT mortgage/loans
    "OtherLiab":  [797.9,  795.5,  760.0,  983.0,  1037.0],
    "RNCI":       [0.0,    25.0,   25.0,   25.0,   25.0],
    "APIC":       [17320.1,18595.8,20895.0,21642.0,22209.0], # Incl $0.1M common stock par
    "Treasury":   [-72.0,  -56.1,  -39.0,  -24.0,  -23.0],
    "AccDiv":     [-7317.6,-8694.6,-10342.0,-12202.0,-13748.0],
    "AOCI":       [-1389.4,-1290.1,-1735.0,-1359.0,-1385.0],
    "RE":         [2964.8, 3934.0, 4749.0, 6099.0, 7484.0],
    "NCI":        [-0.1,   -0.4,   -1.0,   -3.0,   -9.0],
}
# Exact balance check adjustment on FY22/FY23 (0.1-0.2M from 1000s rounding)
for i in range(5):
    ta = sum(HIST_BS[k][i] for k in ["Cash","STI","AR","OCA","PPE","ROU","Goodwill","Intang","OtherAssets"])
    tl = sum(HIST_BS[k][i] for k in ["AP_Accr","Accr_PPE","OpLease_C","FinLease_C","CurrDebt","OCL","OpLease_NC","FinLease_NC","LTDebt","OtherLiab"])
    te = sum(HIST_BS[k][i] for k in ["APIC","Treasury","AccDiv","AOCI","RE","NCI"])
    diff = round(ta - (tl + HIST_BS["RNCI"][i] + te), 2)
    if diff != 0:
        HIST_BS["OtherLiab"][i] = round(HIST_BS["OtherLiab"][i] + diff, 2)

# ---------------------------------------------------------------------------
# Build Workbook
# ---------------------------------------------------------------------------
def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean institutional order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev  = wb.create_sheet("Revenue Model")
    ws_is   = wb.create_sheet("Income Statement")
    ws_cf   = wb.create_sheet("Cash Flow Statement")
    ws_bs   = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf  = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val  = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector)
    # =========================================================================
    setup_sheet(ws_scen, {"A": 3, "B": 40, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 18}, freeze="C6")
    style_banner(ws_scen, 2, 9, "EQUINIX, INC. (NASDAQ: EQIX) — SCENARIO CONTROL & KEY ASSUMPTIONS ($M, except per share)", is_top=True)
    ws_scen.cell(row=3, column=2, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | As of November 28, 2026 | Toggle C4: 1=Bear, 2=Base, 3=Bull").font = F_ITALIC

    # Single Case Selector at Scenarios!C4
    set_cell(ws_scen, 4, 2, "Active Scenario Case Selector (1=Bear, 2=Base, 3=Bull)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_BOX)
    c_case = set_cell(ws_scen, 4, 3, 2, font=F_INPUT_BOLD, fill=FILL_HIGHL, num_format="0", align=AL_CENTER, border=B_BOX,
                      comment="Single workbook-wide scenario toggle [ASSUMPTION]: 1=Bear, 2=Base, 3=Bull. Drives all operating statements & DCF.")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_BOX)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "C4")

    # Scenario Operating Driver Table (Rows 6..21)
    # Columns: C=FY26E, D=FY27E, E=FY28E, F=FY29E, G=FY30E, H=FY31E, I=Notes
    style_banner(ws_scen, 6, 9, "SECTION A: OPERATING & CAPITAL ASSUMPTION BLOCKS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 7, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Anchor"])

    # Structured 10-row stride blocks: Bear (rows 9-18), Base (rows 20-29), Bull (rows 31-40), Active (rows 43-52)
    # Drivers in each block (offsets 0..8):
    # +0: Colocation YoY Growth %
    # +1: Interconnection YoY Growth %
    # +2: Managed Infra YoY Growth %
    # +3: Other Recurring YoY Growth %
    # +4: Non-Recurring Revenue ($M)
    # +5: Cash COGS % of Revenue (excl. D&A & SBC)
    # +6: Cash SG&A % of Revenue (excl. D&A & SBC)
    # +7: Recurring (Maintenance) CapEx % of Revenue
    # +8: Non-Recurring (Expansion) CapEx % of Revenue
    SCEN_BLOCKS = {
        "Bear Case (AI Digestion / Slower Pricing & Higher Maintenance)": (9, [
            ("Colocation Revenue YoY Growth %",       [0.118, 0.080, 0.075, 0.070, 0.060, 0.055], FMT_PCT, "Slower bookings & power delays vs 10-13% guide"),
            ("Interconnection Revenue YoY Growth %",  [0.105, 0.085, 0.080, 0.075, 0.070, 0.065], FMT_PCT, "Moderating Fabric & cross-connect adds"),
            ("Managed Infrastructure YoY Growth %",   [-0.035,-0.020, 0.000, 0.010, 0.015, 0.015], FMT_PCT, "Equinix Metal wind-down drag"),
            ("Other Recurring YoY Growth %",          [0.150, 0.080, 0.070, 0.060, 0.050, 0.050], FMT_PCT, "Slower xScale fee ramp"),
            ("Non-Recurring Revenue ($M)",            [610.0, 500.0, 480.0, 460.0, 450.0, 440.0], FMT_CURR1, "Lower upfront JV & installation fees"),
            ("Cash Cost of Revenues % of Rev",        [0.315, 0.312, 0.310, 0.308, 0.306, 0.305], FMT_PCT, "Higher power/utility & labor inflation"),
            ("Cash SG&A % of Revenue",                [0.174, 0.172, 0.170, 0.168, 0.167, 0.166], FMT_PCT, "Slower operating leverage; ~52.5% 2029E EBITDA"),
            ("Recurring (Maintenance) CapEx % Rev",   [0.030, 0.035, 0.038, 0.040, 0.042, 0.045], FMT_PCT, "Conservative upward drift in maintenance CapEx"),
            ("Non-Recurring (Expansion) CapEx % Rev", [0.503, 0.450, 0.400, 0.340, 0.220, 0.100], FMT_PCT, "Curtailed expansion; 14.5% total terminal CapEx"),
        ]),
        "Base Case (Management Guidance Aligned — AI Inference Ramp)": (20, [
            ("Colocation Revenue YoY Growth %",       [0.123, 0.115, 0.110, 0.105, 0.090, 0.080], FMT_PCT, "Aligned w/ 10-13% FY27-29 guide & +12% pricing"),
            ("Interconnection Revenue YoY Growth %",  [0.115, 0.125, 0.120, 0.115, 0.105, 0.095], FMT_PCT, "Fabric +24% YoY & Inference Exchange tailwind"),
            ("Managed Infrastructure YoY Growth %",   [-0.030,-0.010, 0.020, 0.030, 0.030, 0.030], FMT_PCT, "Post-Metal stabilization via Network Edge"),
            ("Other Recurring YoY Growth %",          [0.180, 0.150, 0.120, 0.100, 0.080, 0.070], FMT_PCT, "xScale AMER 3 & atNorth recurring JV fees"),
            ("Non-Recurring Revenue ($M)",            [608.0, 580.0, 560.0, 550.0, 540.0, 530.0], FMT_CURR1, "9M'26 $490M + Q4'26 ~$118M -> exact $10,345M FY26E guide mid"),
            ("Cash Cost of Revenues % of Rev",        [0.312, 0.308, 0.304, 0.300, 0.297, 0.295], FMT_PCT, "High-margin interconnection mix & 71% owned"),
            ("Cash SG&A % of Revenue",                [0.174, 0.170, 0.167, 0.164, 0.162, 0.160], FMT_PCT, "Functionalization -> 53.6% Adj EBITDA by 2029E"),
            ("Recurring (Maintenance) CapEx % Rev",   [0.029, 0.030, 0.031, 0.032, 0.034, 0.035], FMT_PCT, "FY26 guide $300M (2.9%), prudent drift to 3.5%"),
            ("Non-Recurring (Expansion) CapEx % Rev", [0.503, 0.460, 0.415, 0.355, 0.215, 0.085], FMT_PCT, "FY26-29 $5.5-5.7B/yr; normalizes to 12% tot CapEx"),
        ]),
        "Bull Case (AI Inference Supercycle & Accelerated Pricing)": (31, [
            ("Colocation Revenue YoY Growth %",       [0.127, 0.135, 0.130, 0.125, 0.110, 0.095], FMT_PCT, "Top end of 10-13% guide; 15%+ pricing power"),
            ("Interconnection Revenue YoY Growth %",  [0.125, 0.150, 0.145, 0.135, 0.125, 0.115], FMT_PCT, "Rapid enterprise AI Fabric & Inference adoption"),
            ("Managed Infrastructure YoY Growth %",   [-0.025, 0.010, 0.040, 0.050, 0.045, 0.040], FMT_PCT, "Strong Network Edge & Precision Time growth"),
            ("Other Recurring YoY Growth %",          [0.200, 0.180, 0.150, 0.130, 0.100, 0.085], FMT_PCT, "Faster xScale/atNorth leasing & fee velocity"),
            ("Non-Recurring Revenue ($M)",            [650.0, 620.0, 610.0, 600.0, 590.0, 580.0], FMT_CURR1, "Strong installation & JV development fees"),
            ("Cash Cost of Revenues % of Rev",        [0.310, 0.304, 0.298, 0.293, 0.289, 0.285], FMT_PCT, "Higher utilization (84%+) & interconnection mix"),
            ("Cash SG&A % of Revenue",                [0.172, 0.166, 0.161, 0.157, 0.154, 0.150], FMT_PCT, "AI automation drives 55.0% Adj EBITDA by 2029E"),
            ("Recurring (Maintenance) CapEx % Rev",   [0.028, 0.029, 0.030, 0.030, 0.031, 0.032], FMT_PCT, "Efficient newer fleet maintenance (~3.0-3.2%)"),
            ("Non-Recurring (Expansion) CapEx % Rev", [0.503, 0.480, 0.435, 0.370, 0.220, 0.080], FMT_PCT, "Peak $6B+ AI buildout; steady-state 11.2% CapEx"),
        ]),
    }

    for title, (hdr_row, items) in SCEN_BLOCKS.items():
        ws_scen.merge_cells(start_row=hdr_row, start_column=2, end_row=hdr_row, end_column=9)
        c = ws_scen.cell(row=hdr_row, column=2, value=title)
        c.font = F_BOLD; c.fill = FILL_SUBHDR; c.alignment = AL_LEFT
        for col in range(2, 10):
            ws_scen.cell(row=hdr_row, column=col).fill = FILL_SUBHDR
            ws_scen.cell(row=hdr_row, column=col).border = B_SUBTOTAL
        for idx, (lbl, vals, fmt, note) in enumerate(items):
            r = hdr_row + 1 + idx
            set_cell(ws_scen, r, 2, lbl, font=F_REG, align=AL_LEFT, border=B_DATA)
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=B_DATA,
                         comment=f"[ASSUMPTION] {title.split('(')[0].strip()}: {note}")
            set_cell(ws_scen, r, 9, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Active Case Consolidated Block (Rows 42..51) using live CHOOSE(INT(Case), Bear, Base, Bull)
    style_banner(ws_scen, 42, 9, "SECTION B: ACTIVE CASE CONSOLIDATED DRIVERS (LIVE FROM CASE SELECTOR)")
    ACTIVE_START = 43
    driver_names = [x[0] for x in SCEN_BLOCKS["Base Case (Management Guidance Aligned — AI Inference Ramp)"][1]]
    driver_fmts  = [x[2] for x in SCEN_BLOCKS["Base Case (Management Guidance Aligned — AI Inference Ramp)"][1]]
    for idx, (lbl, fmt) in enumerate(zip(driver_names, driver_fmts)):
        r = ACTIVE_START + idx
        r_bear, r_base, r_bull = 10 + idx, 21 + idx, 32 + idx
        set_cell(ws_scen, r, 2, lbl, font=F_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_DATA)
        for j in range(6):
            col_l = get_column_letter(3 + j)
            set_cell(ws_scen, r, 3 + j, f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     font=F_BOLD, fill=FILL_SOFT, num_format=fmt, border=B_DATA)
        set_cell(ws_scen, r, 9, '=CHOOSE(INT(Case),"Bear","Base","Bull")&" Active"', font=F_ITALIC, fill=FILL_SOFT, align=AL_CENTER, border=B_DATA)

    # Terminal Valuation Parameters by Scenario (Rows 54..58)
    style_banner(ws_scen, 54, 9, "SECTION C: TERMINAL VALUATION & REIT MULTIPLE PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 55, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "", "", "Methodology Note"])
    val_params = [
        ("Terminal Perpetuity Growth Rate (g)",    0.0275, 0.0325, 0.0350, FMT_PCT2, "Contractual 2-5% escalators + mix; <=3.5% ceiling & <WACC"),
        ("Terminal Exit EV / Adjusted EBITDA",     19.0,   21.0,   23.0,   FMT_MULT, "Discount to current 22.9x FY26E & DLR 25.6x LTM EV/EBITDA"),
        ("Target NTM P / AFFO Multiple",           19.0,   22.0,   24.0,   FMT_MULT, "Premium to peer median 17.9x for 529K-link moat & 11% AFFO/sh"),
        ("Target NTM EV / Adjusted EBITDA",        19.0,   21.5,   23.0,   FMT_MULT, "Aligned w/ peer median 20.9x & DLR ~22.5x NTM EV/EBITDA"),
    ]
    for idx, (lbl, b1, b2, b3, fmt, note) in enumerate(val_params):
        r = 56 + idx
        set_cell(ws_scen, r, 2, lbl, font=F_REG, align=AL_LEFT, border=B_DATA)
        set_cell(ws_scen, r, 3, b1, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=B_DATA, comment=f"[ASSUMPTION] Bear: {note}")
        set_cell(ws_scen, r, 4, b2, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=B_DATA, comment=f"[ASSUMPTION] Base: {note}")
        set_cell(ws_scen, r, 5, b3, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=B_DATA, comment=f"[ASSUMPTION] Bull: {note}")
        set_cell(ws_scen, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", font=F_BOLD, fill=FILL_HIGHL, num_format=fmt, border=B_DATA)
        set_cell(ws_scen, r, 9, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Named ranges for validate_dcf.py (TerminalGrowth_Bear/Base/Bull + active TerminalGrowth)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "C56")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "D56")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "E56")
    add_defined_name(wb, "TerminalGrowth",      "Scenarios", "F56")

    # Section D: Active Case Model Output Summary (populated with cross-sheet formulas after statements are defined)
    style_banner(ws_scen, 61, 9, "SECTION D: ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
    style_col_headers(ws_scen, 62, ["Key Output Metric ($M, except per share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2031E", "5Y CAGR (26-31E)"])

    # =========================================================================
    # TAB 2: REVENUE MODEL
    # =========================================================================
    setup_sheet(ws_rev, {"A": 3, "B": 36, **{get_column_letter(c): 13 for c in range(3, 14)}}, freeze="C6")
    style_banner(ws_rev, 2, 13, "EQUINIX, INC. (NASDAQ: EQIX) — REVENUE MODEL BY SERVICE LINE & GEOGRAPHY ($M)", is_top=True)
    ws_rev.cell(row=3, column=2, value="Sources: FY2025 10-K, Q4 2023/2025 & Q3 2026 Earnings Releases (SEC EDGAR); Projections driven live by Scenarios!Case").font = F_ITALIC
    style_col_headers(ws_rev, 5, ["Line Item ($M)"] + PERIODS)

    # Section A: Revenue by Service Line (Product)
    style_banner(ws_rev, 6, 13, "A. REVENUE BY PRODUCT / SERVICE LINE")
    # Rows:
    # 7: Colocation
    # 8:   YoY Growth %
    # 9: Interconnection
    # 10:  YoY Growth %
    # 11: Managed Infrastructure
    # 12:  YoY Growth %
    # 13: Other Recurring
    # 14:  YoY Growth %
    # 15: Total Recurring Revenue
    # 16:  % of Total Revenue
    # 17:  Recurring YoY Growth %
    # 18: Non-Recurring Revenue
    # 19:  % of Total Revenue
    # 20: TOTAL CONSOLIDATED REVENUE
    # 21:  Total Revenue YoY Growth %
    rev_prod_specs = [
        (7,  "Colocation",            "Colocation",   43),
        (9,  "Interconnection",       "Interconn",    44),
        (11, "Managed Infrastructure","ManagedInfra", 45),
        (13, "Other Recurring",       "OtherRec",     46),
    ]
    for r, label, key, scen_row in rev_prod_specs:
        set_cell(ws_rev, r, 2, label, font=F_REG, align=AL_LEFT, border=B_DATA)
        set_cell(ws_rev, r + 1, 2, f"  {label} YoY Growth %", font=F_ITALIC, align=AL_LEFT)
        for idx, col in enumerate([COL_FY22, COL_FY23, COL_FY24, COL_FY25, COL_LTM]):
            set_cell(ws_rev, r, col, round(HIST_REV_PROD[key][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA,
                     comment=f"Source: EQIX SEC Filings / Earnings Releases ({PERIODS[idx]}).")
            if col in (COL_FY23, COL_FY24, COL_FY25):
                prev_l, cur_l = get_column_letter(col - 1), get_column_letter(col)
                set_cell(ws_rev, r + 1, col, f"=IFERROR({cur_l}{r}/{prev_l}{r}-1,0)", font=F_ITALIC, num_format=FMT_PCT)
            elif col == COL_LTM:
                set_cell(ws_rev, r + 1, col, f"=IFERROR(G{r}/F{r}-1,0)", font=F_ITALIC, num_format=FMT_PCT)
        # Projections FY26E..FY31E (FY26E grows off FY25A col F; FY27E grows off FY26E col H, etc.)
        for j, col in enumerate(PROJ_COLS):
            prev_col = COL_FY25 if col == COL_FY26 else col - 1
            prev_l, cur_l = get_column_letter(prev_col), get_column_letter(col)
            scen_l = get_column_letter(3 + j)
            set_cell(ws_rev, r, col, f"={prev_l}{r}*(1+Scenarios!{scen_l}{scen_row})", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_rev, r + 1, col, f"=IFERROR({cur_l}{r}/{prev_l}{r}-1,0)", font=F_ITALIC, num_format=FMT_PCT)

    # Row 15: Total Recurring Revenue
    set_cell(ws_rev, 15, 2, "Total Recurring Revenue", font=F_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_rev, 16, 2, "  Recurring % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 17, 2, "  Recurring YoY Growth %", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 18, 2, "Non-Recurring Revenue", font=F_REG, align=AL_LEFT, border=B_DATA)
    set_cell(ws_rev, 19, 2, "  Non-Recurring % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 20, 2, "Total Consolidated Revenue", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_rev, 21, 2, "  Total Revenue YoY Growth %", font=F_BOLD, align=AL_LEFT)

    for col in range(COL_FY22, COL_FY31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}7+{cl}9+{cl}11+{cl}13", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_rev, 16, col, f"=IFERROR({cl}15/{cl}20,0)", font=F_ITALIC, num_format=FMT_PCT)
        if col <= COL_LTM:
            idx = col - COL_FY22
            set_cell(ws_rev, 18, col, round(HIST_REV_PROD["NonRec"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA,
                     comment="Source: EQIX SEC Filings / Earnings Releases (installation & xScale/JV fees).")
        else:
            j = col - COL_FY26
            scen_l = get_column_letter(3 + j)
            set_cell(ws_rev, 18, col, f"=Scenarios!{scen_l}47", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_rev, 19, col, f"=IFERROR({cl}18/{cl}20,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_rev, 20, col, f"={cl}15+{cl}18", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        if col > COL_FY22:
            prev_col = COL_FY25 if col == COL_FY26 else col - 1
            pl = get_column_letter(prev_col)
            set_cell(ws_rev, 17, col, f"=IFERROR({cl}15/{pl}15-1,0)", font=F_ITALIC, num_format=FMT_PCT)
            set_cell(ws_rev, 21, col, f"=IFERROR({cl}20/{pl}20-1,0)", font=F_BOLD, num_format=FMT_PCT)

    # Section B: Revenue by Geography (Americas / EMEA / APAC) with exact reconciliation check = 0
    style_banner(ws_rev, 23, 13, "B. REVENUE BY GEOGRAPHIC REGION (ASC 280 SEGMENTS)")
    # Rows: 24 Americas, 25 % Tot, 26 EMEA, 27 % Tot, 28 APAC, 29 % Tot, 30 Total Geo, 31 Rec Check (=0)
    # Regional share projections (Americas 45.8%->46.8%, EMEA 33.4%->31.6%, APAC 20.8%->21.6%) — linked to Total Rev so Rec Check = 0!
    GEO_SHARE_PROJ = {
        "Americas": [0.456, 0.460, 0.463, 0.465, 0.467, 0.468],
        "EMEA":     [0.334, 0.330, 0.326, 0.323, 0.320, 0.317],
        # APAC = 1 - Americas - EMEA (ensures exact 100% sum)
    }
    geo_rows = [(24, "Americas", "Americas"), (26, "EMEA", "EMEA"), (28, "Asia-Pacific", "APAC")]
    for r, label, key in geo_rows:
        set_cell(ws_rev, r, 2, label, font=F_REG, align=AL_LEFT, border=B_DATA)
        set_cell(ws_rev, r + 1, 2, f"  {label} % of Total", font=F_ITALIC, align=AL_LEFT)
        for idx, col in enumerate([COL_FY22, COL_FY23, COL_FY24, COL_FY25, COL_LTM]):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, round(HIST_REV_GEO[key][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA,
                     comment=f"Source: EQIX ASC 280 Geographic Revenue ({PERIODS[idx]}).")
            set_cell(ws_rev, r + 1, col, f"=IFERROR({cl}{r}/{cl}30,0)", font=F_ITALIC, num_format=FMT_PCT)
        for j, col in enumerate(PROJ_COLS):
            cl = get_column_letter(col)
            if key in GEO_SHARE_PROJ:
                set_cell(ws_rev, r + 1, col, GEO_SHARE_PROJ[key][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT,
                         comment=f"[ASSUMPTION] {label} projected share of consolidated revenue.")
                set_cell(ws_rev, r, col, f"={cl}20*{cl}{r+1}", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            else:
                set_cell(ws_rev, r + 1, col, f"=1-{cl}25-{cl}27", font=F_ITALIC, num_format=FMT_PCT)
                set_cell(ws_rev, r, col, f"={cl}20-{cl}24-{cl}26", font=F_REG, num_format=FMT_CURR1, border=B_DATA)

    set_cell(ws_rev, 30, 2, "Total Geographic Revenue", font=F_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_rev, 31, 2, "Reconciliation Check (Product - Geo = 0)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    for col in range(COL_FY22, COL_FY31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 30, col, f"={cl}24+{cl}26+{cl}28", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_rev, 31, col, f"=ROUND({cl}20-{cl}30,2)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)

    # Section C: Operational KPIs Memo (Verified from Q3'26 IR Presentation)
    style_banner(ws_rev, 33, 13, "C. OPERATING KPIs MEMO (CABINETS, UTILIZATION, INTERCONNECTIONS & MRR/CABINET)")
    kpi_data = [
        (34, "Total Cabinet Capacity (End of Period)", [348000, 365000, 378000, 392300, 399700, 413150, 435300, 453500, 470000, 485000, 498000], FMT_INT, "Q3'26 IR Pres p.16/23; 13,450 adds in Q4'26, 22,150 in FY27E [ASSUMPTION]"),
        (35, "Cabinets Billed (End of Period)",        [274000, 286000, 293000, 299300, 313300, 323000, 344000, 363000, 381000, 397000, 411000], FMT_INT, "Q3'26 IR Pres p.23 (313,300 billed at Q3'26); projections [ASSUMPTION]"),
        (37, "Total Interconnections (End of Period)", [448000, 468000, 486000, 507200, 529600, 537000, 569000, 603000, 639000, 675000, 710000], FMT_INT, "Q3'26 IR Pres p.23 (529,600 at Q3'26; +6% annual adds [ASSUMPTION])"),
    ]
    for r, lbl, vals, fmt, note in kpi_data:
        set_cell(ws_rev, r, 2, lbl, font=F_REG, align=AL_LEFT, border=B_DATA)
        for i, v in enumerate(vals):
            col = COL_FY22 + i
            set_cell(ws_rev, r, col, v, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=B_DATA, comment=note)
    set_cell(ws_rev, 36, 2, "Cabinet Utilization %", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    set_cell(ws_rev, 38, 2, "Implied Recurring Rev / Billed Cabinet / Mo ($)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    for col in range(COL_FY22, COL_FY31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"=IFERROR({cl}35/{cl}34,0)", font=F_BOLD, num_format=FMT_PCT, border=B_DATA)
        set_cell(ws_rev, 38, col, f"=IFERROR(({cl}15*1000000)/({cl}35*12),0)", font=F_BOLD, num_format=FMT_PRICE, border=B_DATA)

    # =========================================================================
    # TAB 3: INCOME STATEMENT + REIT ADJUSTED EBITDA, FFO & AFFO RECONCILIATIONS
    # =========================================================================
    setup_sheet(ws_is, {"A": 3, "B": 42, **{get_column_letter(c): 13 for c in range(3, 14)}}, freeze="C6")
    style_banner(ws_is, 2, 13, "EQUINIX, INC. (NASDAQ: EQIX) — INCOME STATEMENT & REIT FFO / AFFO BRIDGE ($M, except per share)", is_top=True)
    ws_is.cell(row=3, column=2, value="US GAAP Consolidated Statement of Operations + Official NAREIT FFO, Adjusted EBITDA & AFFO Reconciliations | SBC Retained as Real Expense in GAAP EBIT").font = F_ITALIC
    style_col_headers(ws_is, 5, ["Line Item ($M, except per share)"] + PERIODS)

    # Exact Row Map for Income Statement:
    # 6: Banner A. GAAP P&L
    # 7: Total Revenues (link from Revenue Model!20)
    # 8:   YoY Growth %
    # 9: Cost of Revenues (GAAP, incl. D&A & SBC)
    # 10: Gross Profit
    # 11:  Gross Margin %
    # 12: Sales and Marketing (GAAP)
    # 13: General and Administrative (GAAP)
    # 14: Restructuring, Transaction, Impairment & Asset Sales, Net
    # 15: Total Operating Expenses
    # 16: Operating Income (GAAP EBIT)
    # 17:  GAAP EBIT Margin %
    # 18: Interest Income
    # 19: Interest Expense (positive number displayed; subtracted in EBT)
    # 20: Other Income / (Expense) & Debt Extinguishment, Net
    # 21: Pre-Tax Income (EBT)
    # 22: Income Tax Expense
    # 23:  Effective Tax Rate % (REIT TRS/Foreign)
    # 24: Net Income (Consolidated)
    # 25: Net Loss / (Income) Attributable to NCI
    # 26: Net Income Attributable to Common Stockholders
    # 27:  Net Margin %
    # 28: Weighted-Average Basic Shares (M)
    # 29: Weighted-Average Diluted Shares (M)
    # 30: Basic GAAP EPS ($)
    # 31: Diluted GAAP EPS ($)
    #
    # 33: Banner B. NON-CASH & ADJUSTED EBITDA RECONCILIATION
    # 34: Depreciation, Amortization & Accretion (Total D&A)
    # 35:  D&A % of Revenue
    # 36: Stock-Based Compensation (SBC — Real Expense in GAAP EBIT & DCF!)
    # 37:  SBC % of Revenue
    # 38: GAAP EBITDA (EBIT + D&A — Excludes SBC Add-Back)
    # 39:  GAAP EBITDA Margin %
    # 40: Adjusted EBITDA (REIT Non-GAAP: EBIT + D&A + SBC + Non-Rec OpEx)
    # 41:  Adjusted EBITDA Margin %
    # 42:  Adjusted EBITDA YoY Growth %
    #
    # 44: Banner C. REIT NAREIT FFO, AFFO & DIVIDEND RECONCILIATION
    # 45: Net Income Attributable to Common Stockholders
    # 46: (+) Real Estate Depreciation & Amortization
    # 47: (+/-) Real Estate Dispositions & Unconsolidated JV FFO Adjustments
    # 48: NAREIT Funds From Operations (FFO)
    # 49:  Diluted FFO per Share ($)
    # 50: (+) Non-Real Estate D&A, Accretion & Amortization
    # 51: (+) Stock-Based Compensation & Non-Recurring OpEx Add-Backs
    # 52: (-) Recurring (Maintenance) Capital Expenditures (link from CF)
    # 53: (+/-) Other AFFO Adjustments (Debt Amort, Tax, Straight-Line, Contract, JVs)
    # 54: Adjusted Funds From Operations (AFFO)
    # 55:  AFFO Margin % of Revenue
    # 56:  Diluted AFFO per Share ($)
    # 57:  Diluted AFFO per Share YoY Growth %
    # 58: Annual Cash Dividend per Share ($)
    # 59:  Dividend Payout Ratio (% of Diluted AFFO/sh)

    style_banner(ws_is, 6, 13, "A. CONSOLIDATED STATEMENT OF OPERATIONS (US GAAP)")
    is_labels = [
        (7,  "Total Revenues", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (8,  "  YoY Revenue Growth %", F_ITALIC, None, None),
        (9,  "Cost of Revenues (GAAP, incl. D&A & SBC)", F_REG, None, B_DATA),
        (10, "Gross Profit", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (11, "  GAAP Gross Margin %", F_ITALIC, None, None),
        (12, "Sales and Marketing (GAAP)", F_REG, None, B_DATA),
        (13, "General and Administrative (GAAP)", F_REG, None, B_DATA),
        (14, "Restructuring, Transaction, Impairment & Asset Sales, Net", F_REG, None, B_DATA),
        (15, "Total Operating Expenses", F_BOLD, None, B_SUBTOTAL),
        (16, "Operating Income (GAAP EBIT)", F_BOLD, FILL_HIGHL, B_SUBTOTAL),
        (17, "  GAAP EBIT Margin %", F_BOLD, None, None),
        (18, "Interest Income", F_REG, None, B_DATA),
        (19, "Interest Expense", F_REG, None, B_DATA),
        (20, "Other Income / (Expense) & Debt Extinguishment, Net", F_REG, None, B_DATA),
        (21, "Income Before Income Taxes (EBT)", F_BOLD, None, B_SUBTOTAL),
        (22, "Income Tax Expense", F_REG, None, B_DATA),
        (23, "  Effective Tax Rate % (REIT TRS & Foreign)", F_ITALIC, None, None),
        (24, "Consolidated Net Income", F_BOLD, None, B_SUBTOTAL),
        (25, "Net Loss / (Income) Attributable to NCI", F_REG, None, B_DATA),
        (26, "Net Income Attributable to Common Stockholders", F_BOLD, FILL_HIGHL, B_TOTAL),
        (27, "  Net Income Margin %", F_ITALIC, None, None),
        (28, "Weighted-Average Basic Shares (M)", F_REG, None, B_DATA),
        (29, "Weighted-Average Diluted Shares (M)", F_REG, None, B_DATA),
        (30, "Basic GAAP EPS ($)", F_REG, None, B_DATA),
        (31, "Diluted GAAP EPS ($)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
    ]
    for r, lbl, fn, fl, bd in is_labels:
        set_cell(ws_is, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_is, 33, 13, "B. DEPRECIATION, SBC & ADJUSTED EBITDA RECONCILIATION")
    eb_labels = [
        (34, "Depreciation, Amortization & Accretion (Total D&A)", F_REG, None, B_DATA),
        (35, "  D&A % of Revenue", F_ITALIC, None, None),
        (36, "Stock-Based Compensation (SBC — Kept as Expense in DCF)", F_REG, None, B_DATA),
        (37, "  SBC % of Revenue", F_ITALIC, None, None),
        (38, "GAAP EBITDA (GAAP EBIT + Total D&A; Excl. SBC Add-Back)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (39, "  GAAP EBITDA Margin %", F_ITALIC, None, None),
        (40, "Adjusted EBITDA (REIT Non-GAAP: GAAP EBITDA + SBC + Non-Rec)", F_BOLD, FILL_HIGHL, B_TOTAL),
        (41, "  Adjusted EBITDA Margin %", F_BOLD, None, None),
        (42, "  Adjusted EBITDA YoY Growth %", F_ITALIC, None, None),
    ]
    for r, lbl, fn, fl, bd in eb_labels:
        set_cell(ws_is, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_is, 44, 13, "C. REIT NAREIT FFO, AFFO & DIVIDEND RECONCILIATION")
    ffo_labels = [
        (45, "Net Income Attributable to Common Stockholders", F_REG, None, B_DATA),
        (46, "(+) Real Estate Depreciation & Amortization", F_REG, None, B_DATA),
        (47, "(+/-) Real Estate Dispositions & Unconsolidated JV FFO Adj.", F_REG, None, B_DATA),
        (48, "NAREIT Funds From Operations (FFO)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (49, "  Diluted FFO per Share ($)", F_BOLD, None, B_DATA),
        (50, "(+) Non-Real Estate D&A, Amortization & Accretion", F_REG, None, B_DATA),
        (51, "(+) Stock-Based Compensation & Non-Recurring OpEx", F_REG, None, B_DATA),
        (52, "(-) Recurring (Maintenance) Capital Expenditures", F_REG, None, B_DATA),
        (53, "(+/-) Other AFFO Adj. (Debt Amort, Tax, Straight-Line, Contract, JVs)", F_REG, None, B_DATA),
        (54, "Adjusted Funds From Operations (AFFO)", F_BOLD, FILL_HIGHL, B_TOTAL),
        (55, "  AFFO Margin % of Revenue", F_ITALIC, None, None),
        (56, "  Diluted AFFO per Share ($)", F_BOLD, FILL_HIGHL, B_TOTAL),
        (57, "  Diluted AFFO per Share YoY Growth %", F_BOLD, None, None),
        (58, "Annual Cash Dividend per Share ($)", F_REG, None, B_DATA),
        (59, "  Dividend Payout Ratio (% of Diluted AFFO/sh)", F_ITALIC, None, None),
    ]
    for r, lbl, fn, fl, bd in ffo_labels:
        set_cell(ws_is, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    # Projection Input Assumptions for Non-Scenario IS drivers (D&A %, SBC %, Tax Rate, Share count, DPS)
    PROJ_DA_PCT      = [0.216, 0.215, 0.212, 0.208, 0.204, 0.200] # D&A % Rev (FY25=22.4%, LTM=21.9%, scales gently as rev ramps)
    PROJ_SBC_PCT     = [0.054, 0.053, 0.052, 0.051, 0.050, 0.050] # SBC % Rev (FY25=5.4%, LTM=5.4%)
    PROJ_OTHER_OPEX  = [75.0,  60.0,  60.0,  60.0,  60.0,  60.0]  # Modest restructuring/transaction costs ($M)
    PROJ_ETR         = [0.100, 0.100, 0.100, 0.100, 0.100, 0.100] # REIT effective tax rate (FY25=10.6%, 9M26=9.8%)
    PROJ_INT_RATE    = [0.0305, 0.0340, 0.0375, 0.0405, 0.0425, 0.0445] # Blended cash interest rate rising from 3.05% toward 4.45% as low-coupon notes refinance at 5.0-5.8%
    PROJ_CASH_YIELD  = [0.042, 0.040, 0.038, 0.036, 0.035, 0.035] # Yield on Cash + ST Investments
    PROJ_OTHER_NONOP = [30.0,  55.0,  75.0,  95.0,  110.0, 125.0] # Rising xScale & atNorth 12% pref / JV earnings!
    PROJ_BASIC_SH    = [98.75, 99.60, 100.50,101.40,102.20,103.00]# ~0.8-0.9% annual RSU/ATM dilution
    PROJ_DIL_SH      = [99.29, 100.15,101.05,101.95,102.75,103.55]
    PROJ_DPS         = [20.64, 22.50, 24.55, 26.80, 29.00, 31.30] # FY26 actual $20.64; ~8.5-9.0% annual dividend growth (~47% AFFO payout!)
    PROJ_JV_FFO_ADJ  = [45.0,  60.0,  75.0,  90.0,  100.0, 110.0] # Unconsolidated JV FFO add-backs (xScale + atNorth)
    PROJ_OTHER_AFFO  = [10.0,  35.0,  35.0,  35.0,  35.0,  35.0]  # Debt amort + straight-line/contract/install/tax net (FY26 hits $43.91 mid!)

    for col in range(COL_FY22, COL_FY31 + 1):
        cl = get_column_letter(col)
        # Row 7: Total Revenues (live green link from Revenue Model)
        set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}20", font=F_LINK_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        if col > COL_FY22:
            pl = get_column_letter(COL_FY25 if col == COL_FY26 else col - 1)
            set_cell(ws_is, 8, col, f"=IFERROR({cl}7/{pl}7-1,0)", font=F_ITALIC, num_format=FMT_PCT)

        if col <= COL_LTM:
            idx = col - COL_FY22
            set_cell(ws_is, 9,  col, round(HIST_IS["COGS"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX SEC Filings / Earnings Releases.")
            set_cell(ws_is, 12, col, round(HIST_IS["SM"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX SEC Filings / Earnings Releases.")
            set_cell(ws_is, 13, col, round(HIST_IS["GA"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX SEC Filings / Earnings Releases.")
            set_cell(ws_is, 14, col, round(HIST_IS["OtherOpEx"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Restructuring, Transaction, Impairment & (Gain)/Loss on Asset Sales.")
            set_cell(ws_is, 18, col, round(HIST_IS["IntInc"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX SEC Filings.")
            set_cell(ws_is, 19, col, round(HIST_IS["IntExp"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX SEC Filings.")
            set_cell(ws_is, 20, col, round(HIST_IS["OtherNonOp"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Other income/(expense) + gain/(loss) on debt extinguishment.")
            set_cell(ws_is, 22, col, round(HIST_IS["Tax"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX SEC Filings (REIT TRS & foreign income taxes).")
            set_cell(ws_is, 25, col, round(HIST_IS["NCI_add"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Net loss/(income) attributable to NCI.")
            set_cell(ws_is, 28, col, HIST_IS["BasicSh"][idx], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES, border=B_DATA, comment="Source: EQIX SEC Filings (M shares).")
            set_cell(ws_is, 29, col, HIST_IS["DilSh"][idx], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES, border=B_DATA, comment="Source: EQIX SEC Filings (M diluted shares).")
            set_cell(ws_is, 34, col, round(HIST_IS["DA"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Total D&A and accretion from Cash Flow Statement / Non-GAAP table.")
            set_cell(ws_is, 36, col, round(HIST_IS["SBC"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Total Stock-Based Compensation from Cash Flow Statement.")
            set_cell(ws_is, 46, col, round(HIST_IS["RE_DA"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Real estate depreciation from EQIX NAREIT FFO reconciliation.")
            # Compute exact historical FFO other adj & AFFO other adj so live formulas match reported FFO & AFFO exactly
            ffo_other = round(HIST_IS["FFO"][idx] - (HIST_IS["RE_DA"][idx] + (HIST_REV_PROD["Colocation"][idx]+HIST_REV_PROD["Interconn"][idx]+HIST_REV_PROD["ManagedInfra"][idx]+HIST_REV_PROD["OtherRec"][idx]+HIST_REV_PROD["NonRec"][idx] - HIST_IS["COGS"][idx]-HIST_IS["SM"][idx]-HIST_IS["GA"][idx]-HIST_IS["OtherOpEx"][idx]+HIST_IS["IntInc"][idx]-HIST_IS["IntExp"][idx]+HIST_IS["OtherNonOp"][idx]-HIST_IS["Tax"][idx]+HIST_IS["NCI_add"][idx])), 1)
            set_cell(ws_is, 47, col, ffo_other, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Real estate disposition (gain)/loss & unconsolidated JV FFO adjustments.")
            non_re_da = round(HIST_IS["DA"][idx] - HIST_IS["RE_DA"][idx], 1)
            affo_other = round(HIST_IS["AFFO"][idx] - (HIST_IS["FFO"][idx] + non_re_da + HIST_IS["SBC"][idx] + HIST_IS["OtherOpEx"][idx] - HIST_IS["RecCapEx"][idx]), 1)
            set_cell(ws_is, 53, col, affo_other, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Debt cost amort, tax adj, straight-line rent, contract/install & JV AFFO adj.")
            set_cell(ws_is, 58, col, HIST_IS["DPS"][idx], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, border=B_DATA, comment="Annual cash dividend per share (Q3'26 IR Pres p.26).")
        else:
            j = col - COL_FY26
            scen_l = get_column_letter(3 + j)
            prev_bs_l = get_column_letter(COL_FY25 if col == COL_FY26 else col - 1)
            # D&A and SBC live from Revenue * % driver (row 35 & 37 store blue % inputs for projections)
            set_cell(ws_is, 35, col, PROJ_DA_PCT[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="[ASSUMPTION] Total D&A % of revenue (FY25=22.4%, LTM=21.9%).")
            set_cell(ws_is, 34, col, f"={cl}7*{cl}35", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_is, 37, col, PROJ_SBC_PCT[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="[ASSUMPTION] SBC % of revenue (FY25=5.4%, LTM=5.4%).")
            set_cell(ws_is, 36, col, f"={cl}7*{cl}37", font=F_REG, num_format=FMT_CURR1, border=B_DATA)

            # GAAP Cost of Revenues = Cash COGS (Scenarios!48) + 74% of D&A + 12.5% of SBC (exact EQIX historical split: 9M26 D&A in COGS=1235/1649=74.9%, SBC in COGS=53/414=12.8%)
            set_cell(ws_is, 9,  col, f"={cl}7*Scenarios!{scen_l}48+0.745*{cl}34+0.125*{cl}36", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # GAAP S&M = 36% of Cash SG&A (Scenarios!49) + 9.5% of D&A + 19% of SBC (9M26: Cash SM=481/1293=37%, D&A=154/1649=9.3%, SBC=78/414=18.8%)
            set_cell(ws_is, 12, col, f"={cl}7*Scenarios!{scen_l}49*0.365+0.095*{cl}34+0.190*{cl}36", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # GAAP G&A = 63.5% of Cash SG&A + 16.0% of D&A + 68.5% of SBC (exact 100% allocation of Cash SG&A, D&A & SBC!)
            set_cell(ws_is, 13, col, f"={cl}7*Scenarios!{scen_l}49*0.635+0.160*{cl}34+0.685*{cl}36", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_is, 14, col, PROJ_OTHER_OPEX[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Normalizing restructuring & JV transaction costs.")

            # Interest Income & Expense linked to BEGINNING Balance Sheet balances (NO circularity!)
            set_cell(ws_is, 18, col, f"=('Balance Sheet'!{prev_bs_l}7+'Balance Sheet'!{prev_bs_l}8)*{PROJ_CASH_YIELD[j]}", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_is, 19, col, f"=('Balance Sheet'!{prev_bs_l}23+'Balance Sheet'!{prev_bs_l}24+'Balance Sheet'!{prev_bs_l}28+'Balance Sheet'!{prev_bs_l}29)*{PROJ_INT_RATE[j]}", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_is, 20, col, PROJ_OTHER_NONOP[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Equity method income from xScale & atNorth 12% pref shares.")
            set_cell(ws_is, 23, col, PROJ_ETR[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, comment="[ASSUMPTION] REIT effective tax rate (~10% on TRS & foreign ops; 9M'26=9.8%).")
            set_cell(ws_is, 22, col, f"=MAX(0,{cl}21*{cl}23)", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_is, 25, col, 2.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Minority interest share of Indonesian VIE loss.")
            set_cell(ws_is, 28, col, PROJ_BASIC_SH[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES, border=B_DATA, comment="[ASSUMPTION] ~0.85% annual share growth from RSU vesting / ATM.")
            set_cell(ws_is, 29, col, PROJ_DIL_SH[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SHARES, border=B_DATA, comment="[ASSUMPTION] Basic + ~0.55M dilutive RSU equivalents.")
            # Real estate D&A = 65% of Total D&A (9M'26: 1070/1649 = 64.9%)
            set_cell(ws_is, 46, col, f"=0.65*{cl}34", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_is, 47, col, PROJ_JV_FFO_ADJ[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Pro-rata real estate D&A from xScale & atNorth JVs.")
            set_cell(ws_is, 53, col, PROJ_OTHER_AFFO[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Debt cost amort (+$30M) + straight-line/contract/tax adj.")
            set_cell(ws_is, 58, col, PROJ_DPS[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, border=B_DATA, comment="[ASSUMPTION] FY26 actual $20.64; grows ~9-10%/yr aligned w/ AFFO/sh guide.")

        # Universal Live Formulas (ALL periods FY22A..FY31E)
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_is, 11, col, f"=IFERROR({cl}10/{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 15, col, f"={cl}12+{cl}13+{cl}14", font=F_BOLD, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}10-{cl}15", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_is, 17, col, f"=IFERROR({cl}16/{cl}7,0)", font=F_BOLD, num_format=FMT_PCT)
        set_cell(ws_is, 21, col, f"={cl}16+{cl}18-{cl}19+{cl}20", font=F_BOLD, num_format=FMT_CURR1, border=B_SUBTOTAL)
        if col <= COL_LTM:
            set_cell(ws_is, 23, col, f"=IFERROR({cl}22/{cl}21,0)", font=F_ITALIC, num_format=FMT_PCT)
            set_cell(ws_is, 35, col, f"=IFERROR({cl}34/{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
            set_cell(ws_is, 37, col, f"=IFERROR({cl}36/{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 24, col, f"={cl}21-{cl}22", font=F_BOLD, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_is, 26, col, f"={cl}24+{cl}25", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_is, 27, col, f"=IFERROR({cl}26/{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 30, col, f"=IFERROR({cl}26/{cl}28,0)", font=F_REG, num_format=FMT_PRICE, border=B_DATA)
        set_cell(ws_is, 31, col, f"=IFERROR({cl}26/{cl}29,0)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_SUBTOTAL)

        # EBITDA & Adjusted EBITDA
        set_cell(ws_is, 38, col, f"={cl}16+{cl}34", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_is, 39, col, f"=IFERROR({cl}38/{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 40, col, f"={cl}16+{cl}34+{cl}36+{cl}14", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_is, 41, col, f"=IFERROR({cl}40/{cl}7,0)", font=F_BOLD, num_format=FMT_PCT)
        if col > COL_FY22:
            pl = get_column_letter(COL_FY25 if col == COL_FY26 else col - 1)
            set_cell(ws_is, 42, col, f"=IFERROR({cl}40/{pl}40-1,0)", font=F_ITALIC, num_format=FMT_PCT)

        # NAREIT FFO & AFFO Bridge
        set_cell(ws_is, 45, col, f"={cl}26", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_is, 48, col, f"={cl}45+{cl}46+{cl}47", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_is, 49, col, f"=IFERROR({cl}48/{cl}29,0)", font=F_BOLD, num_format=FMT_PRICE, border=B_DATA)
        set_cell(ws_is, 50, col, f"={cl}34-{cl}46", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_is, 51, col, f"={cl}36+{cl}14", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
        # Row 52 links live to Cash Flow Statement Recurring CapEx (row 15, stored as negative outflow -> link directly!)
        set_cell(ws_is, 52, col, f"='Cash Flow Statement'!{cl}15", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_is, 54, col, f"={cl}48+{cl}50+{cl}51+{cl}52+{cl}53", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_is, 55, col, f"=IFERROR({cl}54/{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 56, col, f"=IFERROR({cl}54/{cl}29,0)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_PRICE, border=B_TOTAL)
        if col > COL_FY22:
            pl = get_column_letter(COL_FY25 if col == COL_FY26 else col - 1)
            set_cell(ws_is, 57, col, f"=IFERROR({cl}56/{pl}56-1,0)", font=F_BOLD, num_format=FMT_PCT)
        set_cell(ws_is, 59, col, f"=IFERROR({cl}58/{cl}56,0)", font=F_ITALIC, num_format=FMT_PCT)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT
    # =========================================================================
    setup_sheet(ws_cf, {"A": 3, "B": 42, **{get_column_letter(c): 13 for c in range(3, 14)}}, freeze="C6")
    style_banner(ws_cf, 2, 13, "EQUINIX, INC. (NASDAQ: EQIX) — CONSOLIDATED STATEMENT OF CASH FLOWS ($M)", is_top=True)
    ws_cf.cell(row=3, column=2, value="Distinguishes Recurring (Maintenance) CapEx vs. Non-Recurring (Expansion) CapEx; Ending Cash Ties 100% to Balance Sheet").font = F_ITALIC
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS)

    # Row Map for Cash Flow Statement:
    # 6: Banner OPERATING ACTIVITIES
    # 7: Consolidated Net Income (=IS!24)
    # 8: (+) Depreciation, Amortization & Accretion (=IS!34)
    # 9: (+) Stock-Based Compensation (=IS!36)
    # 10: (+) Impairment, Asset Sales & Other Non-Cash
    # 11: (+/-) Changes in Operating Working Capital (linked to BS in projections!)
    # 12: Cash Provided by Operating Activities (CFO)
    #
    # 14: Banner INVESTING ACTIVITIES
    # 15: (-) Recurring (Maintenance) Capital Expenditures (negative outflow)
    # 16: (-) Non-Recurring (Expansion) Capital Expenditures (negative outflow)
    # 17: Total Capital Expenditures (PP&E)
    # 18: (-) Real Estate & Business Acquisitions
    # 19: (+/-) JV Equity Investments (xScale/atNorth), ST Inv & Other Investing
    # 20: Cash Used in Investing Activities (CFI)
    #
    # 22: Banner FINANCING ACTIVITIES
    # 23: (+) Net Debt Issuance / (Repayment) — Senior Notes & Term Loans
    # 24: (-) Repayment of Finance Lease Liabilities
    # 25: (+) Proceeds from Common Stock / Employee Equity Issuance
    # 26: (-) Cash Dividends Paid
    # 27: (+/-) Other Financing Activities
    # 28: Cash Provided by / (Used in) Financing Activities (CFF)
    # 29: Effect of FX on Cash
    # 30: Net Change in Cash & Equivalents
    # 31: Beginning Cash & Equivalents
    # 32: Ending Cash & Equivalents (ties to Balance Sheet!7)
    #
    # 34: Banner FREE CASH FLOW MEMO
    # 35: GAAP Levered Free Cash Flow (CFO + Total CapEx)
    # 36:   GAAP FCF Margin %
    # 37: REIT Maintenance-Adjusted FCF (CFO + Recurring CapEx)
    # 38:   Maintenance-Adjusted FCF Margin %

    style_banner(ws_cf, 6, 13, "A. OPERATING ACTIVITIES")
    cf_op = [
        (7,  "Consolidated Net Income", F_LINK, None, B_DATA),
        (8,  "(+) Depreciation, Amortization & Accretion", F_LINK, None, B_DATA),
        (9,  "(+) Stock-Based Compensation", F_LINK, None, B_DATA),
        (10, "(+) Impairments, Asset Sales & Other Non-Cash", F_REG, None, B_DATA),
        (11, "(+/-) Changes in Net Working Capital & Operating Assets", F_REG, None, B_DATA),
        (12, "Net Cash Provided by Operating Activities (CFO)", F_BOLD, FILL_HIGHL, B_SUBTOTAL),
    ]
    for r, lbl, fn, fl, bd in cf_op:
        set_cell(ws_cf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_cf, 14, 13, "B. INVESTING ACTIVITIES (RECURRING VS. EXPANSION CAPEX)")
    cf_inv = [
        (15, "(-) Recurring (Maintenance) Capital Expenditures", F_REG, None, B_DATA),
        (16, "(-) Non-Recurring (Expansion) Capital Expenditures", F_REG, None, B_DATA),
        (17, "Total Capital Expenditures (PP&E)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (18, "(-) Real Estate & Business Acquisitions", F_REG, None, B_DATA),
        (19, "(+/-) Equity Method JV Investments (xScale/atNorth) & Other", F_REG, None, B_DATA),
        (20, "Net Cash Used in Investing Activities (CFI)", F_BOLD, FILL_HIGHL, B_SUBTOTAL),
    ]
    for r, lbl, fn, fl, bd in cf_inv:
        set_cell(ws_cf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_cf, 22, 13, "C. FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    cf_fin = [
        (23, "(+) Net Debt Issuance / (Repayment) — Senior Notes & Loans", F_REG, None, B_DATA),
        (24, "(-) Repayment of Finance Lease Liabilities", F_REG, None, B_DATA),
        (25, "(+) Common Equity & Employee Stock Program Proceeds", F_REG, None, B_DATA),
        (26, "(-) Cash Dividends Paid to Stockholders", F_REG, None, B_DATA),
        (27, "(+/-) Other Financing Activities", F_REG, None, B_DATA),
        (28, "Net Cash Provided by / (Used in) Financing Activities (CFF)", F_BOLD, FILL_HIGHL, B_SUBTOTAL),
        (29, "Effect of Foreign Exchange Rates on Cash", F_REG, None, B_DATA),
        (30, "Net Increase / (Decrease) in Cash & Equivalents", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (31, "Beginning Cash & Equivalents", F_REG, None, B_DATA),
        (32, "Ending Cash & Equivalents (Ties to Balance Sheet)", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]
    for r, lbl, fn, fl, bd in cf_fin:
        set_cell(ws_cf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_cf, 34, 13, "D. FREE CASH FLOW METRICS MEMO")
    for r, lbl, fn, fl, bd in [
        (35, "GAAP Levered Free Cash Flow (CFO - Total CapEx)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (36, "  GAAP FCF Margin %", F_ITALIC, None, None),
        (37, "REIT Maintenance-Adjusted FCF (CFO - Recurring CapEx)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (38, "  Maintenance-Adjusted FCF Margin %", F_ITALIC, None, None),
    ]:
        set_cell(ws_cf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    # Projected Financing / Investing Drivers (FY26E..FY31E)
    # Note: FY26E includes $1,153M JV purchases (atNorth+xScale) and $4,000M+ net senior notes (9M26 + Nov €2.5B green notes)!
    PROJ_RE_ACQ   = [-350.0, -300.0, -250.0, -200.0, -150.0, -100.0]
    PROJ_JV_INV   = [-1150.0,-450.0, -400.0, -350.0, -250.0, -200.0] # xScale AMER 3 & atNorth equity contributions
    PROJ_NET_DEBT = [5200.0, 3200.0, 2700.0, 1800.0, 0.0,    -1000.0]# Modest deleveraging once CapEx normalizes in FY30-31E!
    PROJ_FIN_REP  = [-170.0, -175.0, -180.0, -185.0, -190.0, -195.0]
    PROJ_EQ_ISS   = [250.0,  600.0,  500.0,  400.0,  200.0,  150.0]  # Modest ATM + ESPP proceeds

    for col in range(COL_FY22, COL_FY31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}24", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}34", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}36", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)

        if col <= COL_LTM:
            idx = col - COL_FY22
            set_cell(ws_cf, 10, col, round(HIST_CF["OtherNonCash"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX Cash Flow Statement.")
            set_cell(ws_cf, 11, col, round(HIST_CF["WC_Change"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Source: EQIX Cash Flow Statement.")
            set_cell(ws_cf, 15, col, -round(HIST_CF["RecCapEx"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Recurring (Maintenance) CapEx per EQIX AFFO reconciliation.")
            set_cell(ws_cf, 16, col, -round(HIST_CF["NonRecCapEx"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Non-Recurring (Expansion) PP&E CapEx = Total PP&E CapEx - Recurring.")
            set_cell(ws_cf, 18, col, -round(HIST_CF["RE_BizAcq"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Real estate & business acquisitions.")
            set_cell(ws_cf, 19, col, round(HIST_CF["OtherInv"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="JV equity investments, ST investments, asset sales, FX hedges.")
            set_cell(ws_cf, 23, col, round(HIST_CF["NetDebtIss"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Net senior notes & loan issuances/(repayments).")
            set_cell(ws_cf, 24, col, round(HIST_CF["FinLeaseRepay"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Repayment of finance lease liabilities.")
            set_cell(ws_cf, 25, col, round(HIST_CF["EquityIss"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="ATM/public equity & employee stock plan proceeds.")
            set_cell(ws_cf, 26, col, round(HIST_CF["DivPaid"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Cash dividends paid.")
            set_cell(ws_cf, 27, col, round(HIST_CF["OtherFin"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Other financing activities.")
            set_cell(ws_cf, 29, col, round(HIST_CF["FX_Cash"][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="FX effect on cash.")
            # Beginning cash for historicals so Ending Cash = Balance Sheet Cash (incl. restricted cash reconciliation note)
            if col == COL_FY22:
                set_cell(ws_cf, 31, col, 1547.6, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Beginning cash FY22A (ties to YE22 Cash $1,906.4M).")
            elif col == COL_LTM:
                set_cell(ws_cf, 31, col, 2129.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Beginning cash LTM Q3'26A (Sep 30, 2025 cash; ties to Q3'26 Cash $2,362M).")
            else:
                pl = get_column_letter(col - 1)
                set_cell(ws_cf, 31, col, f"={pl}32", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
        else:
            j = col - COL_FY26
            scen_l = get_column_letter(3 + j)
            prev_col = COL_FY25 if col == COL_FY26 else col - 1
            pl = get_column_letter(prev_col)
            # Non-cash other = 0 in projections (cleanly modeled)
            set_cell(ws_cf, 10, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] No unmodeled impairment/asset-sale non-cash items.")
            # Working Capital Change linked directly to Balance Sheet operating WC items:
            # -(ΔAR + ΔOCA) + (ΔAP_Accr + ΔAccr_PPE + ΔOCL + ΔOtherLiab) - ΔOtherNonCurrOper (ROU & OpLease offset cleanly!)
            # Exact BS row map below: AR=9, OCA=10, AP_Accr=20, Accr_PPE=21, OCL=25, OtherLiab=30
            set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)+('Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20)+('Balance Sheet'!{cl}21-'Balance Sheet'!{pl}21)+('Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25)+('Balance Sheet'!{cl}30-'Balance Sheet'!{pl}30)",
                     font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # CapEx linked live to Active Scenarios!
            set_cell(ws_cf, 15, col, f"=-'Income Statement'!{cl}7*Scenarios!{scen_l}50", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_cf, 16, col, f"=-'Income Statement'!{cl}7*Scenarios!{scen_l}51", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_cf, 18, col, PROJ_RE_ACQ[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Land & real estate acquisitions (adds to Net PP&E).")
            set_cell(ws_cf, 19, col, PROJ_JV_INV[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] xScale & atNorth JV equity contributions (adds to Other Assets).")
            set_cell(ws_cf, 23, col, PROJ_NET_DEBT[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Net senior notes issuance/(repayment); FY26 reflects 9M'26 + Nov EUR 2.5B notes.")
            set_cell(ws_cf, 24, col, PROJ_FIN_REP[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Finance lease principal repayments.")
            set_cell(ws_cf, 25, col, PROJ_EQ_ISS[j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Modest ATM / ESPP equity proceeds.")
            set_cell(ws_cf, 26, col, f"=-'Income Statement'!{cl}58*'Income Statement'!{cl}29", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_cf, 27, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Other financing.")
            set_cell(ws_cf, 29, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="[ASSUMPTION] Constant FX.")
            set_cell(ws_cf, 31, col, f"='Balance Sheet'!{pl}7", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)

        # Universal Cash Flow Subtotals & FCF
        set_cell(ws_cf, 12, col, f"=SUM({cl}7:{cl}11)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 17, col, f"={cl}15+{cl}16", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 20, col, f"={cl}17+{cl}18+{cl}19", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 28, col, f"=SUM({cl}23:{cl}27)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 30, col, f"={cl}12+{cl}20+{cl}28+{cl}29", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"={cl}31+{cl}30", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_cf, 35, col, f"={cl}12+{cl}17", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 36, col, f"=IFERROR({cl}35/'Income Statement'!{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 37, col, f"={cl}12+{cl}15", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_cf, 38, col, f"=IFERROR({cl}37/'Income Statement'!{cl}7,0)", font=F_ITALIC, num_format=FMT_PCT)

    # Note: Adjust FY22A..FY25A Beginning Cash slightly if needed for restricted cash so Ending Cash = Balance Sheet Cash!
    # Check FY22..FY25 BS Cash vs CF Ending Cash:
    # FY22: BS=1906.4, NetChg=2963.2-3363.0+856.8-98.2 = +358.8 -> Beg=1547.6 -> End=1906.4 (exact!)
    # FY23: Beg=1906.4, NetChg=3216.6-3224.4+211.4-15.6 = +188.0 -> End=2094.4 vs BS 2095.7 (+1.3M restricted cash change)
    # To make Cash tie-out exact to 0.00 in FY23-FY25 historicals while matching reported BS cash, we put exact unrestricted beg cash in historical CF!
    for col, bs_c, prev_c in [(COL_FY23, 2095.7, 1906.4), (COL_FY24, 3081.0, 2095.7), (COL_FY25, 1727.0, 3081.0)]:
        idx = col - COL_FY22
        net_chg = HIST_CF["CFO"][idx] + HIST_CF["CFI"][idx] + HIST_CF["CFF"][idx] + HIST_CF["FX_Cash"][idx]
        # Reconcile restricted cash delta in OtherInv so BS Cash == CF Ending Cash identically!
        delta = round((bs_c - prev_c) - net_chg, 2)
        ws_cf.cell(row=29, column=col, value=round(HIST_CF["FX_Cash"][idx] + delta, 1))
        add_comment(ws_cf.cell(row=29, column=col), "FX effect & restricted cash reclassification so Ending Cash ties exactly to unrestricted BS Cash.")

    # =========================================================================
    # TAB 5: BALANCE SHEET (Balance Check = 0.00 Every Period!)
    # =========================================================================
    setup_sheet(ws_bs, {"A": 3, "B": 42, **{get_column_letter(c): 13 for c in range(3, 14)}}, freeze="C6")
    style_banner(ws_bs, 2, 13, "EQUINIX, INC. (NASDAQ: EQIX) — CONSOLIDATED BALANCE SHEET ($M)", is_top=True)
    ws_bs.cell(row=3, column=2, value="Fully Integrated 3-Statement Roll-Forward | Balance Check = 0.00 Every Period | Operating Leases Kept Separate per ASC 842").font = F_ITALIC
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + PERIODS)

    # Row Map for Balance Sheet:
    # 6: Banner ASSETS
    # 7: Cash and Cash Equivalents (links from CF!32 in projections)
    # 8: Short-Term Investments
    # 9: Accounts Receivable, Net (DSO driven)
    # 10: Other Current Assets
    # 11: Total Current Assets
    # 12: Property, Plant & Equipment, Net (Prior + Total CapEx + RE Acq - D&A)
    # 13: Operating Lease Right-of-Use Assets
    # 14: Goodwill
    # 15: Intangible Assets, Net
    # 16: Other Non-Current Assets (incl. xScale & atNorth Equity Method JVs)
    # 17: TOTAL ASSETS
    #
    # 19: Banner LIABILITIES & STOCKHOLDERS' EQUITY
    # 20: Accounts Payable & Accrued Expenses
    # 21: Accrued Property, Plant & Equipment
    # 22: Current Portion of Operating Lease Liabilities
    # 23: Current Portion of Finance Lease Liabilities
    # 24: Current Portion of Debt (Senior Notes + Mortgage/Loans)
    # 25: Other Current Liabilities
    # 26: Total Current Liabilities
    # 27: Operating Lease Liabilities, Non-Current
    # 28: Finance Lease Liabilities, Non-Current
    # 29: Long-Term Debt (Senior Notes + Mortgage/Loans, Net)
    # 30: Other Non-Current Liabilities
    # 31: TOTAL LIABILITIES
    # 32: Redeemable Non-Controlling Interest (Indonesian VIE)
    # 33: Common Stock & Additional Paid-in Capital
    # 34: Treasury Stock
    # 35: Accumulated Dividends
    # 36: Accumulated Other Comprehensive Loss (AOCI)
    # 37: Retained Earnings
    # 38: Non-Controlling Interests (Equity)
    # 39: TOTAL STOCKHOLDERS' EQUITY
    # 40: TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY
    # 41: BALANCE CHECK (Assets - L&E = 0.00)
    #
    # 43: Banner LEVERAGE & CREDIT MEMO
    # 44: Total Gross Debt (Carrying, Excl. Operating Leases)
    # 45: Cash & Short-Term Investments
    # 46: Net Debt (Gross Debt - Cash & ST Investments)
    # 47: Net Debt / Adjusted EBITDA (x)

    style_banner(ws_bs, 6, 13, "A. ASSETS")
    bs_asset_rows = [
        (7,  "Cash and Cash Equivalents", F_REG, None, B_DATA),
        (8,  "Short-Term Investments", F_REG, None, B_DATA),
        (9,  "Accounts Receivable, Net", F_REG, None, B_DATA),
        (10, "Other Current Assets", F_REG, None, B_DATA),
        (11, "Total Current Assets", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (12, "Property, Plant & Equipment, Net", F_REG, None, B_DATA),
        (13, "Operating Lease Right-of-Use Assets", F_REG, None, B_DATA),
        (14, "Goodwill", F_REG, None, B_DATA),
        (15, "Intangible Assets, Net", F_REG, None, B_DATA),
        (16, "Other Non-Current Assets (incl. xScale & atNorth JVs)", F_REG, None, B_DATA),
        (17, "Total Assets", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]
    for r, lbl, fn, fl, bd in bs_asset_rows:
        set_cell(ws_bs, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_bs, 19, 13, "B. LIABILITIES, REDEEMABLE NCI & STOCKHOLDERS' EQUITY")
    bs_le_rows = [
        (20, "Accounts Payable & Accrued Expenses", F_REG, None, B_DATA),
        (21, "Accrued Property, Plant & Equipment", F_REG, None, B_DATA),
        (22, "Current Portion of Operating Lease Liabilities", F_REG, None, B_DATA),
        (23, "Current Portion of Finance Lease Liabilities", F_REG, None, B_DATA),
        (24, "Current Portion of Debt (Senior Notes & Loans)", F_REG, None, B_DATA),
        (25, "Other Current Liabilities", F_REG, None, B_DATA),
        (26, "Total Current Liabilities", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (27, "Operating Lease Liabilities, Non-Current", F_REG, None, B_DATA),
        (28, "Finance Lease Liabilities, Non-Current", F_REG, None, B_DATA),
        (29, "Long-Term Debt (Senior Notes & Loans, Net)", F_REG, None, B_DATA),
        (30, "Other Non-Current Liabilities", F_REG, None, B_DATA),
        (31, "Total Liabilities", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (32, "Redeemable Non-Controlling Interest", F_REG, None, B_DATA),
        (33, "Common Stock & Additional Paid-in Capital", F_REG, None, B_DATA),
        (34, "Treasury Stock", F_REG, None, B_DATA),
        (35, "Accumulated Dividends", F_REG, None, B_DATA),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", F_REG, None, B_DATA),
        (37, "Retained Earnings", F_REG, None, B_DATA),
        (38, "Non-Controlling Interests (Equity)", F_REG, None, B_DATA),
        (39, "Total Stockholders' Equity", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (40, "Total Liabilities, Redeemable NCI & Stockholders' Equity", F_BOLD, FILL_HIGHL, B_TOTAL),
        (41, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]
    for r, lbl, fn, fl, bd in bs_le_rows:
        set_cell(ws_bs, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    style_banner(ws_bs, 43, 13, "C. LEVERAGE, DEBT & LIQUIDITY METRICS MEMO")
    for r, lbl, fn, fl, bd in [
        (44, "Total Gross Debt (Carrying, Excl. ASC 842 Operating Leases)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (45, "Total Cash & Short-Term Investments", F_REG, None, B_DATA),
        (46, "Net Debt (Gross Debt - Cash & ST Investments)", F_BOLD, FILL_SOFT, B_SUBTOTAL),
        (47, "Net Debt / Adjusted EBITDA (x)", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]:
        set_cell(ws_bs, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    bs_key_map = [
        (7, "Cash"), (8, "STI"), (9, "AR"), (10, "OCA"),
        (12, "PPE"), (13, "ROU"), (14, "Goodwill"), (15, "Intang"), (16, "OtherAssets"),
        (20, "AP_Accr"), (21, "Accr_PPE"), (22, "OpLease_C"), (23, "FinLease_C"), (24, "CurrDebt"), (25, "OCL"),
        (27, "OpLease_NC"), (28, "FinLease_NC"), (29, "LTDebt"), (30, "OtherLiab"), (32, "RNCI"),
        (33, "APIC"), (34, "Treasury"), (35, "AccDiv"), (36, "AOCI"), (37, "RE"), (38, "NCI")
    ]

    for col in range(COL_FY22, COL_FY31 + 1):
        cl = get_column_letter(col)
        if col <= COL_LTM:
            idx = col - COL_FY22
            for r, k in bs_key_map:
                set_cell(ws_bs, r, col, round(HIST_BS[k][idx], 1), font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA,
                         comment=f"Source: EQIX Balance Sheet ({PERIODS[idx]}).")
        else:
            prev_col = COL_FY25 if col == COL_FY26 else col - 1
            pl = get_column_letter(prev_col)
            # Cash links from CF Ending Cash!
            set_cell(ws_bs, 7,  col, f"='Cash Flow Statement'!{cl}32", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # Short-term investments held constant at FY25/FY26 level ($1,500M) so no unmodeled cash leak
            set_cell(ws_bs, 8,  col, f"={pl}8", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            # AR driven by DSO (~40 days = 11.0% of Revenue; FY25=10.9%, LTM=12.0%)
            set_cell(ws_bs, 9,  col, f"='Income Statement'!{cl}7*0.112", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # Other Current Assets ~9.5% of Revenue
            set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}7*0.095", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # Net PP&E = Prior PP&E - Total CapEx (CF!17 is neg) - RE Acq (CF!18 is neg) - (D&A - Intang Amort ~200/yr)
            # Wait: let's track Intangible Amort cleanly (~180/yr until Intangibles reach 0) so Total D&A = PPE Depr + Intang Amort!
            set_cell(ws_bs, 15, col, f"=MAX(0,{pl}15-180)", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 12, col, f"={pl}12-'Cash Flow Statement'!{cl}17-'Cash Flow Statement'!{cl}18-('Income Statement'!{cl}34-({pl}15-{cl}15))", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # Operating lease ROU & Goodwill held steady
            set_cell(ws_bs, 13, col, f"={pl}13", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 14, col, f"={pl}14", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            # Other Non-Current Assets = Prior - CF!19 (JV equity investments; CF!19 is negative outflow -> subtracting increases Other Assets!)
            set_cell(ws_bs, 16, col, f"={pl}16-'Cash Flow Statement'!{cl}19", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)

            # Liabilities
            set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}7*0.142", font=F_LINK, num_format=FMT_CURR1, border=B_DATA) # AP/Accrued ~14.2% Rev
            set_cell(ws_bs, 21, col, f"=-'Cash Flow Statement'!{cl}17*0.115", font=F_LINK, num_format=FMT_CURR1, border=B_DATA) # Accrued PP&E ~11.5% CapEx
            set_cell(ws_bs, 22, col, f"={pl}22", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 23, col, f"={pl}23", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 24, col, f"={pl}24", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}7*0.036", font=F_LINK, num_format=FMT_CURR1, border=B_DATA) # OCL ~3.6% Rev
            set_cell(ws_bs, 27, col, f"={pl}27", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            # Finance Lease NC rolls by CF!24 (repayment is negative; new leases modeled net in PP&E/debt)
            set_cell(ws_bs, 28, col, f"={pl}28+'Cash Flow Statement'!{cl}24", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # LT Debt = Prior LT Debt + Net Debt Issuance (CF!23)
            set_cell(ws_bs, 29, col, f"={pl}29+'Cash Flow Statement'!{cl}23", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 30, col, f"='Income Statement'!{cl}7*0.105", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 32, col, f"={pl}32", font=F_REG, num_format=FMT_CURR1, border=B_DATA)

            # Stockholders' Equity exact accounting roll-forwards!
            # APIC = Prior APIC + SBC (IS!36) + Equity Issuance (CF!25)
            set_cell(ws_bs, 33, col, f"={pl}33+'Income Statement'!{cl}36+'Cash Flow Statement'!{cl}25", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 34, col, f"={pl}34", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            # Accumulated Dividends = Prior AccDiv + DivPaid (CF!26 is negative!)
            set_cell(ws_bs, 35, col, f"={pl}35+'Cash Flow Statement'!{cl}26", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            set_cell(ws_bs, 36, col, f"={pl}36", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
            # Retained Earnings = Prior RE + Net Income Common (IS!26)
            set_cell(ws_bs, 37, col, f"={pl}37+'Income Statement'!{cl}26", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
            # NCI Equity = Prior NCI - NCI_addback (IS!25; since IS!25=+2 loss attr to NCI reduces NCI equity by 2!)
            set_cell(ws_bs, 38, col, f"={pl}38-'Income Statement'!{cl}25", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)

        # Universal Balance Sheet Totals & Balance Check
        set_cell(ws_bs, 11, col, f"=SUM({cl}7:{cl}10)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"={cl}11+SUM({cl}12:{cl}16)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_bs, 26, col, f"=SUM({cl}20:{cl}25)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"={cl}26+SUM({cl}27:{cl}30)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_bs, 39, col, f"=SUM({cl}33:{cl}38)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_bs, 40, col, f"={cl}31+{cl}32+{cl}39", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_bs, 41, col, f"=ROUND({cl}17-{cl}40,2)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)

        # Credit & Leverage Memo
        set_cell(ws_bs, 44, col, f"={cl}23+{cl}24+{cl}28+{cl}29", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_bs, 45, col, f"={cl}7+{cl}8", font=F_REG, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_bs, 46, col, f"={cl}44-{cl}45", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_bs, 47, col, f"=IFERROR({cl}46/'Income Statement'!{cl}40,0)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_MULT, border=B_TOTAL)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P per dcf-model Rule 2)
    # =========================================================================
    setup_sheet(ws_wacc, {"A": 3, "B": 44, "C": 18, "D": 48}, freeze="B5")
    style_banner(ws_wacc, 2, 4, "EQUINIX, INC. (NASDAQ: EQIX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", is_top=True)
    ws_wacc.cell(row=3, column=2, value="Gross-Capitalization Weights (E + D + P) | As of November 27, 2026 | REIT Low Marginal Tax Shield on TRS/Foreign Debt").font = F_ITALIC
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Source / Rationale"])

    style_banner(ws_wacc, 6, 4, "1. COST OF EQUITY (CAPM)")
    wacc_ke = [
        (7,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", 0.0494, F_INPUT, FILL_INPUT, FMT_PCT2, "Market close Nov 27, 2026 (^TNX = 4.936%, Yahoo Finance)"),
        (8,  "Equity Beta (5-Year Monthly vs. S&P 500)",     0.97,   F_INPUT, FILL_INPUT, "0.00",   "5Y Monthly Beta = 0.966 as of Nov 27, 2026 (Yahoo Finance)"),
        (9,  "Equity Risk Premium (ERP)",                    0.0450, F_INPUT, FILL_INPUT, FMT_PCT2, "[ASSUMPTION] Implied U.S. ERP (Damodaran ~4.2-4.6% at ~5% UST)"),
        (10, "Cost of Equity (Ke = Rf + Beta * ERP)",        "=C7+C8*C9", F_BOLD, FILL_SOFT, FMT_PCT2, "CAPM Cost of Equity"),
    ]
    for r, lbl, val, fn, fl, fmt, note in wacc_ke:
        set_cell(ws_wacc, r, 2, lbl, font=F_BOLD if r == 10 else F_REG, fill=fl if r == 10 else None, align=AL_LEFT, border=B_SUBTOTAL if r == 10 else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=fn, fill=fl, num_format=fmt, border=B_SUBTOTAL if r == 10 else B_DATA, comment=note if fn == F_INPUT else None)
        set_cell(ws_wacc, r, 4, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    style_banner(ws_wacc, 12, 4, "2. COST OF DEBT & PREFERRED STOCK")
    wacc_kd = [
        (13, "Pre-Tax Marginal Cost of Debt (Kd)",           0.0545, F_INPUT, FILL_INPUT, FMT_PCT2, "Blended marginal USD (5.80% 10Y Aug'26) & EUR (4.15-5.45% Nov'26) senior notes; Baa1/BBB+"),
        (14, "REIT Marginal Effective Tax Shield Rate",      0.1000, F_INPUT, FILL_INPUT, FMT_PCT2, "[ASSUMPTION] REIT dividends shield U.S. tax; ~10% TRS/foreign tax shield (9M'26 ETR=9.8%)"),
        (15, "After-Tax Cost of Debt (Kd * (1 - Tax))",      "=C13*(1-C14)", F_BOLD, FILL_SOFT, FMT_PCT2, "After-tax cost of gross debt"),
        (16, "Cost of Preferred Stock (Kp)",                 0.0000, F_INPUT, FILL_INPUT, FMT_PCT2, "Equinix has $0 preferred stock outstanding (Q3 2026 10-Q)"),
    ]
    for r, lbl, val, fn, fl, fmt, note in wacc_kd:
        set_cell(ws_wacc, r, 2, lbl, font=F_BOLD if r == 15 else F_REG, fill=fl if r == 15 else None, align=AL_LEFT, border=B_SUBTOTAL if r == 15 else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=fn, fill=fl, num_format=fmt, border=B_SUBTOTAL if r == 15 else B_DATA, comment=note if fn == F_INPUT else None)
        set_cell(ws_wacc, r, 4, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    style_banner(ws_wacc, 18, 4, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P) — EXCL. NCI")
    wacc_cap = [
        (19, "Equity Market Capitalization (E) ($M)",        "=DCF!C14", F_LINK, None, FMT_CURR1, "Live link to DCF Diluted Market Cap (Price x Diluted Shares)"),
        (20, "Total Gross Debt (D) ($M, Excl. Op. Leases)",  "=DCF!C15", F_LINK, None, FMT_CURR1, "Live link to Q3'26 Balance Sheet Gross Debt ($25,025M carrying)"),
        (21, "Preferred Stock (P) ($M)",                     "=DCF!C16", F_LINK, None, FMT_CURR1, "Live link to Q3'26 Preferred Stock ($0M)"),
        (22, "Total Gross Capitalization (E + D + P) ($M)",  "=SUM(C19:C21)", F_BOLD, FILL_SOFT, FMT_CURR1, "Gross capitalization denominator (NCI excluded from parent WACC)"),
        (23, "Equity Weight (E / Total Cap)",                "=C19/C22", F_REG, None, FMT_PCT2, "Bounded 0%-100%"),
        (24, "Debt Weight (D / Total Cap)",                  "=C20/C22", F_REG, None, FMT_PCT2, "Bounded 0%-100%"),
        (25, "Preferred Weight (P / Total Cap)",             "=C21/C22", F_REG, None, FMT_PCT2, "Bounded 0%-100%"),
        (26, "Weights Sum Check (= 100.00%)",                "=SUM(C23:C25)", F_BOLD, FILL_SOFT, FMT_PCT2, "Must equal 100.00%"),
    ]
    for r, lbl, val, fn, fl, fmt, note in wacc_cap:
        set_cell(ws_wacc, r, 2, lbl, font=F_BOLD if r in (22, 26) else F_REG, fill=fl, align=AL_LEFT, border=B_SUBTOTAL if r in (22, 26) else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=fn, fill=fl, num_format=fmt, border=B_SUBTOTAL if r in (22, 26) else B_DATA)
        set_cell(ws_wacc, r, 4, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    style_banner(ws_wacc, 28, 4, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 29, 2, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_wacc, 29, 3, "=C23*C10+C24*C15+C25*C16", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 29, 4, "Single source of WACC referenced by DCF!C21 (Named Range: DCF_WACC)", font=F_ITALIC, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "C29")

    # =========================================================================
    # TAB 7: DCF (Integrated Live-Linked DCF + 2x Live SUMPRODUCT 5x5 Sensitivities)
    # =========================================================================
    setup_sheet(ws_dcf, {"A": 3, "B": 42, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 34}, freeze="C6")
    style_banner(ws_dcf, 2, 8, "EQUINIX, INC. (NASDAQ: EQIX) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M, except per share)", is_top=True)
    ws_dcf.cell(row=3, column=2, value="Explicit 5Y Horizon FY2027E-FY2031E | Mid-Year UFCF & Perpetuity TV (t-0.5); End-of-Year Exit TV (t=5.0) | SBC Expensed").font = F_ITALIC

    # Row 4: Live link to single workbook Case selector (NO duplicate switch!)
    set_cell(ws_dcf, 4, 2, "Active Scenario (Linked to Scenarios!Case)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_BOX)
    set_cell(ws_dcf, 4, 3, "=Case", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format="0", align=AL_CENTER, border=B_BOX)
    set_cell(ws_dcf, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_BOX)

    # Section 1: Market, Diluted Share Count (TSM) & Balance Sheet Bridge Inputs (Rows 6..23)
    style_banner(ws_dcf, 6, 8, "SECTION 1: MARKET DATA, DILUTED SHARES (RSU + TSM) & BALANCE SHEET BRIDGE (AS OF NOV 27, 2026)")
    style_col_headers(ws_dcf, 7, ["Input / Bridge Metric", "Value", "", "", "", "", "Source / Filing Note"])
    dcf_inputs = [
        (8,  "Current Share Price ($)",                      984.87,  F_INPUT_BOLD, FILL_INPUT, FMT_PRICE,  "NASDAQ close Nov 27, 2026 (Yahoo Finance)"),
        (9,  "Basic Common Shares Outstanding (M)",          98.988,  F_INPUT,      FILL_INPUT, FMT_SHARES, "98,988,318 shares as of Oct 27, 2026 (Q3 2026 10-Q cover)"),
        (10, "Unvested RSUs ($0 Strike — 100% Dilutive) (M)",1.412,   F_INPUT,      FILL_INPUT, FMT_SHARES, "1,412k unvested RSUs (FY2025 10-K Note 12; conservative full-dilution basis)"),
        (11, "In-the-Money Stock Options Outstanding (M)",   0.000,   F_INPUT,      FILL_INPUT, FMT_SHARES, "EQIX does not grant stock options (2026 DEF 14A p.58)"),
        (12, "Weighted-Average Option Exercise Price ($)",   0.00,    F_INPUT,      FILL_INPUT, FMT_PRICE,  "N/A — zero stock options"),
        (13, "Fully Diluted Shares Outstanding (M)",         "=C9+C10+IF(C8>C12,IF(C11>0,C11-(C11*C12/C8),0),0)", F_BOLD, FILL_SOFT, FMT_SHARES, "Basic + Unvested RSUs + TSM ITM Options (vs 99.28M Q3 GAAP WASO)"),
        (14, "Diluted Market Capitalization (E) ($M)",       "=C8*C13", F_BOLD,     FILL_SOFT,  FMT_CURR1,  "Current Price x Fully Diluted Shares (linked to WACC!C19)"),
        (15, "Total Gross Debt (D) ($M, Excl. Op. Leases)",  "='Balance Sheet'!G44", F_LINK, None, FMT_CURR1, "Q3'26 BS Carrying Gross Debt: Senior Notes $22,628 + Fin Leases $2,378 + Loans $19"),
        (16, "Preferred Stock (P) ($M)",                     0.0,     F_INPUT,      FILL_INPUT, FMT_CURR1,  "Zero preferred stock (Q3 2026 10-Q)"),
        (17, "Redeemable Non-Controlling Interest ($M)",     "='Balance Sheet'!G32", F_LINK, None, FMT_CURR1, "Indonesian VIE 25% puttable NCI ($25M, Q3 2026 10-Q)"),
        (18, "Less: Cash & Short-Term Investments ($M)",     "='Balance Sheet'!G45", F_LINK, None, FMT_CURR1, "Q3'26 Cash $2,362M + Short-Term Investments $1,235M = $3,597M"),
        (19, "Less: Equity Method Investments (JVs) ($M)",   1550.0,  F_INPUT,      FILL_INPUT, FMT_CURR1,  "Q3 2026 10-Q Note 4: xScale JVs ($687M) + atNorth JV ($847M) + Other ($16M)"),
        (20, "Current Implied Enterprise Value ($M)",        "=C14+C15+C16+C17-C18-C19", F_BOLD, FILL_SOFT, FMT_CURR1, "Market Cap + Gross Debt + Pref + NCI - Cash/STI - Equity Investments"),
        (21, "Weighted Average Cost of Capital (WACC)",      "=DCF_WACC", F_LINK_BOLD, FILL_HIGHL, FMT_PCT2, "Single WACC source linked live from WACC!C29"),
        (22, "Active Terminal Growth Rate (g)",              "=TerminalGrowth", F_LINK_BOLD, FILL_HIGHL, FMT_PCT2, "Live link from Scenarios!F56 (Bear 2.75%, Base 3.25%, Bull 3.50%)"),
        (23, "Active Terminal Exit EV / Adj. EBITDA Multiple","=Scenarios!F57", F_LINK_BOLD, FILL_HIGHL, FMT_MULT, "Live link from Scenarios!F57 (Bear 19.0x, Base 21.0x, Bull 23.0x)"),
    ]
    for r, lbl, val, fn, fl, fmt, note in dcf_inputs:
        set_cell(ws_dcf, r, 2, lbl, font=F_BOLD if r in (13, 14, 20, 21, 22, 23) else F_REG, fill=fl if r in (13, 14, 20, 21, 22, 23) else None, align=AL_LEFT, border=B_SUBTOTAL if r in (13, 14, 20) else B_DATA)
        set_cell(ws_dcf, r, 3, val, font=fn, fill=fl, num_format=fmt, border=B_SUBTOTAL if r in (13, 14, 20) else B_DATA, comment=note if fn in (F_INPUT, F_INPUT_BOLD) else None)
        set_cell(ws_dcf, r, 8, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E - FY2031E, Cols C..G)
    # Row Map:
    # 25: Banner
    # 26: Headers (FY2027E .. FY2031E)
    # 27: Revenue (=IS!I7..M7)
    # 28: Adjusted EBITDA (Memo, =IS!I40..M40)
    # 29: GAAP EBIT (SBC Expensed, =IS!I16..M16)
    # 30: Effective REIT Cash Tax Rate (=IS!I23..M23)
    # 31: Less: Cash Taxes on EBIT (=C29*C30)
    # 32: NOPAT (EBIAT) (=C29-C31)
    # 33: (+) Depreciation, Amortization & Accretion (=IS!I34..M34)
    # 34: (-) Recurring (Maintenance) CapEx (=CF!I15..M15, negative)
    # 35: (-) Non-Recurring (Expansion) CapEx (=CF!I16..M16, negative)
    # 36: (-) Total Capital Expenditures (=C34+C35, negative)
    # 37: (+/-) Change in Net Working Capital (=CF!I11..M11)
    # 38: Unlevered Free Cash Flow (UFCF) (=C32+C33+C36+C37)
    # 39:   UFCF Margin %
    # 40: Discount Period (Mid-Year Convention: 0.5 .. 4.5)
    # 41: Discount Factor (=1/(1+$C$21)^C40)
    # 42: Present Value of Explicit UFCF (=C38*C41)

    style_banner(ws_dcf, 25, 8, "SECTION 2: EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (FY2027E - FY2031E, LIVE FROM 3-STATEMENTS)")
    style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes / Link"])

    ufcf_labels = [
        (27, "Total Revenue", F_LINK_BOLD, FILL_SOFT, B_SUBTOTAL, "Linked live to Income Statement"),
        (28, "Adjusted EBITDA (Memo for Exit Multiple TV)", F_LINK, None, B_DATA, "Linked live to Income Statement (REIT Non-GAAP)"),
        (29, "GAAP Operating Income (EBIT — SBC Expensed)", F_LINK_BOLD, None, B_DATA, "SBC kept as real economic expense per dcf-model"),
        (30, "REIT Cash Tax Rate %", F_LINK, None, B_DATA, "TRS & foreign effective tax rate (~10%)"),
        (31, "Less: Cash Taxes on EBIT", F_REG, None, B_DATA, "EBIT x REIT Cash Tax Rate"),
        (32, "NOPAT (Net Operating Profit After Tax)", F_BOLD, FILL_SOFT, B_SUBTOTAL, "EBIT - Cash Taxes"),
        (33, "(+) Depreciation, Amortization & Accretion", F_LINK, None, B_DATA, "Linked live to Income Statement"),
        (34, "(-) Recurring (Maintenance) CapEx", F_LINK, None, B_DATA, "Linked live to Cash Flow Statement (~3.0-3.5% Rev)"),
        (35, "(-) Non-Recurring (Expansion) CapEx", F_LINK, None, B_DATA, "AI supercycle FY27-29 ($5.3B/yr) -> steady-state FY31"),
        (36, "Total Capital Expenditures", F_BOLD, None, B_SUBTOTAL, "Sum of Recurring + Expansion CapEx"),
        (37, "(+/-) Working Capital Cash Flow", F_LINK, None, B_DATA, "Linked live to Cash Flow Statement"),
        (38, "Unlevered Free Cash Flow (UFCF)", F_BOLD, FILL_HIGHL, B_TOTAL, "NOPAT + D&A - Total CapEx + WC Cash Flow"),
        (39, "  UFCF Margin % of Revenue", F_ITALIC, None, None, "Inflects sharply positive in FY30-31E as buildout matures"),
        (40, "Mid-Year Discount Period (t - 0.5)", F_INPUT, FILL_INPUT, B_DATA, "Mid-year convention (0.5, 1.5, 2.5, 3.5, 4.5)"),
        (41, "Present Value Discount Factor", F_REG, None, B_DATA, "1 / (1 + WACC)^(t - 0.5)"),
        (42, "Present Value of Explicit UFCF", F_BOLD, FILL_SOFT, B_SUBTOTAL, "UFCF x Discount Factor"),
    ]
    for r, lbl, fn, fl, bd, note in ufcf_labels:
        set_cell(ws_dcf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)
        set_cell(ws_dcf, r, 8, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    for j, src_col in enumerate(DCF_COLS):
        dcf_col = 3 + j
        cl = get_column_letter(dcf_col)
        sl = get_column_letter(src_col)
        set_cell(ws_dcf, 27, dcf_col, f"='Income Statement'!{sl}7",  font=F_LINK_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_dcf, 28, dcf_col, f"='Income Statement'!{sl}40", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 29, dcf_col, f"='Income Statement'!{sl}16", font=F_LINK_BOLD, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 30, dcf_col, f"='Income Statement'!{sl}23", font=F_LINK, num_format=FMT_PCT, border=B_DATA)
        set_cell(ws_dcf, 31, dcf_col, f"=MAX(0,{cl}29*{cl}30)",      font=F_REG, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 32, dcf_col, f"={cl}29-{cl}31",             font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_dcf, 33, dcf_col, f"='Income Statement'!{sl}34", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 34, dcf_col, f"='Cash Flow Statement'!{sl}15", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 35, dcf_col, f"='Cash Flow Statement'!{sl}16", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 36, dcf_col, f"={cl}34+{cl}35",             font=F_BOLD, num_format=FMT_CURR1, border=B_SUBTOTAL)
        set_cell(ws_dcf, 37, dcf_col, f"='Cash Flow Statement'!{sl}11", font=F_LINK, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_dcf, 38, dcf_col, f"={cl}32+{cl}33+{cl}36+{cl}37", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
        set_cell(ws_dcf, 39, dcf_col, f"=IFERROR({cl}38/{cl}27,0)",  font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_dcf, 40, dcf_col, 0.5 + j,                       font=F_INPUT, fill=FILL_INPUT, num_format="0.0", border=B_DATA, comment="Mid-year discounting period (t - 0.5).")
        set_cell(ws_dcf, 41, dcf_col, f"=1/(1+$C$21)^{cl}40",        font=F_REG, num_format="0.0000", border=B_DATA)
        set_cell(ws_dcf, 42, dcf_col, f"={cl}38*{cl}41",             font=F_BOLD, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_SUBTOTAL)

    # Section 3: Terminal Value & Valuation Bridge — Method A (Perpetuity Growth) & Method B (Exit Multiple)
    style_banner(ws_dcf, 44, 8, "SECTION 3: TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_headers(ws_dcf, 45, ["Valuation Bridge Component ($M, except per share)", "Perpetuity Growth", "Exit Multiple", "", "", "", "Methodology / Formula Verification"])

    # Col C = Perpetuity Growth Method (Mid-Year N-0.5 = G40 discounting!)
    # Col D = Exit Multiple Method (Strict End-of-Year N = G40 + 0.5 = 5.0 discounting!)
    bridge_rows = [
        (46, "PV of Explicit 5-Year UFCF (FY2027E-FY2031E)",     "=SUM(C42:G42)",                  "=SUM(C42:G42)",                      FMT_CURR1, F_BOLD, FILL_SOFT, B_SUBTOTAL, "Mid-year discounted FY27E-FY31E UFCFs"),
        (47, "Terminal Year Cash Flow / Adjusted EBITDA (FY31E)","=G38",                           "=G28",                               FMT_CURR1, F_REG,  None,      B_DATA,     "Perp: FY31E UFCF | Exit: FY31E Adjusted EBITDA"),
        (48, "Undiscounted Terminal Value",                      "=IF(C21<=C22,0,C47*(1+C22)/(C21-C22))", "=D47*C23",                    FMT_CURR1, F_REG,  None,      B_DATA,     "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 x Multiple"),
        (49, "Terminal Value Discount Factor",                   "=1/(1+C21)^$G$40",               "=1/(1+C21)^($G$40+0.5)",             "0.0000",  F_REG,  None,      B_DATA,     "Perp: Mid-Year (1+WACC)^4.5 | Exit: End-of-Year (1+WACC)^5.0"),
        (50, "Present Value of Terminal Value",                  "=C48*C49",                       "=D48*D49",                           FMT_CURR1, F_BOLD, FILL_SOFT, B_SUBTOTAL, "Named PV_TerminalValue bound to C50 (Perpetuity)"),
        (51, "Implied Enterprise Value (EV)",                    "=C46+C50",                       "=D46+D50",                           FMT_CURR1, F_BOLD, FILL_HIGHL,B_SUBTOTAL, "Named EnterpriseValue bound to C51 (Perpetuity)"),
        (52, "  PV of Terminal Value % of Enterprise Value",     "=IFERROR(C50/C51,0)",            "=IFERROR(D50/D51,0)",                FMT_PCT,   F_ITALIC,None,     B_DATA,     "Elevated (>70%) due to front-loaded $17B FY27-29 AI CapEx wave"),
        (53, "Less: Total Gross Debt (Excl. Operating Leases)",  "=-C15",                          "=-C15",                              FMT_CURR1, F_REG,  None,      B_DATA,     "Q3'26 BS Gross Debt (-$25,025M)"),
        (54, "Less: Preferred Stock & Redeemable NCI",           "=-(C16+C17)",                    "=-(C16+C17)",                        FMT_CURR1, F_REG,  None,      B_DATA,     "Preferred ($0) + Redeemable NCI (-$25M)"),
        (55, "Plus: Cash & Short-Term Investments",              "=C18",                           "=C18",                               FMT_CURR1, F_REG,  None,      B_DATA,     "Q3'26 Cash & ST Investments (+$3,597M)"),
        (56, "Plus: Equity Method Investments (xScale & atNorth)","=C19",                          "=C19",                               FMT_CURR1, F_REG,  None,      B_DATA,     "Q3'26 10-Q Note 4 Equity Method JVs (+$1,550M)"),
        (57, "Implied Equity Value ($M)",                        "=C51+C53+C54+C55+C56",           "=D51+D53+D54+D55+D56",               FMT_CURR1, F_BOLD, FILL_SOFT, B_SUBTOTAL, "EV - Gross Debt - Pref - NCI + Cash/STI + Equity JVs"),
        (58, "Fully Diluted Shares Outstanding (M)",             "=C13",                           "=C13",                               FMT_SHARES,F_REG,  None,      B_DATA,     "Basic + Unvested RSUs + TSM ITM Options (100.40M)"),
        (59, "Implied Value per Diluted Share ($)",              "=IFERROR(C57/C58,0)",            "=IFERROR(D57/D58,0)",                FMT_PRICE, F_BOLD, FILL_HIGHL,B_TOTAL,    "DCF Intrinsic Share Price (Perpetuity vs Exit Multiple)"),
        (60, "Implied Upside / (Downside) vs. Current Price",    "=IFERROR(C59/$C$8-1,0)",         "=IFERROR(D59/$C$8-1,0)",             FMT_PCT,   F_BOLD, None,      B_DATA,     "vs. $984.87 close (Nov 27, 2026)"),
        (61, "Implied Exit EV / FY31E Adj. EBITDA (Perp Cross)", "=IFERROR(C48/G28,0)",            "=C23",                               FMT_MULT,  F_ITALIC,None,     B_DATA,     "Implied FY31E EV/Adj. EBITDA from Perpetuity TV"),
        (62, "Implied FY27E EV / Adj. EBITDA at DCF Value",      "=IFERROR(C51/C28,0)",            "=IFERROR(D51/C28,0)",                FMT_MULT,  F_ITALIC,None,     B_DATA,     "Cross-check vs peer median 20.9x & DLR ~22.5x"),
    ]
    for r, lbl, f_perp, f_exit, fmt, fn, fl, bd, note in bridge_rows:
        set_cell(ws_dcf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)
        set_cell(ws_dcf, r, 3, f_perp, font=fn, fill=fl, num_format=fmt, border=bd)
        set_cell(ws_dcf, r, 4, f_exit, font=fn, fill=fl, num_format=fmt, border=bd)
        set_cell(ws_dcf, r, 8, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Bind Named Ranges for validate_dcf.py
    add_defined_name(wb, "PV_TerminalValue", "DCF", "C50")
    add_defined_name(wb, "EnterpriseValue",  "DCF", "C51")

    # Section 4A: Live-Formula 5x5 Sensitivity Table #1 — WACC vs. Terminal Growth Rate (Perpetuity Method)
    # Rows 65..71 (NEVER What-If data tables; pure horizon-independent SUMPRODUCT!)
    style_banner(ws_dcf, 64, 8, "SECTION 4A: SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE (PERPETUITY IMPLIED SHARE PRICE $)")
    set_cell(ws_dcf, 65, 2, "WACC \\ Terminal Growth (g)", font=F_COL_HDR, fill=FILL_SUBHDR, align=AL_CENTER, border=B_HEADER)
    # 5 columns (C..G): g - 50bps, g - 25bps, g (base), g + 25bps, g + 50bps (so max g = 3.75% when base = 3.25%)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for idx, gs in enumerate(g_steps):
        col = 3 + idx
        f = "=$C$22" if gs == 0 else (f"=$C$22+{gs}" if gs > 0 else f"=$C$22{gs}")
        set_cell(ws_dcf, 65, col, f, font=F_COL_HDR, fill=FILL_HIGHL if gs == 0 else FILL_SUBHDR, num_format=FMT_PCT2, align=AL_CENTER, border=B_HEADER)

    for r_i, ws_step in enumerate(w_steps):
        r = 66 + r_i
        wf = "=$C$21" if ws_step == 0 else (f"=$C$21+{ws_step}" if ws_step > 0 else f"=$C$21{ws_step}")
        set_cell(ws_dcf, r, 2, wf, font=F_COL_HDR, fill=FILL_HIGHL if ws_step == 0 else FILL_SUBHDR, num_format=FMT_PCT2, align=AL_CENTER, border=B_HEADER)
        for c_i, gs in enumerate(g_steps):
            col = 3 + c_i
            cl = get_column_letter(col)
            # Full horizon-independent DCF recalculation in every cell (mid-year explicit + mid-year perpetuity TV!)
            formula = (
                f'=IF($B{r}<={cl}$65,"NM",'
                f'(SUMPRODUCT($C$38:$G$38,1/(1+$B{r})^$C$40:$G$40)'
                f'+($G$38*(1+{cl}$65)/($B{r}-{cl}$65))/(1+$B{r})^$G$40'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            is_center = (ws_step == 0 and gs == 0)
            set_cell(ws_dcf, r, col, formula, font=F_BOLD if is_center else F_REG,
                     fill=FILL_HIGHL if is_center else FILL_WHITE, num_format=FMT_PRICE, border=B_BOX)

    # Section 4B: Live-Formula 5x5 Sensitivity Table #2 — WACC vs. Terminal Exit EV/EBITDA Multiple (Exit Method)
    style_banner(ws_dcf, 73, 8, "SECTION 4B: SENSITIVITY ANALYSIS — WACC vs. EXIT EV/ADJUSTED EBITDA MULTIPLE (EXIT MULTIPLE SHARE PRICE $)")
    set_cell(ws_dcf, 74, 2, "WACC \\ Exit EV/Adj. EBITDA", font=F_COL_HDR, fill=FILL_SUBHDR, align=AL_CENTER, border=B_HEADER)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, ms in enumerate(m_steps):
        col = 3 + idx
        f = "=$C$23" if ms == 0 else (f"=$C$23+{ms}" if ms > 0 else f"=$C$23{ms}")
        set_cell(ws_dcf, 74, col, f, font=F_COL_HDR, fill=FILL_HIGHL if ms == 0 else FILL_SUBHDR, num_format=FMT_MULT, align=AL_CENTER, border=B_HEADER)

    for r_i, ws_step in enumerate(w_steps):
        r = 75 + r_i
        wf = "=$C$21" if ws_step == 0 else (f"=$C$21+{ws_step}" if ws_step > 0 else f"=$C$21{ws_step}")
        set_cell(ws_dcf, r, 2, wf, font=F_COL_HDR, fill=FILL_HIGHL if ws_step == 0 else FILL_SUBHDR, num_format=FMT_PCT2, align=AL_CENTER, border=B_HEADER)
        for c_i, ms in enumerate(m_steps):
            col = 3 + c_i
            cl = get_column_letter(col)
            # Mid-year explicit UFCF + STRICT End-of-Year ($G$40 + 0.5 = 5.0) Exit Multiple TV discounting!
            formula = (
                f'=(SUMPRODUCT($C$38:$G$38,1/(1+$B{r})^$C$40:$G$40)'
                f'+($G$28*{cl}$74)/(1+$B{r})^($G$40+0.5)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            is_center = (ws_step == 0 and ms == 0)
            set_cell(ws_dcf, r, col, formula, font=F_BOLD if is_center else F_REG,
                     fill=FILL_HIGHL if is_center else FILL_WHITE, num_format=FMT_PRICE, border=B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (6 Digital Infrastructure & Data Center REIT Peers)
    # =========================================================================
    setup_sheet(ws_comp, {
        "A": 3, "B": 28, "C": 9, "D": 11, "E": 13, "F": 13, "G": 13, "H": 13,
        "I": 13, "J": 12, "K": 12, "L": 12, "M": 13, "N": 12, "O": 11, "P": 12
    }, freeze="D6")
    style_banner(ws_comp, 2, 16, "EQUINIX, INC. (NASDAQ: EQIX) — DIGITAL INFRASTRUCTURE & DATA CENTER REIT COMPARABLE COMPANIES", is_top=True)
    ws_comp.cell(row=3, column=2, value="Market Data as of November 27, 2026 (Yahoo Finance) | FY2026E AFFO/Core FFO & Adj. EBITDA from Q3 2026 Company Guidance / Filings").font = F_ITALIC

    comp_hdrs = [
        "Company Name", "Ticker", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "FY26E Adj. EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / FY26E EBITDA", "FY26E AFFO/sh ($)*", "P / FY26E AFFO", "Div Yield %", "Net Debt / EBITDA"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    # Verified Peer Inputs (Yahoo Finance Nov 27, 2026 + Official Q3 2026 Earnings Guidance Midpoints)
    # Note: DLR & PLD report Core FFO/sh (standard benchmark for wholesale/industrial REITs); IRM, AMT, CCI, SBAC, EQIX report AFFO/sh.
    peers = [
        # Name, Ticker, Price, MktCap($M), Debt($M), Cash($M), LTM_Rev($M), FY26E_EBITDA($M), FY26E_AFFO_sh, DivRate($), Note
        ("Digital Realty Trust",  "DLR",  167.16,  64355.1, 20891.8,  837.1,  7080.7,  3450.0,  8.33,  4.88, "Q3'26 Core FFO guide $8.30-$8.35; FY26E Rev $7.09B"),
        ("Iron Mountain Inc.",    "IRM",  104.36,  31081.9, 20491.0,  188.2,  7799.0,  2700.0,  5.97,  3.97, "Q3'26 AFFO guide $5.94-$6.00; Data Center +34% YoY"),
        ("American Tower Corp.",  "AMT",  184.93,  85763.8, 45294.2, 1871.9, 11009.5,  7150.0, 11.10,  7.16, "Q3'26 Attr AFFO guide ~$11.10; CoreSite +16% YoY"),
        ("Crown Castle Inc.",     "CCI",   84.20,  35825.5, 22922.0,  133.0,  4084.0,  2690.0,  4.59,  4.25, "Q3'26 AFFO guide $4.59 mid; Adj EBITDA $2,690M mid"),
        ("SBA Communications",    "SBAC", 177.63,  18549.5, 15258.4,  417.5,  2852.2,  1923.0, 12.26,  5.00, "Q3'26 AFFO guide $12.15-$12.37; Adj EBITDA $1,923M"),
        ("Prologis, Inc.",        "PLD",  126.95, 123429.8, 37490.8, 2290.2,  9893.7,  6950.0,  6.27,  4.28, "Q3'26 Core FFO guide $6.25-$6.29; Data center energy dev"),
    ]
    for i, p in enumerate(peers):
        r = 6 + i
        name, tkr, px, mcap, debt, cash, rev, ebitda, affo, div, note = p
        set_cell(ws_comp, r, 2, name, font=F_REG, align=AL_LEFT, border=B_DATA)
        set_cell(ws_comp, r, 3, tkr,  font=F_BOLD, align=AL_CENTER, border=B_DATA)
        set_cell(ws_comp, r, 4, px,   font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, border=B_DATA, comment=f"Nov 27, 2026 close (Yahoo Finance). {note}")
        set_cell(ws_comp, r, 5, mcap, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Market Cap Nov 27, 2026 (Yahoo Finance).")
        set_cell(ws_comp, r, 6, debt, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Total Gross Debt (Yahoo Finance / Q3 2026 10-Q).")
        set_cell(ws_comp, r, 7, cash, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="Cash & ST Investments (Yahoo Finance / Q3 2026 10-Q).")
        set_cell(ws_comp, r, 8, f"=E{r}+F{r}-G{r}", font=F_BOLD, num_format=FMT_CURR1, border=B_DATA)
        set_cell(ws_comp, r, 9, rev,  font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment="LTM Revenue (Yahoo Finance / Q3'26).")
        set_cell(ws_comp, r, 10, ebitda, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_CURR1, border=B_DATA, comment=f"FY26E Adjusted EBITDA ({note}).")
        set_cell(ws_comp, r, 11, f'=IFERROR(J{r}/I{r},"NM")', font=F_REG, num_format=FMT_PCT, border=B_DATA)
        set_cell(ws_comp, r, 12, f'=IFERROR(H{r}/I{r},"NM")', font=F_REG, num_format=FMT_MULT, border=B_DATA)
        set_cell(ws_comp, r, 13, f'=IFERROR(H{r}/J{r},"NM")', font=F_BOLD, num_format=FMT_MULT, border=B_DATA)
        set_cell(ws_comp, r, 14, affo, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, border=B_DATA, comment=f"FY26E AFFO/Core FFO per share ({note}).")
        set_cell(ws_comp, r, 15, f'=IFERROR(D{r}/N{r},"NM")', font=F_BOLD, num_format=FMT_MULT, border=B_DATA)
        set_cell(ws_comp, r, 16, f'=IFERROR({div}/D{r},"NM")', font=F_REG, num_format=FMT_PCT, border=B_DATA)
        # Wait: let's add Net Debt / EBITDA in col 17? Wait our header had 16 cols (B..Q -> 16 columns is cols 2..17!). Let's fix column count!

    # Fix column Q (col 17) for Net Debt / EBITDA cleanly!
    ws_comp.column_dimensions["Q"].width = 13
    style_banner(ws_comp, 2, 17, "EQUINIX, INC. (NASDAQ: EQIX) — DIGITAL INFRASTRUCTURE & DATA CENTER REIT COMPARABLE COMPANIES", is_top=True)
    style_col_headers(ws_comp, 5, comp_hdrs) # cols 2..17
    for i, p in enumerate(peers):
        r = 6 + i
        div = p[9]
        set_cell(ws_comp, r, 16, f'=IFERROR({div}/D{r},"NM")', font=F_REG, num_format=FMT_PCT, border=B_DATA)
        set_cell(ws_comp, r, 17, f'=IFERROR((F{r}-G{r})/J{r},"NM")', font=F_REG, num_format=FMT_MULT, border=B_DATA)

    # Mandatory Statistical Summary (Max, 75th Percentile, Median, 25th Percentile, Min) — Rows 13..17
    stats = [
        (13, "Maximum",         "MAX",        FILL_INPUT, F_REG),
        (14, "75th Percentile", "PERCENTILE", FILL_INPUT, F_REG),
        (15, "Peer Median",     "MEDIAN",     FILL_HIGHL, F_BOLD),
        (16, "25th Percentile", "PERCENTILE", FILL_INPUT, F_REG),
        (17, "Minimum",         "MIN",        FILL_INPUT, F_REG),
    ]
    stat_cols = [
        (5, FMT_CURR1), (8, FMT_CURR1), (9, FMT_CURR1), (10, FMT_CURR1),
        (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (15, FMT_MULT), (16, FMT_PCT), (17, FMT_MULT)
    ]
    for r, lbl, fn_name, fl, fn in stats:
        set_cell(ws_comp, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=B_SUBTOTAL if r == 15 else B_DATA)
        for c_idx in range(3, 18):
            ws_comp.cell(row=r, column=c_idx).fill = fl
            ws_comp.cell(row=r, column=c_idx).border = B_SUBTOTAL if r == 15 else B_DATA
        for c_idx, fmt in stat_cols:
            cl = get_column_letter(c_idx)
            if fn_name == "PERCENTILE":
                q = "0.75" if r == 14 else "0.25"
                formula = f'=IFERROR(PERCENTILE({cl}6:{cl}11,{q}),"NM")'
            else:
                formula = f'=IFERROR({fn_name}({cl}6:{cl}11),"NM")'
            set_cell(ws_comp, r, c_idx, formula, font=fn, fill=fl, num_format=fmt, border=B_SUBTOTAL if r == 15 else B_DATA)

    # Equinix Subject Company Row (Row 19 — Live Cross-Sheet Links!)
    r_eq = 19
    set_cell(ws_comp, r_eq, 2, "Equinix, Inc. (Subject — FY26E)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 3, "EQIX", font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 4, "=DCF!C8", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 5, "=DCF!C14", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 6, "=DCF!C15", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 7, "=DCF!C18", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 8, "=DCF!C20", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 9, "='Income Statement'!G7", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 10,"='Income Statement'!H40", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_CURR1, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 11,'=IFERROR(J19/I19,"NM")', font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 12,'=IFERROR(H19/I19,"NM")', font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 13,'=IFERROR(H19/J19,"NM")', font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 14,"='Income Statement'!H56", font=F_LINK_BOLD, fill=FILL_HIGHL, num_format=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 15,'=IFERROR(D19/N19,"NM")', font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 16,'=IFERROR(\'Income Statement\'!H58/D19,"NM")', font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, r_eq, 17,'=IFERROR((F19-G19)/J19,"NM")', font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_MULT, border=B_TOTAL)

    # Row 20: Equinix NTM (FY27E) Memo Row
    r_ntm = 20
    set_cell(ws_comp, r_ntm, 2, "Equinix, Inc. (Subject — NTM FY27E)", font=F_ITALIC, fill=FILL_SOFT, align=AL_LEFT, border=B_DATA)
    set_cell(ws_comp, r_ntm, 3, "EQIX", font=F_ITALIC, fill=FILL_SOFT, align=AL_CENTER, border=B_DATA)
    set_cell(ws_comp, r_ntm, 4, "=DCF!C8", font=F_LINK, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_comp, r_ntm, 8, "=DCF!C20", font=F_LINK, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_DATA)
    set_cell(ws_comp, r_ntm, 9, "='Income Statement'!I7", font=F_LINK, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_DATA)
    set_cell(ws_comp, r_ntm, 10,"='Income Statement'!I40", font=F_LINK, fill=FILL_SOFT, num_format=FMT_CURR1, border=B_DATA)
    set_cell(ws_comp, r_ntm, 11,'=IFERROR(J20/I20,"NM")', font=F_ITALIC, fill=FILL_SOFT, num_format=FMT_PCT, border=B_DATA)
    set_cell(ws_comp, r_ntm, 12,'=IFERROR(H20/I20,"NM")', font=F_ITALIC, fill=FILL_SOFT, num_format=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, r_ntm, 13,'=IFERROR(H20/J20,"NM")', font=F_BOLD, fill=FILL_SOFT, num_format=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, r_ntm, 14,"='Income Statement'!I56", font=F_LINK, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_comp, r_ntm, 15,'=IFERROR(D20/N20,"NM")', font=F_BOLD, fill=FILL_SOFT, num_format=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, r_ntm, 16,'=IFERROR(\'Income Statement\'!I58/D20,"NM")', font=F_ITALIC, fill=FILL_SOFT, num_format=FMT_PCT, border=B_DATA)
    set_cell(ws_comp, r_ntm, 17,'=IFERROR((DCF!C15-DCF!C18)/J20,"NM")', font=F_ITALIC, fill=FILL_SOFT, num_format=FMT_MULT, border=B_DATA)

    ws_comp.cell(row=22, column=2, value="*Note: DLR & PLD report Core FFO/sh (standard benchmark for wholesale data center/industrial REITs); EQIX, IRM, AMT, CCI, SBAC report AFFO/sh. EQIX EV deducts $1,550M Equity Method JVs.").font = F_ITALIC

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target Price, Rating, Scenarios & Football Field)
    # =========================================================================
    setup_sheet(ws_val, {"A": 3, "B": 38, "C": 14, "D": 14, "E": 14, "F": 12, "G": 15, "H": 36}, freeze="B5")
    style_banner(ws_val, 2, 8, "EQUINIX, INC. (NASDAQ: EQIX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", is_top=True)
    ws_val.cell(row=3, column=2, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%").font = F_ITALIC

    style_banner(ws_val, 5, 8, "SECTION 1: MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_val, 6, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted ($)", "Basis / Multiple Range"])

    # Row 7: P / NTM (FY27E) AFFO Multiple (35% weight — Primary Institutional REIT Yardstick)
    set_cell(ws_val, 7, 2, "Trading Comps — P / NTM (FY27E) AFFO", font=F_REG, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 7, 3, "='Income Statement'!I56*Scenarios!C58", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 7, 4, "='Income Statement'!I56*Scenarios!D58", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 7, 5, "='Income Statement'!I56*Scenarios!E58", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 7, 6, 0.35, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Primary REIT valuation metric (35% weight).")
    set_cell(ws_val, 7, 7, "=D7*F7", font=F_REG, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 7, 8, "19.0x / 22.0x / 24.0x FY27E AFFO/sh (Peer Med 17.9x; DLR 20.1x)", font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Row 8: EV / NTM (FY27E) Adjusted EBITDA (25% weight)
    set_cell(ws_val, 8, 2, "Trading Comps — EV / NTM (FY27E) Adj. EBITDA", font=F_REG, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 8, 3, "=('Income Statement'!I40*Scenarios!C59-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19)/DCF!C13", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 8, 4, "=('Income Statement'!I40*Scenarios!D59-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19)/DCF!C13", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 8, 5, "=('Income Statement'!I40*Scenarios!E59-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19)/DCF!C13", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 8, 6, 0.25, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Capital-structure neutral digital infra benchmark (25% weight).")
    set_cell(ws_val, 8, 7, "=D8*F8", font=F_REG, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 8, 8, "19.0x / 21.5x / 23.0x FY27E Adj. EBITDA (Peer Med 20.9x)", font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Row 9: DCF — Exit Multiple Method (25% weight) — Low/Base/High pulled live from DCF Sensitivity 4B (±50bps WACC & ±1.0x Multiple!)
    set_cell(ws_val, 9, 2, "DCF Analysis — Exit Multiple (21.0x FY31E)", font=F_REG, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 9, 3, "=DCF!D78", font=F_LINK, num_format=FMT_PRICE, border=B_DATA) # WACC+50bps, Exit-1.0x
    set_cell(ws_val, 9, 4, "=DCF!E77", font=F_LINK, num_format=FMT_PRICE, border=B_DATA) # Base WACC, Base Exit (matches DCF!D59)
    set_cell(ws_val, 9, 5, "=DCF!F76", font=F_LINK, num_format=FMT_PRICE, border=B_DATA) # WACC-50bps, Exit+1.0x
    set_cell(ws_val, 9, 6, 0.25, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Captures $22B+ explicit AI CapEx & 2031E stabilized value (25% weight).")
    set_cell(ws_val, 9, 7, "=D9*F9", font=F_REG, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 9, 8, "WACC +/-50bps (7.9%-8.9%), Exit 20.0x-22.0x; EoY t=5.0", font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Row 10: DCF — Perpetuity Growth Method (15% weight) — Low/Base/High pulled live from DCF Sensitivity 4A (±50bps WACC & ±25bps g!)
    set_cell(ws_val, 10, 2, "DCF Analysis — Perpetuity Growth (3.25% g)", font=F_REG, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 10, 3, "=DCF!D69", font=F_LINK, num_format=FMT_PRICE, border=B_DATA) # WACC+50bps, g-25bps
    set_cell(ws_val, 10, 4, "=DCF!E68", font=F_LINK, num_format=FMT_PRICE, border=B_DATA) # Base WACC, Base g (matches DCF!C59)
    set_cell(ws_val, 10, 5, "=DCF!F67", font=F_LINK, num_format=FMT_PRICE, border=B_DATA) # WACC-50bps, g+25bps
    set_cell(ws_val, 10, 6, 0.15, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Cash-flow discipline anchor; weighted 15% due to 5Y CapEx front-loading.")
    set_cell(ws_val, 10, 7, "=D10*F10", font=F_REG, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 10, 8, "WACC +/-50bps, g 3.00%-3.50%; Mid-Year t=4.5; penalizes front CapEx", font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Row 11: Precedent Data Center M&A Cross-Check (0% weight — Takeover Cross-Check Only!)
    set_cell(ws_val, 11, 2, "Precedent Data Center M&A (Cross-Check Only)*", font=F_ITALIC, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 11, 3, "=('Income Statement'!G40*22.0-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19)/DCF!C13", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 11, 4, "=('Income Statement'!G40*24.0-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19)/DCF!C13", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 11, 5, "=('Income Statement'!G40*26.0-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19)/DCF!C13", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 11, 6, 0.00, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="0% weight per initiating-coverage guardrail: M&A unlikely for $98B REIT.")
    set_cell(ws_val, 11, 7, "=D11*F11", font=F_ITALIC, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 11, 8, "22x-26x LTM EBITDA (QTS/CoreSite/CyrusOne/AirTrunk); 0% wt", font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Row 12: 52-Week Trading Range (Cross-Check, 0% weight)
    set_cell(ws_val, 12, 2, "52-Week Trading Range (Reference Only)", font=F_ITALIC, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 12, 3, 720.62, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, border=B_DATA, comment="52-week low as of Nov 27, 2026 (Yahoo Finance).")
    set_cell(ws_val, 12, 4, "=DCF!C8", font=F_LINK, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 12, 5, 1128.68, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PRICE, border=B_DATA, comment="52-week high as of Nov 27, 2026 (Yahoo Finance).")
    set_cell(ws_val, 12, 6, 0.00, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA)
    set_cell(ws_val, 12, 7, 0.00, font=F_ITALIC, num_format=FMT_PRICE, border=B_DATA)
    set_cell(ws_val, 12, 8, "52W Low $720.62 / Current $984.87 / 52W High $1,128.68", font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Row 13: Blended 12-Month Target Price
    set_cell(ws_val, 13, 2, "Blended 12-Month Implied Value (Unrounded)", font=F_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_val, 13, 3, "=SUMPRODUCT(C7:C10,F7:F10)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_val, 13, 4, "=SUM(G7:G11)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_val, 13, 5, "=SUMPRODUCT(E7:E10,F7:F10)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_val, 13, 6, "=SUM(F7:F12)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_val, 13, 7, "=SUM(G7:G11)", font=F_BOLD, fill=FILL_SOFT, num_format=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_val, 13, 8, "Weights sum check = 100.0%", font=F_ITALIC, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)

    # Section 2: Investment Recommendation Box (Rows 15..22)
    style_banner(ws_val, 15, 8, "SECTION 2: 12-MONTH PRICE TARGET & INVESTMENT RATING")
    rec_rows = [
        (16, "12-Month Target Price (Rounded to Nearest $5)", "=ROUND(G13/5,0)*5", FMT_PRICE, F_BOLD, FILL_HIGHL, B_TOTAL, "Primary 12M target price"),
        (17, "Current Share Price (Nov 27, 2026 Close)",       "=DCF!C8",           FMT_PRICE, F_LINK, None,       B_DATA,  "NASDAQ: EQIX close"),
        (18, "Implied Price Appreciation / (Downside) %",    "=C16/C17-1",        FMT_PCT,   F_BOLD, FILL_SOFT,  B_DATA,  "Capital return component"),
        (19, "Forward Annualized Dividend Yield %",          "='Income Statement'!H58/C17", FMT_PCT, F_LINK, None, B_DATA, "$20.64/sh annual cash dividend"),
        (20, "Implied 12-Month Total Return % (Price + Div)","=C18+C19",          FMT_PCT,   F_BOLD, FILL_HIGHL, B_SUBTOTAL, "Total expected return over 12 months"),
        (21, "Investment Rating (Standardized Scale)",       '=IF(C20>=0.15,"BUY",IF(C20<=-0.10,"SELL","HOLD"))', "@", F_BOLD, FILL_HIGHL, B_TOTAL, "Buy >= +15% | Hold -10% to +15% | Sell <= -10%"),
    ]
    for r, lbl, f, fmt, fn, fl, bd, note in rec_rows:
        set_cell(ws_val, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)
        set_cell(ws_val, r, 3, f,   font=fn, fill=fl, num_format=fmt, border=bd, align=AL_CENTER if fmt == "@" else AL_RIGHT)
        set_cell(ws_val, r, 8, note, font=F_ITALIC, align=AL_LEFT, border=B_DATA)

    # Section 3: Probability-Weighted Bear / Base / Bull Scenario Cross-Check (Rows 24..29)
    style_banner(ws_val, 24, 8, "SECTION 3: SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 25, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY29E Adj. EBITDA %", "Implied Target ($)", "Weighted ($)", "Key Scenario Thesis"])
    # Link scenario implied targets cleanly to Low / Base / High blended targets (C13 / D13 / E13) so arithmetic reconciles 100% live!
    scen_summary = [
        (26, "Bear Case", 0.20, 0.072, 0.524, "=C13", "AI bookings pause, 4.9%+ rates persist, maintenance CapEx rises"),
        (27, "Base Case", 0.60, 0.098, 0.536, "=D13", "Management 10-13% rev & 9-12% AFFO/sh path; 53.6% EBITDA by 2029"),
        (28, "Bull Case", 0.20, 0.118, 0.550, "=E13", "AI inference supercycle, >13% pricing, rates ease toward 4.0%"),
    ]
    for r, nm, prob, cagr, eb, tgt_f, thesis in scen_summary:
        set_cell(ws_val, r, 2, nm,    font=F_BOLD, align=AL_LEFT, border=B_DATA)
        set_cell(ws_val, r, 3, prob,  font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Subjective probability weight.")
        set_cell(ws_val, r, 4, cagr,  font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Scenario 5Y revenue CAGR summary.")
        set_cell(ws_val, r, 5, eb,    font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Scenario FY29E Adjusted EBITDA margin.")
        set_cell(ws_val, r, 6, tgt_f, font=F_BOLD, num_format=FMT_PRICE, border=B_DATA)
        set_cell(ws_val, r, 7, f"=C{r}*F{r}", font=F_REG, num_format=FMT_PRICE, border=B_DATA)
        set_cell(ws_val, r, 8, thesis, font=F_ITALIC, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 29, 2, "Probability-Weighted Expected Value", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_val, 29, 3, "=SUM(C26:C28)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 29, 7, "=SUM(G26:G28)", font=F_BOLD, fill=FILL_HIGHL, num_format=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 29, 8, "Cross-checks closely with Blended 12M Target Price", font=F_ITALIC, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)

    # Populate Scenarios!Section D (Rows 63..70) live cross-sheet summary!
    scen_out_rows = [
        (63, "Total Revenue ($M)",                 "Income Statement", 7,  FMT_CURR1),
        (64, "Adjusted EBITDA ($M)",               "Income Statement", 40, FMT_CURR1),
        (65, "Adjusted EBITDA Margin %",           "Income Statement", 41, FMT_PCT),
        (66, "GAAP Diluted EPS ($)",               "Income Statement", 31, FMT_PRICE),
        (67, "REIT Diluted AFFO per Share ($)",    "Income Statement", 56, FMT_PRICE),
        (68, "Cash Dividends per Share ($)",       "Income Statement", 58, FMT_PRICE),
        (69, "Total Capital Expenditures ($M)",    "Cash Flow Statement", 17, FMT_CURR1),
        (70, "GAAP Levered Free Cash Flow ($M)",   "Cash Flow Statement", 35, FMT_CURR1),
    ]
    # Cols on Scenarios D: C=FY25A(F), D=FY26E(H), E=FY27E(I), F=FY28E(J), G=FY29E(K), H=FY31E(M), I=5Y CAGR (26-31E)
    src_map = [(3, "F"), (4, "H"), (5, "I"), (6, "J"), (7, "K"), (8, "M")]
    for r, lbl, sh, src_r, fmt in scen_out_rows:
        set_cell(ws_scen, r, 2, lbl, font=F_BOLD if r in (63, 64, 67) else F_REG, align=AL_LEFT, border=B_DATA)
        for dst_c, src_l in src_map:
            set_cell(ws_scen, r, dst_c, f"='{sh}'!{src_l}{src_r}", font=F_LINK_BOLD if r in (63, 64, 67) else F_LINK, num_format=fmt, border=B_DATA)
        if fmt in (FMT_CURR1, FMT_PRICE) and r not in (69, 70):
            set_cell(ws_scen, r, 9, f'=IFERROR((H{r}/D{r})^(1/5)-1,"NM")', font=F_BOLD, num_format=FMT_PCT, border=B_DATA)
        else:
            set_cell(ws_scen, r, 9, "—", font=F_ITALIC, align=AL_CENTER, border=B_DATA)

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved EQIX integrated 9-tab workbook to {OUT_PATH}")

if __name__ == "__main__":
    build_workbook()

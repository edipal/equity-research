#!/usr/bin/env python3
"""
Dino Polska S.A. (WSE: DNP.WA) — Institutional 9-Tab Integrated Financial Model & Valuation Workbook
Currency: PLN (PLN Millions, except per-share data in PLN, store counts, area in '000 sqm, and ratios)
Basis: EU-IFRS Consolidated Financial Statements (FY2022A–FY2025A audited; Q3/9M 2026A unaudited)
Valuation Date: 2026-11-27 close | Report Date: 2026-11-30
All historical per-share metrics restated on post-split 980.40M shares (10-for-1 split effective 2025-07-31).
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
OUT_PATH = REPO_ROOT / "research/companies/DNP.WA/models/DNP.WA_Financial_Model_2026-11-30.xlsx"
MKT_PATH = REPO_ROOT / "research/companies/DNP.WA/data/market_data_2026-11-30.json"

# ---------------------------------------------------------------------------
# Institutional Styling Palette (Calibri, Blue/Grey Only per financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
FONT_BANNER = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="555555")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_PLN = "\"PLN \"#,##0.00;(\"PLN \"#,##0.00);\"-\""
FMT_PLN_INT = "\"PLN \"#,##0;(\"PLN \"#,##0);\"-\""


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Model")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = FONT_NOTE
        s.fill = FILL_SUBHDR
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18
        for col in range(2, max_col + 1):
            ws.cell(row=row + 1, column=col).fill = FILL_SUBHDR


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, text in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=text)
        c.font = FONT_COLHDR
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_L if idx == 1 else ALIGN_C
        c.border = BORDER_SUBTOTAL


def put_input(ws, row: int, col: int, val, num_fmt: str = FMT_NUM, comment: str | None = None, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_INPUT
    c.number_format = num_fmt
    c.alignment = ALIGN_R
    c.border = BORDER_DATA
    if comment:
        add_comment(c, comment)
    return c


def put_formula(
    ws,
    row: int,
    col: int,
    formula: str,
    num_fmt: str = FMT_NUM,
    *,
    link: bool = False,
    bold: bool = False,
    italic: bool = False,
    total_fill: bool = False,
    border: Border = BORDER_DATA,
):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if total_fill:
        c.fill = FILL_TOTAL
    else:
        c.fill = FILL_WHITE
    c.number_format = num_fmt
    c.alignment = ALIGN_R
    c.border = border
    return c


def put_label(ws, row: int, label: str, *, bold: bool = False, italic: bool = False, total_fill: bool = False, indent: int = 0, border: Border = BORDER_DATA):
    c = ws.cell(row=row, column=1, value=label)
    if italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.fill = FILL_TOTAL if total_fill else FILL_WHITE
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    c.border = border
    return c


def bind_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    sheet_ref = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    dn = DefinedName(name=name, attr_text=f"{sheet_ref}!${col_part}${row_part}")
    wb.defined_names[name] = dn


# ---------------------------------------------------------------------------
# Primary Verified IFRS Historical Data (in PLN Millions, from grupadino.pl PDFs)
# Columns on statement sheets:
#   B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 2026A (or Q3 2026A for BS),
#   G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
# ---------------------------------------------------------------------------
PERIOD_HEADERS_FLOW = [
    "Line Item (PLN M, except per-share & KPIs)",
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
PERIOD_HEADERS_BS = [
    "Line Item (PLN M, except KPIs)",
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]

# Source citations
SRC_23 = "Source: Dino Polska FY2023 Consolidated Financial Statements (EU-IFRS, March 2024) & FY2023 Activity Report."
SRC_24 = "Source: Dino Polska FY2024 Consolidated Financial Statements (EU-IFRS, April 2025)."
SRC_25 = "Source: Dino Polska FY2025 Consolidated Financial Statements (EU-IFRS, 2026-03-26) & FY2025 Activity Report."
SRC_Q3 = "Source: Dino Polska Q3/9M 2026 Quarterly Report (EU-IFRS, 2026-11-05); LTM = FY2025A + 9M2026A - 9M2025A."
SRC_ASSUMP = "[ASSUMPTION] Forward analyst projection calibrated to Q3 2026 actuals, Polish food CPI, and Polish grocery TAM."

# Exact Audited/Reported Historicals (PLN Millions = PLN '000s / 1000)
# LTM Q3 2026 = FY2025A + 9M 2026A - 9M 2025A
# Verify LTM numbers from Q3 2026 Report (pages 6, 13, 16) + FY2025 CFS (pages 4, 7):
#   Rev:     33634.155 + 27679.127 - 24738.104 = 36575.178
#   COGS:    25723.078 + 21052.515 - 18860.158 = 27915.435
#   GP:      7911.077  + 6626.612  - 5877.946  = 8659.743
#   OthOpIn: 29.231    + 23.055    - 21.561    = 30.725
#   S&M:     5576.262  + 4838.066  - 4135.527  = 6278.801
#   G&A:     302.944   + 248.692   - 186.146   = 365.490
#   OthOpEx: 19.820    + 12.550    - 13.879    = 18.491
#   EBIT:    2041.282  + 1550.359  - 1563.955  = 2027.686
#   D&A:     505.031   + 465.154   - 368.852   = 601.333
#   EBITDA:  2546.313  + 2015.513  - 1932.807  = 2629.019
#   FinInc:  8.316     + 4.155     - 6.300     = 6.171
#   FinExp:  122.945   + 80.071    - 97.606    = 105.410
#   EBT:     1926.653  + 1474.443  - 1472.649  = 1928.447
#   Tax:     367.856   + 275.010   - 281.602   = 361.264
#   NI Grp:  1558.797  + 1199.433  - 1191.047  = 1567.183
#   NI Par:  1558.360  + 1199.009  - 1190.637  = 1566.732
#   NCI:     0.437     + 0.424     - 0.410     = 0.451
#   CFO:     2697.445  + 1707.005  - 1607.340  = 2797.110
#   CapEx:   2087.043  + 1848.182  - 1575.877  = 2359.348 (cash purchases of PPE & intangibles)
#   CFI:    -2075.054  - 1842.205  + 1568.460  = -2348.799
#   CFF:    -558.599   - 43.376    + 354.985   = -246.990

HIST_IS = {
    "rev":      [19801.622, 25666.255, 29273.792, 33634.155, 36575.178],
    "cogs":     [15038.630, 19741.459, 22463.233, 25723.078, 27915.435],
    "sm":       [3080.061,  3878.421,  4678.717,  5576.262,  6278.801],
    "ga":       [143.217,   173.736,   233.653,   302.944,   365.490],
    "oth_op":   [-1.895,    3.216,     10.141,    9.411,     12.234],  # OthOpInc - OthOpExp
    "da":       [300.129,   356.828,   409.179,   505.031,   601.333],
    "fin_inc":  [5.092,     10.442,    6.657,     8.316,     6.171],
    "fin_exp":  [141.293,   147.316,   121.424,   122.945,   105.410],
    "tax":      [269.531,   333.654,   287.834,   367.856,   361.264],
    "nci":      [0.000,     0.000,     0.749,     0.437,     0.451],
    "shares":   [980.400,   980.400,   980.400,   980.400,   980.400],  # Post-split 1:10 (Jul 31, 2025)
    "emp_cost": [2132.245,  2784.726,  3575.542,  4333.569,  4876.988], # FY25 4333.569 + 9M26 3735.518 - 9M25 3192.099
    "ret_tax":  [260.000,   345.000,   387.300,   445.400,   485.000],  # Retail sales tax (FY24-25 exact from AR; FY22-23/LTM est from Taxes & Fees)
}

# Historical Store & Product Mix KPIs (exact from Activity Reports & Q3 2026 Report)
HIST_STORES_BEG = [1815, 2156, 2406, 2688, 2933]  # 2933 as of 30 Sep 2025 for LTM Q3 26
HIST_STORES_ADD = [344,  250,  283,  345,  350]   # LTM net additions (3283 - 2933 = 350)
HIST_STORES_END = [2156, 2406, 2688, 3033, 3283]  # Note: minor 1-3 closures/relocations historically (2022: 1815+344-3=2156; 2024: 2406+283-1=2688)
HIST_AREA_KSQM  = [847.817, 947.919, 1061.214, 1200.340, 1301.625]
HIST_LFL        = [0.285, 0.172, 0.053, 0.044, 0.014]  # 9M 2026 LfL = 1.4%
HIST_FRESH_PCT  = [0.390, 0.400, 0.400, 0.410, 0.406]
HIST_OTHER_PCT  = [0.490, 0.480, 0.480, 0.470, 0.479]
HIST_NONFD_PCT  = [0.120, 0.120, 0.120, 0.120, 0.115]
HIST_CORE_REV   = [19801.622, 25666.255, 29084.011, 33369.499, 36247.546]  # Core retail segment; FY24-25 & 9M26 from Note 10 / Note 5.3
HIST_OTHER_SEG  = [0.000,     0.000,     189.781,   264.656,   327.632]    # eZebra.pl (acquired Apr 2024) & other
HIST_PV_STORES  = [1710, 2140, 2475, 2856, 3189]
HIST_PV_MW      = [63.4, 83.0, 98.5, 117.0, 131.4]
HIST_EMPLOYEES  = [37350, 41883, 49887, 55856, 59597]
HIST_DCS        = [7, 8, 10, 12, 12]

# Historical Balance Sheet (PLN Millions, exact from FY2023/FY2024/FY2025 CFS & Q3 2026 Report)
# Note: FY2022A restated per FY2024 CFS 01.01.2023 column!
HIST_BS = {
    "ppe":         [6070.032, 6874.672, 8230.915, 9774.681, 11138.931],
    "rou":         [105.116,  93.499,   141.350,  217.006,  231.357],
    "intang":      [94.737,   115.056,  169.964,  176.185,  182.467],
    "dta":         [26.468,   41.323,   74.149,   31.376,   22.049],
    "inv":         [1978.778, 2638.859, 3081.444, 3548.100, 3260.205],
    "ar":          [274.872,  330.389,  376.480,  372.038,  406.388],
    "oth_ca":      [70.338,   65.528,   90.470,   97.080,   158.294],  # Income tax rec + Other non-fin + Other fin
    "cash":        [382.718,  218.389,  891.022,  954.814,  776.238],
    # Liabilities
    "lt_debt":     [1060.862, 839.629,  442.219,  312.861,  420.789],  # Bank loans LT + Bonds LT (ex leases)
    "lt_lease":    [34.673,   35.612,   60.818,   87.851,   105.065],
    "oth_ncl":     [13.614,   17.870,   67.474,   34.260,   84.524],   # Put NCI + LT emp ben + Oth + DTL
    "ap":          [2651.049, 3095.968, 4362.006, 5194.539, 4811.338], # Trade & other payables (incl. reverse factoring)
    "st_debt":     [671.104,  283.372,  565.879,  331.808,  278.505],  # Bank loans ST + Bonds ST
    "st_lease":    [17.893,   14.565,   17.900,   22.812,   16.131],
    "oth_cl":      [350.081,  485.388,  437.064,  516.036,  589.069],  # ST emp ben + Tax liab + Def inc
    # Equity
    "share_cap":   [9.804,    9.804,    9.804,    9.804,    9.804],
    "re_supp":     [4186.479, 5588.007, 7090.783, 8647.669, 9846.678], # Supplementary capital + Retained earnings
    "oth_eq":      [7.500,    7.500,    -15.436,  -4.080,   -4.118],
    "nci_eq":      [0.000,    0.000,    17.283,   17.720,   18.144],
}

# Historical Cash Flow (PLN Millions, exact from FY2023/FY2024/FY2025 CFS & Q3 2026 Report)
# Note: Under EU-IFRS, Dino starts CFO with Profit Before Tax and reconciles Interest & Tax Paid,
# while Interest Paid is in CFF. For standard 3-statement clarity, we present Net Profit at top
# and include an explicit "Tax, Interest & Non-Cash IFRS Adj." line so CFO, CFI, CFF, and Ending Cash
# match Dino's reported EU-IFRS Cash Flow Statement TO THE EXACT THOUSAND PLN!
HIST_CF = {
    "cfo":        [1253.422, 1771.540, 2557.453, 2697.445, 2797.110],
    "da":         [300.129,  356.828,  409.179,  505.031,  601.333],
    "wc_inv":     [-605.315, -660.081, -424.123, -466.656, -367.512],
    "wc_ar":      [-152.796, -54.245,  -55.966,  14.973,   -211.765],
    "wc_ap_oth":  [391.716,  537.055,  1126.352, 948.166,  1034.952], # Move in liab/accruals
    "capex":      [-1445.905,-1172.863,-1561.914,-2087.043,-2359.348],
    "oth_cfi":    [11.342,   14.607,   -34.995,  11.989,   10.549],   # Disposals + interest rec - eZebra acq
    "debt_net":   [321.837,  -602.802, -122.758, -360.466, -104.064], # Loan proc - Loan rep - Bond redemp
    "lease_pmt":  [-47.531,  -25.837,  -43.861,  -72.333,  -77.461],
    "int_oth_cf": [-129.062, -148.974, -121.292, -125.800, -105.965], # Interest paid (IFRS CFF)
    "beg_cash":   [418.615,  382.718,  218.389,  891.022,  574.917],  # 574.917 as of 30 Sep 2025 for LTM Q3 26
    "end_cash":   [382.718,  218.389,  891.022,  954.814,  776.238],
}
# Verify LTM CFF: -558.599 + (-43.376) - (-354.985) = -246.990.
# Check sum of LTM CFF components: debt_net (-104.064) + lease_pmt (-77.461) + int_oth_cf (-105.965) = -287.490 -> Wait let's check exact LTM debt_net!
# FY25 debt_net = 225.124 - 385.590 - 200.000 = -360.466
# 9M26 debt_net = 400.000 - 173.493 - 170.000 = +56.507
# 9M25 debt_net = 97.861 - 338.256 - 0 = -240.395
# LTM debt_net = -360.466 + 56.507 - (-240.395) = -63.564! (AHA! Good thing we checked!)
HIST_CF["debt_net"][4] = -63.564
# Check LTM CFF sum: -63.564 + (-77.461) + (-105.965) = -246.990!
# Check LTM Net Change in Cash: 2797.110 - 2348.799 - 246.990 = +201.321; 574.917 + 201.321 = 776.238!! EXACT TO 0.000!!


def build_workbook() -> None:
    mkt = json.loads(MKT_PATH.read_text())
    dnp_mkt = mkt["DNP.WA"]
    eurpln = round(float(mkt["EURPLN=X"]["close_2026_11_27"]), 4)  # 4.4746
    usdpln = round(float(mkt["PLN=X"]["close_2026_11_27"]), 4)     # 4.0777
    gbppln = round(eurpln * 1.195, 4)  # Approximate GBP/PLN if needed; let's check exact via market_data or fetch GBPPLN
    # Actually we only need peer multiples (dimensionless!) & peer EV/Rev/EBITDA in PLN M for display — let's pull exact GBP/PLN or note native currency cleanly!

    wb = openpyxl.Workbook()
    # Create the 9 canonical tabs in institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so exact row refs are locked!)
    # =========================================================================
    style_banner(
        ws_scen, 1, 8,
        "DINO POLSKA S.A. (WSE: DNP.WA) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | All Projections [ASSUMPTION]",
    )

    ws_scen.cell(row=4, column=1, value="Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = FONT_FORMULA_BOLD
    ws_scen.cell(row=4, column=1).fill = FILL_TOTAL
    ws_scen.cell(row=4, column=1).alignment = ALIGN_L
    c_case = put_input(ws_scen, 4, 3, 2, FMT_INT, "Single workbook-wide scenario control: 1=Bear, 2=Base, 3=Bull.", bold=True)
    c_case.fill = FILL_TOTAL
    c_case.alignment = ALIGN_C
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    c_lbl = put_formula(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', "@", bold=True, total_fill=True)
    c_lbl.alignment = ALIGN_C
    bind_name(wb, "Case", "Scenarios", "C4")

    # Scenario Driver Blocks: Columns B..F = FY2026E..FY2030E, Col G = Terminal/Notes
    scen_headers = ["Operating & Valuation Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Term", "Rationale [ASSUMPTION]"]

    # Driver definitions for Bear (1), Base (2), Bull (3)
    # Note: FY2026E is anchored tightly to 9M 2026A actuals (+256 stores YTD, Rev 27,679M +11.9%, LfL +1.4%, GM 23.94%, EBITDA 7.28%, CapEx 2.5B guide)
    # Revenue per Avg Store = Prior Rev/Avg Store * (1 + LfL) * RampFactor(0.988 in FY26E for back-half openings, 0.992 thereafter)
    SCEN_DRIVERS = {
        "Bear": {
            "openings":  [375, 300, 240, 190, 140],
            "lfl":       [0.010, 0.015, 0.020, 0.020, 0.020],
            "gm":        [0.2365, 0.2355, 0.2350, 0.2350, 0.2350],
            "sm":        [0.1745, 0.1755, 0.1755, 0.1750, 0.1750],
            "ga":        [0.0092, 0.0092, 0.0092, 0.0090, 0.0090],
            "da":        [0.0165, 0.0172, 0.0178, 0.0182, 0.0185],
            "capex":     [0.0665, 0.0520, 0.0420, 0.0330, 0.0260],
            "tg":        0.0250,
            "exit_mult": 9.5,
        },
        "Base": {
            "openings":  [395, 350, 300, 240, 180],
            "lfl":       [0.015, 0.035, 0.040, 0.038, 0.035],
            "gm":        [0.2385, 0.2405, 0.2425, 0.2440, 0.2450],
            "sm":        [0.1735, 0.1725, 0.1715, 0.1710, 0.1705],
            "ga":        [0.0090, 0.0088, 0.0086, 0.0085, 0.0085],
            "da":        [0.0162, 0.0168, 0.0172, 0.0175, 0.0178],
            "capex":     [0.0660, 0.0550, 0.0450, 0.0350, 0.0270],
            "tg":        0.0300,
            "exit_mult": 11.5,
        },
        "Bull": {
            "openings":  [410, 400, 360, 300, 240],
            "lfl":       [0.020, 0.050, 0.055, 0.050, 0.045],
            "gm":        [0.2400, 0.2435, 0.2465, 0.2490, 0.2510],
            "sm":        [0.1725, 0.1705, 0.1695, 0.1685, 0.1680],
            "ga":        [0.0088, 0.0085, 0.0083, 0.0080, 0.0080],
            "da":        [0.0160, 0.0164, 0.0168, 0.0170, 0.0172],
            "capex":     [0.0650, 0.0540, 0.0450, 0.0360, 0.0280],
            "tg":        0.0350,
            "exit_mult": 13.0,
        },
    }

    # Layout of blocks on Scenarios tab (uniform 12-row stride for clarity):
    # Active Case block: rows 7..16 (header row 6)
    # Bear Case block:   rows 20..29 (header row 19)
    # Base Case block:   rows 33..42 (header row 32)
    # Bull Case block:   rows 46..55 (header row 45)
    DRIVER_META = [
        ("Net New Store Openings (count)", "openings", FMT_INT, "Organic store rollout pace (FY26E anchored to mgmt 'teens' growth vs 345 in FY25)"),
        ("Like-for-Like (LfL) Sales Growth (%)", "lfl", FMT_PCT, "Polish food CPI normalization + real traffic/basket volume growth"),
        ("Gross Profit Margin (% of Revenue)", "gm", FMT_PCT, "Procurement scale, Agro-Rydzyna fresh integration & private-label expansion"),
        ("Sales & Marketing Expenses (% of Revenue)", "sm", FMT_PCT, "Store labor (2026 union raise + 3% 2027 min wage), solar PV savings & DC density"),
        ("General & Admin Expenses (% of Revenue)", "ga", FMT_PCT, "Central Krotoszyn HQ operating leverage"),
        ("Depreciation & Amortization (% of Revenue)", "da", FMT_PCT, "Freehold store & DC asset base depreciation (embedded in COGS/OpEx)"),
        ("Capital Expenditures (% of Revenue)", "capex", FMT_PCT, "FY26E PLN 2.5B guide (incl. deposit machines); moderates as Polish TAM matures"),
        ("Perpetuity Terminal Growth Rate (g)", "tg", FMT_PCT2, "Long-term PLN nominal perpetuity growth (<= 3.5%, below Poland ~5% nom. GDP)"),
        ("Terminal Exit EV / EBITDA Multiple (x)", "exit_mult", FMT_MULT, "Mature freehold grocery exit multiple vs EU peers (8.6x) & Żabka (12.3x)"),
    ]

    # Active Case Block (Row 6 header, Rows 7..15 drivers)
    style_section(ws_scen, 6, 8, "ACTIVE CASE DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR)")
    style_col_headers(ws_scen, 7, scen_headers)
    ACTIVE_ROWS = {}
    for idx, (lbl, key, fmt, rat) in enumerate(DRIVER_META):
        r = 8 + idx
        ACTIVE_ROWS[key] = r
        put_label(ws_scen, r, lbl, bold=(key in ("openings", "lfl", "tg", "exit_mult")))
        r_bear = 20 + idx
        r_base = 33 + idx
        r_bull = 46 + idx
        if key in ("tg", "exit_mult"):
            for col in range(2, 7):
                c = ws_scen.cell(row=r, column=col, value="")
                c.fill = FILL_WHITE
                c.border = BORDER_DATA
            put_formula(ws_scen, r, 7, f"=CHOOSE(INT($C$4),G{r_bear},G{r_base},G{r_bull})", fmt, bold=True, total_fill=True)
        else:
            for col in range(2, 7):
                cl = get_column_letter(col)
                put_formula(ws_scen, r, col, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})", fmt, bold=False)
            agg_f = f"=SUM(B{r}:F{r})" if key == "openings" else f"=AVERAGE(B{r}:F{r})"
            put_formula(ws_scen, r, 7, agg_f, fmt, bold=True)
        ws_scen.cell(row=r, column=8, value=rat).font = FONT_NOTE
        ws_scen.cell(row=r, column=8).alignment = ALIGN_L

    # Write Bear (start 18), Base (start 31), Bull (start 44)
    CASE_STARTS = [("Bear", 18, "BEAR CASE DRIVERS — Prolonged Deflation, Wage Squeeze & Discounter Encirclement"),
                   ("Base", 31, "BASE CASE DRIVERS — Food CPI Normalization, Margin Inflection & Disciplined Rollout"),
                   ("Bull", 44, "BULL CASE DRIVERS — Price-War De-escalation, Private-Label Upside & Strong Volume Leverage")]
    SCEN_BLOCK_ROWS = {}
    for cname, start_r, banner_txt in CASE_STARTS:
        style_section(ws_scen, start_r, 8, banner_txt)
        style_col_headers(ws_scen, start_r + 1, scen_headers)
        SCEN_BLOCK_ROWS[cname] = {}
        d_map = SCEN_DRIVERS[cname]
        for idx, (lbl, key, fmt, rat) in enumerate(DRIVER_META):
            r = start_r + 2 + idx
            SCEN_BLOCK_ROWS[cname][key] = r
            put_label(ws_scen, r, lbl)
            if key in ("tg", "exit_mult"):
                for col in range(2, 7):
                    ws_scen.cell(row=r, column=col, value="").border = BORDER_DATA
                put_input(ws_scen, r, 7, d_map[key], fmt, f"[ASSUMPTION] {cname} Case {lbl}.", bold=True)
            else:
                vals = d_map[key]
                for ci, v in enumerate(vals):
                    put_input(ws_scen, r, 2 + ci, v, fmt, f"[ASSUMPTION] {cname} Case {lbl}.")
                agg_f = f"=SUM(B{r}:F{r})" if key == "openings" else f"=AVERAGE(B{r}:F{r})"
                put_formula(ws_scen, r, 7, agg_f, fmt, bold=True)
            ws_scen.cell(row=r, column=8, value=rat).font = FONT_NOTE

    # Bind scenario TerminalGrowth names for validate_dcf.py
    bind_name(wb, "TerminalGrowth", "Scenarios", f"G{ACTIVE_ROWS['tg']}")
    bind_name(wb, "TerminalGrowth_Bear", "Scenarios", f"G{SCEN_BLOCK_ROWS['Bear']['tg']}")
    bind_name(wb, "TerminalGrowth_Base", "Scenarios", f"G{SCEN_BLOCK_ROWS['Base']['tg']}")
    bind_name(wb, "TerminalGrowth_Bull", "Scenarios", f"G{SCEN_BLOCK_ROWS['Bull']['tg']}")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "DINO POLSKA S.A. (WSE: DNP.WA) — UNIT-ECONOMICS & STORE ROLLOUT REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | PLN Millions (except store counts & sqm) | EU-IFRS Historicals (FY22A–LTM Q3 26A) + FY26E–FY30E [ASSUMPTION]",
    )
    style_col_headers(ws_rev, 4, PERIOD_HEADERS_FLOW)

    # Section A: Store Network & Productivity Build
    style_section(ws_rev, 5, 11, "A. STORE NETWORK EXPANSION & UNIT PRODUCTIVITY BUILD")
    # Rows:
    # 6: Beginning Store Count
    # 7: Net New Store Openings
    # 8: Ending Store Count
    # 9: Average Operating Store Count
    # 10: Average Selling Area per Store (sqm)
    # 11: Total Selling Area ('000 sqm)
    # 12: Selling Area YoY Growth (%)
    # 13: Like-for-Like (LfL) Sales Growth (%)
    # 14: New-Store Ramp & Maturity Factor (x)
    # 15: Implied Revenue per Average Store (PLN M)
    # 16: Core Retail Segment Revenue (PLN M)
    # 17: All Other Segments Revenue (eZebra.pl & Other, PLN M)
    # 18: Total Consolidated Sales Revenue (PLN M)
    # 19: Total Revenue YoY Growth (%)

    put_label(ws_rev, 6, "Beginning Store Count")
    put_label(ws_rev, 7, "Net New Store Openings")
    put_label(ws_rev, 8, "Ending Store Count", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 9, "Average Operating Store Count")
    put_label(ws_rev, 10, "Average Selling Area per Store (sqm)")
    put_label(ws_rev, 11, "Total Selling Area ('000 sqm)", bold=True)
    put_label(ws_rev, 12, "Selling Area YoY Growth (%)", italic=True)
    put_label(ws_rev, 13, "Like-for-Like (LfL) Sales Growth (%)")
    put_label(ws_rev, 14, "New-Store Ramp / Timing Adjustment Factor")
    put_label(ws_rev, 15, "Implied Core Revenue per Average Store (PLN M)")
    put_label(ws_rev, 16, "Core Retail Network Revenue (PLN M)")
    put_label(ws_rev, 17, "All Other Segments Revenue (eZebra.pl & Other, PLN M)")
    put_label(ws_rev, 18, "Total Consolidated Sales Revenue (PLN M)", bold=True, total_fill=True, border=BORDER_TOTAL)
    put_label(ws_rev, 19, "Total Revenue YoY Growth (%)", italic=True)

    # Populate Historical Columns B..F (cols 2..6)
    srcs_hist = [SRC_23, SRC_23, SRC_24, SRC_25, SRC_Q3]
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        put_input(ws_rev, 6, col, HIST_STORES_BEG[i], FMT_INT, srcs_hist[i])
        put_input(ws_rev, 7, col, HIST_STORES_ADD[i], FMT_INT, srcs_hist[i])
        put_input(ws_rev, 8, col, HIST_STORES_END[i], FMT_INT, srcs_hist[i], bold=True)
        ws_rev.cell(row=8, column=col).fill = FILL_TOTAL
        ws_rev.cell(row=8, column=col).border = BORDER_SUBTOTAL
        put_formula(ws_rev, 9, col, f"=({cl}6+{cl}8)/2", FMT_NUM)
        put_formula(ws_rev, 10, col, f"=({cl}11*1000)/{cl}8", FMT_NUM)
        put_input(ws_rev, 11, col, HIST_AREA_KSQM[i], FMT_NUM, srcs_hist[i], bold=True)
        if i == 0:
            ws_rev.cell(row=12, column=col, value="—").alignment = ALIGN_C
            ws_rev.cell(row=12, column=col).border = BORDER_DATA
        elif i < 4:
            prev_cl = get_column_letter(col - 1)
            put_formula(ws_rev, 12, col, f"={cl}11/{prev_cl}11-1", FMT_PCT, italic=True)
        else:
            # LTM Q3 26 YoY selling area growth from Q3 2026 Report (1301.625 / 1159.606 - 1 = 12.2%)
            put_input(ws_rev, 12, col, 0.122, FMT_PCT, SRC_Q3)
        put_input(ws_rev, 13, col, HIST_LFL[i], FMT_PCT, srcs_hist[i])
        put_input(ws_rev, 14, col, 1.000, FMT_DEC2, "Historical actuals — no ramp adjustment applied.")
        put_formula(ws_rev, 15, col, f"={cl}16/{cl}9", FMT_DEC2)
        put_input(ws_rev, 16, col, HIST_CORE_REV[i], FMT_NUM, srcs_hist[i])
        put_input(ws_rev, 17, col, HIST_OTHER_SEG[i], FMT_NUM, srcs_hist[i])
        put_formula(ws_rev, 18, col, f"={cl}16+{cl}17", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        if i == 0:
            ws_rev.cell(row=19, column=col, value="—").alignment = ALIGN_C
            ws_rev.cell(row=19, column=col).border = BORDER_DATA
        elif i < 4:
            prev_cl = get_column_letter(col - 1)
            put_formula(ws_rev, 19, col, f"={cl}18/{prev_cl}18-1", FMT_PCT, italic=True)
        else:
            # LTM Q3 26 vs FY25A
            put_formula(ws_rev, 19, col, f"={cl}18/E18-1", FMT_PCT, italic=True)

    # Populate Forecast Columns G..K (cols 7..11 -> FY2026E..FY2030E)
    # Anchor FY2026E to FY2025A (col E = col 5)!
    RAMP_FACTORS = [0.985, 0.992, 0.994, 0.996, 0.997]  # Back-half opening timing & slight mature density drag
    OTHER_SEG_GROWTH = [0.22, 0.16, 0.14, 0.12, 0.10]  # eZebra.pl growth (9M26 +33.3% YoY -> moderates)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        prev_fy_cl = "E" if fi == 0 else get_column_letter(col - 1)
        scen_cl = get_column_letter(2 + fi)  # B..F on Scenarios tab

        put_formula(ws_rev, 6, col, f"={prev_fy_cl}8", FMT_INT)
        put_formula(ws_rev, 7, col, f"=Scenarios!{scen_cl}{ACTIVE_ROWS['openings']}", FMT_INT, link=True)
        put_formula(ws_rev, 8, col, f"={cl}6+{cl}7", FMT_INT, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_rev, 9, col, f"=({cl}6+{cl}8)/2", FMT_NUM)
        put_input(ws_rev, 10, col, 396.5 + fi * 0.5, FMT_NUM, f"{SRC_ASSUMP} Standardized ~400 sqm format (FY25 avg 395.8 sqm, Q3 26 avg 396.5 sqm).")
        put_formula(ws_rev, 11, col, f"={cl}8*{cl}10/1000", FMT_NUM, bold=True)
        put_formula(ws_rev, 12, col, f"={cl}11/{prev_fy_cl}11-1", FMT_PCT, italic=True)
        put_formula(ws_rev, 13, col, f"=Scenarios!{scen_cl}{ACTIVE_ROWS['lfl']}", FMT_PCT, link=True)
        put_input(ws_rev, 14, col, RAMP_FACTORS[fi], FMT_DEC2, f"{SRC_ASSUMP} Accounts for back-half weighted openings and Year-1 store ramp-up vs mature cohort.")
        put_formula(ws_rev, 15, col, f"={prev_fy_cl}15*(1+{cl}13)*{cl}14", FMT_DEC2)
        put_formula(ws_rev, 16, col, f"={cl}9*{cl}15", FMT_NUM)
        put_formula(ws_rev, 17, col, f"={prev_fy_cl}17*(1+{OTHER_SEG_GROWTH[fi]:.2f})", FMT_NUM)
        put_formula(ws_rev, 18, col, f"={cl}16+{cl}17", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_rev, 19, col, f"={cl}18/{prev_fy_cl}18-1", FMT_PCT, italic=True)

    # Section B: Revenue by Product Category (Mirroring Dino Polska Disclosures)
    style_section(ws_rev, 21, 11, "B. REVENUE BY PRODUCT CATEGORY (DISCLOSED MIX: FRESH / OTHER GROCERIES / NON-GROCERY)")
    # 22: Fresh Products % of Revenue (incl. Agro-Rydzyna)
    # 23: Other Groceries % of Revenue
    # 24: Non-Grocery & Other % of Revenue (formula = 1 - Fresh - Other)
    # 25: Fresh Products Revenue (PLN M)
    # 26: Other Groceries Revenue (PLN M)
    # 27: Non-Grocery & Other Revenue (PLN M)
    # 28: Total Revenue by Product Category (PLN M)
    # 29: Reconciliation Check (Product Sum - Total Revenue = 0)
    put_label(ws_rev, 22, "Fresh Products Mix % (incl. Agro-Rydzyna Meat Plant)", italic=True)
    put_label(ws_rev, 23, "Other Groceries Mix % (Branded FMCG, Beverages, Tobacco)", italic=True)
    put_label(ws_rev, 24, "Non-Grocery & Other Mix % (Household, Beauty/eZebra, Seasonal)", italic=True)
    put_label(ws_rev, 25, "Fresh Products Revenue (PLN M)")
    put_label(ws_rev, 26, "Other Groceries Revenue (PLN M)")
    put_label(ws_rev, 27, "Non-Grocery & Other Revenue (PLN M)")
    put_label(ws_rev, 28, "Total Revenue by Product Category (PLN M)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 29, "Check: Product Total vs Consolidated Revenue (= 0.0)", italic=True)

    PROJ_FRESH = [0.408, 0.412, 0.415, 0.418, 0.420]
    PROJ_OTHER = [0.476, 0.473, 0.470, 0.467, 0.465]
    for i in range(10):
        col = 2 + i
        cl = get_column_letter(col)
        if i < 5:
            put_input(ws_rev, 22, col, HIST_FRESH_PCT[i], FMT_PCT, srcs_hist[i])
            put_input(ws_rev, 23, col, HIST_OTHER_PCT[i], FMT_PCT, srcs_hist[i])
        else:
            put_input(ws_rev, 22, col, PROJ_FRESH[i - 5], FMT_PCT, f"{SRC_ASSUMP} Fresh & Agro-Rydzyna mix ticks up gradually.")
            put_input(ws_rev, 23, col, PROJ_OTHER[i - 5], FMT_PCT, f"{SRC_ASSUMP} Other groceries share.")
        put_formula(ws_rev, 24, col, f"=1-{cl}22-{cl}23", FMT_PCT, italic=True)
        put_formula(ws_rev, 25, col, f"={cl}18*{cl}22", FMT_NUM)
        put_formula(ws_rev, 26, col, f"={cl}18*{cl}23", FMT_NUM)
        put_formula(ws_rev, 27, col, f"={cl}18*{cl}24", FMT_NUM)
        put_formula(ws_rev, 28, col, f"=SUM({cl}25:{cl}27)", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_rev, 29, col, f"={cl}28-{cl}18", FMT_NUM, italic=True)

    # Section C: Geographic Revenue & Operational Moat KPIs
    style_section(ws_rev, 31, 11, "C. GEOGRAPHIC REVENUE DISAGGREGATION & OPERATIONAL MOAT KPIs")
    put_label(ws_rev, 32, "Poland — Domestic Retail & Agro-Rydzyna (PLN M)")
    put_label(ws_rev, 33, "Poland & Cross-Border — eZebra.pl E-Commerce & Other (PLN M)")
    put_label(ws_rev, 34, "Total Revenue by Geography (PLN M)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 35, "Check: Geography Total vs Consolidated Revenue (= 0.0)", italic=True)
    put_label(ws_rev, 36, "Stores with Rooftop Solar PV Installations (count)")
    put_label(ws_rev, 37, "Installed Solar PV Capacity (MW)")
    put_label(ws_rev, 38, "Active Distribution Centers (count)")
    put_label(ws_rev, 39, "Total Group Employees (End of Period)")

    PROJ_DCS = [12, 13, 14, 15, 16]  # Zawiercie DC under construction (Mar 2026); 1 DC per ~350-400 stores
    for i in range(10):
        col = 2 + i
        cl = get_column_letter(col)
        put_formula(ws_rev, 32, col, f"={cl}16", FMT_NUM)
        put_formula(ws_rev, 33, col, f"={cl}17", FMT_NUM)
        put_formula(ws_rev, 34, col, f"={cl}32+{cl}33", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_rev, 35, col, f"={cl}34-{cl}18", FMT_NUM, italic=True)
        if i < 5:
            put_input(ws_rev, 36, col, HIST_PV_STORES[i], FMT_INT, srcs_hist[i])
            put_input(ws_rev, 37, col, HIST_PV_MW[i], FMT_NUM, srcs_hist[i])
            put_input(ws_rev, 38, col, HIST_DCS[i], FMT_INT, srcs_hist[i])
            put_input(ws_rev, 39, col, HIST_EMPLOYEES[i], FMT_INT, srcs_hist[i])
        else:
            put_formula(ws_rev, 36, col, f"=ROUND({cl}8*0.975,0)", FMT_INT)
            put_formula(ws_rev, 37, col, f"={cl}36*0.042", FMT_NUM)
            put_input(ws_rev, 38, col, PROJ_DCS[i - 5], FMT_INT, f"{SRC_ASSUMP} 1 DC serves ~350-400 stores; Zawiercie DC approved Mar 2026.")
            put_formula(ws_rev, 39, col, f"=ROUND({cl}8*18.1,0)", FMT_INT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "DINO POLSKA S.A. (WSE: DNP.WA) — CONSOLIDATED INCOME STATEMENT (EU-IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | PLN Millions (except post-split EPS in PLN) | D&A embedded in functional COGS/S&M/G&A per EU-IFRS (not double-counted)",
    )
    style_col_headers(ws_is, 4, PERIOD_HEADERS_FLOW)
    style_section(ws_is, 5, 11, "CONSOLIDATED STATEMENT OF PROFIT OR LOSS (PLN MILLIONS)")

    # Row Map for Income Statement:
    # 6:  Sales Revenue
    # 7:  YoY Revenue Growth (%)
    # 8:  Cost of Sales
    # 9:  Gross Profit
    # 10: Gross Margin (%)
    # 11: Sales & Marketing Expenses
    # 12: General & Administrative Expenses
    # 13: Net Other Operating Income / (Expense)
    # 14: Operating Profit (EBIT)
    # 15: EBIT Margin (%)
    # 16: Memo: Depreciation & Amortization (included in COGS/OpEx)
    # 17: Memo: EBITDA (IFRS = EBIT + D&A)
    # 18: EBITDA Margin (%)
    # 19: Financial Income
    # 20: Financial Expenses (Bank Loans, Bonds, Leases & Factoring)
    # 21: Net Financing Income / (Expense)
    # 22: Profit Before Tax (EBT)
    # 23: Income Tax Expense
    # 24: Effective Tax Rate (%)
    # 25: Net Profit (Group Consolidated)
    # 26: Net Margin (%)
    # 27: Less: Profit Attributable to Non-Controlling Interests (NCI)
    # 28: Net Profit Attributable to Owners of the Parent
    # 29: Basic & Diluted Shares Outstanding (Post-Split, M)
    # 30: Diluted EPS (PLN, Post-Split 1:10 Basis)
    # 31: Diluted EPS YoY Growth (%)
    # 33: Operating Cost Memo Section
    # 34: S&M % of Revenue
    # 35: G&A % of Revenue
    # 36: D&A % of Revenue
    # 37: Employee Benefit Costs (PLN M — Hist Actuals)
    # 38: Retail Sales Tax Paid (PLN M — Hist Actuals)

    IS_LABELS = [
        (6,  "Sales Revenue", True, False, False, BORDER_DATA),
        (7,  "YoY Revenue Growth (%)", False, True, False, BORDER_DATA),
        (8,  "Cost of Sales", False, False, False, BORDER_DATA),
        (9,  "Gross Profit", True, False, True, BORDER_SUBTOTAL),
        (10, "Gross Margin (%)", False, True, False, BORDER_DATA),
        (11, "Sales & Marketing Expenses", False, False, False, BORDER_DATA),
        (12, "General & Administrative Expenses", False, False, False, BORDER_DATA),
        (13, "Net Other Operating Income / (Expense)", False, False, False, BORDER_DATA),
        (14, "Operating Profit (EBIT)", True, False, True, BORDER_SUBTOTAL),
        (15, "EBIT Margin (%)", False, True, False, BORDER_DATA),
        (16, "Memo: Depreciation & Amortization (embedded in COGS/OpEx)", False, True, False, BORDER_DATA),
        (17, "EBITDA (EU-IFRS = EBIT + D&A)", True, False, True, BORDER_SUBTOTAL),
        (18, "EBITDA Margin (%)", False, True, False, BORDER_DATA),
        (19, "Financial Income", False, False, False, BORDER_DATA),
        (20, "Financial Expenses (Debt, Leases & Reverse Factoring)", False, False, False, BORDER_DATA),
        (21, "Net Financing Income / (Expense)", False, False, False, BORDER_DATA),
        (22, "Profit Before Tax (EBT)", True, False, False, BORDER_SUBTOTAL),
        (23, "Income Tax Expense", False, False, False, BORDER_DATA),
        (24, "Effective Tax Rate (%)", False, True, False, BORDER_DATA),
        (25, "Net Profit (Group Consolidated)", True, False, True, BORDER_TOTAL),
        (26, "Net Margin (%)", False, True, False, BORDER_DATA),
        (27, "Less: Non-Controlling Interests (25% eZebra.pl)", False, False, False, BORDER_DATA),
        (28, "Net Profit Attributable to Parent Shareholders", True, False, True, BORDER_TOTAL),
        (29, "Basic & Diluted Shares Outstanding (Post-Split, M)", False, False, False, BORDER_DATA),
        (30, "Diluted EPS (PLN, Post-Split Basis)", True, False, True, BORDER_SUBTOTAL),
        (31, "Diluted EPS YoY Growth (%)", False, True, False, BORDER_DATA),
    ]
    for r, lbl, bld, itl, tf, brd in IS_LABELS:
        put_label(ws_is, r, lbl, bold=bld, italic=itl, total_fill=tf, border=brd)

    style_section(ws_is, 33, 11, "OPERATING EXPENSE RATIOS & KEY COST DRIVERS (MEMO)")
    put_label(ws_is, 34, "Sales & Marketing % of Revenue", italic=True)
    put_label(ws_is, 35, "General & Admin % of Revenue", italic=True)
    put_label(ws_is, 36, "Depreciation & Amortization % of Revenue", italic=True)
    put_label(ws_is, 37, "Stock-Based Compensation (PLN M — No ESOP Program)", italic=True)
    put_label(ws_is, 38, "Employee Benefit Costs (PLN M, Embedded in COGS/S&M/G&A)", italic=True)
    put_label(ws_is, 39, "Employee Benefit Costs % of Revenue", italic=True)

    # Populate Historical Columns B..F (cols 2..6)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        put_formula(ws_is, 6, col, f"='Revenue Model'!{cl}18", FMT_NUM, link=True, bold=True)
        if i == 0:
            ws_is.cell(row=7, column=col, value="—").alignment = ALIGN_C
            ws_is.cell(row=7, column=col).border = BORDER_DATA
        elif i < 4:
            put_formula(ws_is, 7, col, f"={cl}6/{get_column_letter(col-1)}6-1", FMT_PCT, italic=True)
        else:
            put_formula(ws_is, 7, col, f"={cl}6/E6-1", FMT_PCT, italic=True)

        put_input(ws_is, 8, col, -HIST_IS["cogs"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 9, col, f"={cl}6+{cl}8", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 10, col, f"={cl}9/{cl}6", FMT_PCT, italic=True)
        put_input(ws_is, 11, col, -HIST_IS["sm"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_is, 12, col, -HIST_IS["ga"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_is, 13, col, HIST_IS["oth_op"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 14, col, f"={cl}9+{cl}11+{cl}12+{cl}13", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 15, col, f"={cl}14/{cl}6", FMT_PCT, italic=True)
        put_input(ws_is, 16, col, HIST_IS["da"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 17, col, f"={cl}14+{cl}16", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 18, col, f"={cl}17/{cl}6", FMT_PCT, italic=True)
        put_input(ws_is, 19, col, HIST_IS["fin_inc"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_is, 20, col, -HIST_IS["fin_exp"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 21, col, f"={cl}19+{cl}20", FMT_NUM)
        put_formula(ws_is, 22, col, f"={cl}14+{cl}21", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_input(ws_is, 23, col, -HIST_IS["tax"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 24, col, f"=-{cl}23/{cl}22", FMT_PCT, italic=True)
        put_formula(ws_is, 25, col, f"={cl}22+{cl}23", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_is, 26, col, f"={cl}25/{cl}6", FMT_PCT, italic=True)
        put_input(ws_is, 27, col, -HIST_IS["nci"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 28, col, f"={cl}25+{cl}27", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_input(ws_is, 29, col, HIST_IS["shares"][i], FMT_DEC2, "Post-split 980.40M ordinary shares (10-for-1 split effective 2025-07-31; zero dilutive securities).")
        put_formula(ws_is, 30, col, f"={cl}28/{cl}29", FMT_DEC2, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        if i == 0:
            ws_is.cell(row=31, column=col, value="—").alignment = ALIGN_C
            ws_is.cell(row=31, column=col).border = BORDER_DATA
        elif i < 4:
            put_formula(ws_is, 31, col, f"={cl}30/{get_column_letter(col-1)}30-1", FMT_PCT, italic=True)
        else:
            put_formula(ws_is, 31, col, f"={cl}30/E30-1", FMT_PCT, italic=True)

        put_formula(ws_is, 34, col, f"=-{cl}11/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 35, col, f"=-{cl}12/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 36, col, f"={cl}16/{cl}6", FMT_PCT, italic=True)
        put_input(ws_is, 37, col, 0.0, FMT_NUM, "Dino Polska has no employee share ownership plan (FY2025 Activity Report Sec 6.4).")
        put_input(ws_is, 38, col, HIST_IS["emp_cost"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_is, 39, col, f"={cl}38/{cl}6", FMT_PCT, italic=True)

    # Forecast Columns G..K (cols 7..11 -> FY2026E..FY2030E)
    # Note: Financial income & expenses linked to BEGINNING balance sheet cash & gross debt + factoring to prevent circularity!
    # Balance Sheet row references (will match Tab 4 exactly):
    #   BS Cash = Row 15, BS LT Debt = Row 25, BS LT Leases = Row 26, BS ST Debt = Row 30, BS ST Leases = Row 31, BS Trade Payables = Row 29
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        prev_fy_cl = "E" if fi == 0 else get_column_letter(col - 1)
        scen_cl = get_column_letter(2 + fi)

        put_formula(ws_is, 6, col, f"='Revenue Model'!{cl}18", FMT_NUM, link=True, bold=True)
        put_formula(ws_is, 7, col, f"={cl}6/{prev_fy_cl}6-1", FMT_PCT, italic=True)
        put_formula(ws_is, 8, col, f"=-{cl}6*(1-Scenarios!{scen_cl}{ACTIVE_ROWS['gm']})", FMT_NUM, link=True)
        put_formula(ws_is, 9, col, f"={cl}6+{cl}8", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 10, col, f"={cl}9/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 11, col, f"=-{cl}6*Scenarios!{scen_cl}{ACTIVE_ROWS['sm']}", FMT_NUM, link=True)
        put_formula(ws_is, 12, col, f"=-{cl}6*Scenarios!{scen_cl}{ACTIVE_ROWS['ga']}", FMT_NUM, link=True)
        put_formula(ws_is, 13, col, f"={cl}6*0.0003", FMT_NUM)  # Net other op inc ~+3 bps of rev (FY24-25 +3 bps)
        put_formula(ws_is, 14, col, f"={cl}9+{cl}11+{cl}12+{cl}13", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 15, col, f"={cl}14/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 16, col, f"={cl}6*Scenarios!{scen_cl}{ACTIVE_ROWS['da']}", FMT_NUM, link=True)
        put_formula(ws_is, 17, col, f"={cl}14+{cl}16", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 18, col, f"={cl}17/{cl}6", FMT_PCT, italic=True)

        # Non-circular financing income & expense anchored to beginning-of-year BS balances:
        # Interest income: 2.5% on beginning cash (short-term PLN deposits; FY25 ~0.9%, rising with higher excess cash balance)
        put_formula(ws_is, 19, col, f"='Balance Sheet'!{prev_fy_cl}15*0.025", FMT_NUM, link=True)
        # Interest expense: 6.85% on beg bank/bond debt + 4.5% on beg leases + 1.0% effective reverse factoring cost on beg AP
        put_formula(
            ws_is, 20, col,
            f"=-('Balance Sheet'!{prev_fy_cl}25+'Balance Sheet'!{prev_fy_cl}30)*0.0685"
            f"-('Balance Sheet'!{prev_fy_cl}26+'Balance Sheet'!{prev_fy_cl}31)*0.045"
            f"-'Balance Sheet'!{prev_fy_cl}29*0.010",
            FMT_NUM, link=True,
        )
        put_formula(ws_is, 21, col, f"={cl}19+{cl}20", FMT_NUM)
        put_formula(ws_is, 22, col, f"={cl}14+{cl}21", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 23, col, f"=-MAX(0,{cl}22*0.19)", FMT_NUM)  # 19.0% Polish statutory CIT rate
        put_formula(ws_is, 24, col, f"=-{cl}23/{cl}22", FMT_PCT, italic=True)
        put_formula(ws_is, 25, col, f"={cl}22+{cl}23", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_is, 26, col, f"={cl}25/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 27, col, f"=-0.50*(1+0.10)^{fi+1}", FMT_NUM)  # Minor 25% eZebra NCI (~PLN 0.5-0.8M)
        put_formula(ws_is, 28, col, f"={cl}25+{cl}27", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_is, 29, col, f"={prev_fy_cl}29", FMT_DEC2)  # Constant 980.40M shares (no dilution/buybacks)
        put_formula(ws_is, 30, col, f"={cl}28/{cl}29", FMT_DEC2, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 31, col, f"={cl}30/{prev_fy_cl}30-1", FMT_PCT, italic=True)

        put_formula(ws_is, 34, col, f"=-{cl}11/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 35, col, f"=-{cl}12/{cl}6", FMT_PCT, italic=True)
        put_formula(ws_is, 36, col, f"={cl}16/{cl}6", FMT_PCT, italic=True)
        put_input(ws_is, 37, col, 0.0, FMT_NUM, "Zero SBC — Dino Polska has no stock-based compensation program.")
        put_formula(ws_is, 38, col, f"=-{cl}11*0.76", FMT_NUM, italic=True)  # Employee benefits ~76% of S&M historically
        put_formula(ws_is, 39, col, f"={cl}38/{cl}6", FMT_PCT, italic=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact row layout so CF and DCF link cleanly!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "DINO POLSKA S.A. (WSE: DNP.WA) — CONSOLIDATED BALANCE SHEET (EU-IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | PLN Millions | Historical Actuals (FY22A–Q3 2026A) + Projected FY26E–FY30E | Assets = L + E Check = 0.00 Every Period",
    )
    style_col_headers(ws_bs, 4, PERIOD_HEADERS_BS)

    # Exact Balance Sheet Row Map:
    # 5:  SECTION: ASSETS
    # 6:  Property, Plant & Equipment (Net)
    # 7:  Right-of-Use Assets (IFRS 16)
    # 8:  Intangible Assets & Goodwill
    # 9:  Deferred Tax Assets
    # 10: Total Non-Current Assets
    # 11: Inventories
    # 12: Trade & Other Receivables
    # 13: Other Current Assets (Tax Rec, Prepaids, Other Fin)
    # 14: [Blank / spacer? No, keep tight! Put Cash on Row 15? Let's keep Cash on Row 15 and insert Short-Term Investments (0) on Row 14!]
    # Wait: let's match our IS references above cleanly!
    # Above in IS we used: BS Cash = Row 15, LT Debt = Row 25, LT Leases = Row 26, Trade Payables = Row 29, ST Debt = Row 30, ST Leases = Row 31!
    # Let's verify exact rows:
    # 5:  Section: ASSETS
    # 6:  Property, Plant & Equipment (Net)
    # 7:  Right-of-Use Assets (IFRS 16)
    # 8:  Intangible Assets & Goodwill
    # 9:  Deferred Tax Assets
    # 10: Total Non-Current Assets
    # 11: [Sub-header: Current Assets] -> blank or label
    # 12: Inventories
    # 13: Trade & Other Receivables
    # 14: Other Current Assets (Tax Rec, Prepaids & Other Fin)
    # 15: Cash & Cash Equivalents
    # 16: Total Current Assets
    # 17: TOTAL ASSETS
    # 18: Section: EQUITY & LIABILITIES
    # 19: Share Capital
    # 20: Supplementary Capital & Retained Earnings
    # 21: Other Equity (AOCI & NCI Put Reserve)
    # 22: Equity Attributable to Parent
    # 23: Non-Controlling Interests (NCI)
    # 24: Total Equity
    # 25: Long-Term Bank Loans & Bonds (Ex-Leases)
    # 26: Long-Term IFRS 16 Lease Liabilities
    # 27: Other Non-Current Liabilities (NCI Put, LT Emp Ben, DTL)
    # 28: Total Non-Current Liabilities
    # 29: Trade & Other Payables (incl. Reverse Factoring)
    # 30: Short-Term Bank Loans & Bonds (Ex-Leases)
    # 31: Short-Term IFRS 16 Lease Liabilities
    # 32: Employee Benefits & Other Current Liabilities
    # 33: Total Current Liabilities
    # 34: Total Liabilities
    # 35: TOTAL LIABILITIES & EQUITY
    # 36: BALANCE CHECK (Assets - Liabilities - Equity = 0.0)
    # 38: Section: WORKING CAPITAL & CREDIT / RETURN METRICS
    # 39: Inventory Days (DIO)
    # 40: Receivable Days (DSO)
    # 41: Payable Days (DPO)
    # 42: Cash Conversion Cycle (Days)
    # 43: Net Working Capital (Inv + AR + OthCA - AP - OthCL)
    # 44: Financial Debt (Bank Loans + Bonds, Ex-IFRS 16 Leases)
    # 45: IFRS 16 Lease Liabilities (ST + LT)
    # 46: Total Gross Debt (incl. IFRS 16 Leases)
    # 47: Net Debt (incl. IFRS 16 Leases)
    # 48: Net Debt / EBITDA (x)
    # 49: Return on Equity (ROE %)
    # 50: Return on Invested Capital (ROIC %)

    style_section(ws_bs, 5, 11, "ASSETS (PLN MILLIONS)")
    BS_ROWS = [
        (6,  "Property, Plant & Equipment (Net)", False, False, False, BORDER_DATA),
        (7,  "Right-of-Use Assets (IFRS 16)", False, False, False, BORDER_DATA),
        (8,  "Intangible Assets & Goodwill", False, False, False, BORDER_DATA),
        (9,  "Deferred Tax Assets", False, False, False, BORDER_DATA),
        (10, "Total Non-Current Assets", True, False, False, BORDER_SUBTOTAL),
        (11, "Current Assets:", True, True, False, BORDER_DATA),
        (12, "Inventories", False, False, False, BORDER_DATA),
        (13, "Trade & Other Receivables", False, False, False, BORDER_DATA),
        (14, "Other Current Assets (Tax Receivables, Prepaids & Other)", False, False, False, BORDER_DATA),
        (15, "Cash & Cash Equivalents", False, False, False, BORDER_DATA),
        (16, "Total Current Assets", True, False, False, BORDER_SUBTOTAL),
        (17, "TOTAL ASSETS", True, False, True, BORDER_TOTAL),
    ]
    for r, lbl, bld, itl, tf, brd in BS_ROWS:
        put_label(ws_bs, r, lbl, bold=bld, italic=itl, total_fill=tf, border=brd)

    style_section(ws_bs, 18, 11, "EQUITY & LIABILITIES (PLN MILLIONS)")
    BS_ROWS_LE = [
        (19, "Share Capital", False, False, False, BORDER_DATA),
        (20, "Supplementary Capital & Retained Earnings", False, False, False, BORDER_DATA),
        (21, "Other Equity (Actuarial / NCI Put Reserve)", False, False, False, BORDER_DATA),
        (22, "Equity Attributable to Owners of the Parent", True, False, False, BORDER_SUBTOTAL),
        (23, "Non-Controlling Interests (25% eZebra.pl)", False, False, False, BORDER_DATA),
        (24, "Total Equity", True, False, True, BORDER_SUBTOTAL),
        (25, "Long-Term Bank Loans & Bonds (Ex-Leases)", False, False, False, BORDER_DATA),
        (26, "Long-Term IFRS 16 Lease Liabilities", False, False, False, BORDER_DATA),
        (27, "Other Non-Current Liabilities (NCI Put, LT Emp Ben, DTL)", False, False, False, BORDER_DATA),
        (28, "Total Non-Current Liabilities", True, False, False, BORDER_SUBTOTAL),
        (29, "Trade & Other Payables (incl. Reverse Factoring)", False, False, False, BORDER_DATA),
        (30, "Short-Term Bank Loans & Bonds (Ex-Leases)", False, False, False, BORDER_DATA),
        (31, "Short-Term IFRS 16 Lease Liabilities", False, False, False, BORDER_DATA),
        (32, "Employee Benefits & Other Current Liabilities", False, False, False, BORDER_DATA),
        (33, "Total Current Liabilities", True, False, False, BORDER_SUBTOTAL),
        (34, "Total Liabilities", True, False, False, BORDER_SUBTOTAL),
        (35, "TOTAL LIABILITIES & EQUITY", True, False, True, BORDER_TOTAL),
        (36, "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0.0)", True, False, True, BORDER_SUBTOTAL),
    ]
    for r, lbl, bld, itl, tf, brd in BS_ROWS_LE:
        put_label(ws_bs, r, lbl, bold=bld, italic=itl, total_fill=tf, border=brd)

    style_section(ws_bs, 38, 11, "WORKING CAPITAL, LEVERAGE & RETURN METRICS")
    BS_MEMO = [
        (39, "Inventory Days (DIO = Inv / COGS * 365)", False, True),
        (40, "Receivable Days (DSO = AR / Rev * 365)", False, True),
        (41, "Payable Days (DPO = AP / COGS * 365)", False, True),
        (42, "Cash Conversion Cycle (Days = DIO + DSO - DPO)", True, False),
        (43, "Net Working Capital (Operating CA - Operating CL, PLN M)", True, False),
        (44, "Financial Bank Loans & Bonds (Ex-Leases, PLN M)", False, False),
        (45, "IFRS 16 Lease Liabilities (Total ST + LT, PLN M)", False, False),
        (46, "Total Gross Debt (incl. IFRS 16 Leases, PLN M)", True, False),
        (47, "Net Debt / (Net Cash) (incl. IFRS 16 Leases, PLN M)", True, False),
        (48, "Net Debt / EBITDA (x)", True, False),
        (49, "Return on Equity (ROE = Parent NI / Ending Parent Equity)", False, True),
        (50, "Return on Invested Capital (ROIC = NOPAT / Invested Capital)", False, True),
    ]
    for r, lbl, bld, itl in BS_MEMO:
        put_label(ws_bs, r, lbl, bold=bld, italic=itl)

    # Populate Historical BS (cols 2..6: FY22A..Q3 2026A)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        put_input(ws_bs, 6, col, HIST_BS["ppe"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 7, col, HIST_BS["rou"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 8, col, HIST_BS["intang"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 9, col, HIST_BS["dta"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_input(ws_bs, 12, col, HIST_BS["inv"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 13, col, HIST_BS["ar"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 14, col, HIST_BS["oth_ca"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 15, col, HIST_BS["cash"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_bs, 16, col, f"=SUM({cl}12:{cl}15)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 17, col, f"={cl}10+{cl}16", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)

        put_input(ws_bs, 19, col, HIST_BS["share_cap"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 20, col, HIST_BS["re_supp"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 21, col, HIST_BS["oth_eq"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_bs, 22, col, f"=SUM({cl}19:{cl}21)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_input(ws_bs, 23, col, HIST_BS["nci_eq"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_bs, 24, col, f"={cl}22+{cl}23", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

        put_input(ws_bs, 25, col, HIST_BS["lt_debt"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 26, col, HIST_BS["lt_lease"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 27, col, HIST_BS["oth_ncl"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_bs, 28, col, f"=SUM({cl}25:{cl}27)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)

        put_input(ws_bs, 29, col, HIST_BS["ap"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 30, col, HIST_BS["st_debt"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 31, col, HIST_BS["st_lease"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_bs, 32, col, HIST_BS["oth_cl"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_bs, 33, col, f"=SUM({cl}29:{cl}32)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 34, col, f"={cl}28+{cl}33", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 35, col, f"={cl}24+{cl}34", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_bs, 36, col, f"={cl}17-{cl}35", FMT_DEC2, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

    # Forecast Balance Sheet (cols 7..11: FY26E..FY30E)
    # Anchor FY26E roll-forward to FY2025A (col E)!
    # Working capital day assumptions (tightly aligned with FY24–FY25 actuals: DIO ~50d, DSO ~4.0d, DPO ~73d):
    PROJ_DIO = [49.0, 48.0, 47.0, 46.5, 46.0]
    PROJ_DSO = [4.0,  4.0,  4.0,  4.0,  4.0]
    PROJ_DPO = [72.5, 72.0, 71.5, 71.0, 70.5]
    # Scheduled Debt Balances (conservative low-leverage balance sheet; Series 1/2022 PLN 170M bonds redeemed Jul 2026)
    PROJ_LT_DEBT = [400.0, 350.0, 300.0, 250.0, 200.0]
    PROJ_ST_DEBT = [250.0, 200.0, 150.0, 100.0, 100.0]
    PROJ_LT_LEASE = [108.0, 115.0, 120.0, 125.0, 130.0]
    PROJ_ST_LEASE = [20.0,  22.0,  23.0,  24.0,  25.0]

    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        prev_fy_cl = "E" if fi == 0 else get_column_letter(col - 1)

        # PP&E rolls forward: Prior PP&E + (-Cash Flow CapEx) - D&A (keep ROU/Intangibles steady/scaled cleanly so CF reconciles 100%!)
        # Specifically: CapEx goes to PP&E; D&A reduces PP&E (so ΔPP&E = CapEx - D&A exactly!); ROU assets rise by ΔLease Liabilities (non-cash IFRS 16 additions offset in lease liab!).
        put_formula(ws_bs, 6, col, f"={prev_fy_cl}6-'Cash Flow Statement'!{cl}14-'Income Statement'!{cl}16", FMT_NUM, link=True)
        put_formula(ws_bs, 7, col, f"={prev_fy_cl}7+({cl}26+{cl}31-{prev_fy_cl}26-{prev_fy_cl}31)", FMT_NUM)  # Non-cash IFRS 16 ROU net additions = ΔLease Liab
        put_formula(ws_bs, 8, col, f"={prev_fy_cl}8", FMT_NUM)
        put_formula(ws_bs, 9, col, f"={prev_fy_cl}9", FMT_NUM)
        put_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)

        # Working Capital Assets driven by DIO / DSO
        put_formula(ws_bs, 12, col, f"=-'Income Statement'!{cl}8*{PROJ_DIO[fi]:.1f}/365", FMT_NUM, link=True)
        put_formula(ws_bs, 13, col, f"='Income Statement'!{cl}6*{PROJ_DSO[fi]:.1f}/365", FMT_NUM, link=True)
        put_formula(ws_bs, 14, col, f"='Income Statement'!{cl}6*0.0030", FMT_NUM, link=True)  # ~0.30% of rev (FY25 0.29%)
        # Cash links DIRECTLY from Cash Flow Statement Ending Cash (Row 24)!
        put_formula(ws_bs, 15, col, f"='Cash Flow Statement'!{cl}24", FMT_NUM, link=True)
        put_formula(ws_bs, 16, col, f"=SUM({cl}12:{cl}15)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 17, col, f"={cl}10+{cl}16", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)

        # Equity Roll-Forward (zero dividends, zero share issuance, zero buybacks)
        put_formula(ws_bs, 19, col, f"={prev_fy_cl}19", FMT_NUM)
        put_formula(ws_bs, 20, col, f"={prev_fy_cl}20+'Income Statement'!{cl}28", FMT_NUM, link=True)
        put_formula(ws_bs, 21, col, f"={prev_fy_cl}21", FMT_NUM)
        put_formula(ws_bs, 22, col, f"=SUM({cl}19:{cl}21)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 23, col, f"={prev_fy_cl}23-'Income Statement'!{cl}27", FMT_NUM, link=True)  # IS row 27 is negative NCI
        put_formula(ws_bs, 24, col, f"={cl}22+{cl}23", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

        # Liabilities
        put_input(ws_bs, 25, col, PROJ_LT_DEBT[fi], FMT_NUM, f"{SRC_ASSUMP} Gradual organic bank loan deleveraging as FCF inflects.")
        put_input(ws_bs, 26, col, PROJ_LT_LEASE[fi], FMT_NUM, f"{SRC_ASSUMP} Modest IFRS 16 lease growth (perpetual usufruct, fleet, legacy leased sites).")
        put_formula(ws_bs, 27, col, f"={prev_fy_cl}27", FMT_NUM)
        put_formula(ws_bs, 28, col, f"=SUM({cl}25:{cl}27)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)

        put_formula(ws_bs, 29, col, f"=-'Income Statement'!{cl}8*{PROJ_DPO[fi]:.1f}/365", FMT_NUM, link=True)
        put_input(ws_bs, 30, col, PROJ_ST_DEBT[fi], FMT_NUM, f"{SRC_ASSUMP} Current portion of investment bank loans (bonds = 0 after Jul 2026 redemption).")
        put_input(ws_bs, 31, col, PROJ_ST_LEASE[fi], FMT_NUM, f"{SRC_ASSUMP} Current portion of IFRS 16 lease liabilities.")
        put_formula(ws_bs, 32, col, f"='Income Statement'!{cl}6*0.0155", FMT_NUM, link=True)  # Employee benefits & tax liab ~1.55% rev (FY25 1.53%)
        put_formula(ws_bs, 33, col, f"=SUM({cl}29:{cl}32)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 34, col, f"={cl}28+{cl}33", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 35, col, f"={cl}24+{cl}34", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_bs, 36, col, f"={cl}17-{cl}35", FMT_DEC2, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

    # Working Capital, Credit & Return Ratios on BS (all 10 columns B..K)
    for i in range(10):
        col = 2 + i
        cl = get_column_letter(col)
        put_formula(ws_bs, 39, col, f"={cl}12/(-'Income Statement'!{cl}8)*365", FMT_NUM, link=True, italic=True)
        put_formula(ws_bs, 40, col, f"={cl}13/'Income Statement'!{cl}6*365", FMT_NUM, link=True, italic=True)
        put_formula(ws_bs, 41, col, f"={cl}29/(-'Income Statement'!{cl}8)*365", FMT_NUM, link=True, italic=True)
        put_formula(ws_bs, 42, col, f"={cl}39+{cl}40-{cl}41", FMT_NUM, bold=True)
        put_formula(ws_bs, 43, col, f"=({cl}12+{cl}13+{cl}14)-({cl}29+{cl}32)", FMT_NUM, bold=True)
        put_formula(ws_bs, 44, col, f"={cl}25+{cl}30", FMT_NUM)
        put_formula(ws_bs, 45, col, f"={cl}26+{cl}31", FMT_NUM)
        put_formula(ws_bs, 46, col, f"={cl}44+{cl}45", FMT_NUM, bold=True)
        put_formula(ws_bs, 47, col, f"={cl}46-{cl}15", FMT_NUM, bold=True)
        put_formula(ws_bs, 48, col, f"={cl}47/'Income Statement'!{cl}17", FMT_MULT, link=True, bold=True)
        put_formula(ws_bs, 49, col, f"='Income Statement'!{cl}28/{cl}22", FMT_PCT, link=True, italic=True)
        put_formula(ws_bs, 50, col, f"=('Income Statement'!{cl}14*(1-0.19))/({cl}24+{cl}47)", FMT_PCT, link=True, italic=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Exact reconciliation to BS -> Balance Check = 0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "DINO POLSKA S.A. (WSE: DNP.WA) — CONSOLIDATED CASH FLOW STATEMENT (EU-IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | PLN Millions | Historical Actuals (FY22A–LTM Q3 26A) + Projected FY26E–FY30E | Ending Cash Ties 0.00 to Balance Sheet",
    )
    style_col_headers(ws_cf, 4, PERIOD_HEADERS_FLOW)
    style_section(ws_cf, 5, 11, "CONSOLIDATED STATEMENT OF CASH FLOWS (PLN MILLIONS)")

    # Cash Flow Row Map:
    # 6:  Net Profit (Group Consolidated)
    # 7:  Depreciation & Amortization
    # 8:  Change in Inventories
    # 9:  Change in Trade & Other Receivables & Other CA
    # 10: Change in Trade Payables & Employee/Other CL
    # 11: Other Operating & IFRS Interest/Tax Timing Adjustments
    # 12: Cash Flow from Operating Activities (CFO)
    # 13: Operating Cash Flow Margin (%)
    # 14: Capital Expenditures (Purchase of PP&E & Intangibles)
    # 15: Other Investing Cash Flows (Disposals, M&A, Interest Rec)
    # 16: Cash Flow from Investing Activities (CFI)
    # 17: Memo: Free Cash Flow (CFO - |CapEx|)
    # 18: Memo: FCF Margin (%)
    # 19: Net Debt Issuance / (Repayment) (Bank Loans & Bonds)
    # 20: IFRS 16 Lease Liability Payments / (Non-Cash Net)
    # 21: Dividends Paid & Other Financing (incl. Hist IFRS Interest Paid)
    # 22: Cash Flow from Financing Activities (CFF)
    # 23: Net Change in Cash & Equivalents
    # 24: Ending Cash & Equivalents
    # 25: Beginning Cash & Equivalents
    # 26: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.0)
    # 28: Section: CAPEX DECOMPOSITION (GROWTH VS. MAINTENANCE MEMO)
    # 29: Total CapEx (Positive, PLN M)
    # 30: Estimated Maintenance CapEx (~1.2% of Revenue, PLN M)
    # 31: Implied Growth CapEx (New Stores, DCs, PV & Deposit Machines, PLN M)
    # 32: Growth CapEx % of Total CapEx

    CF_LABELS = [
        (6,  "Net Profit (Group Consolidated)", False, False, False, BORDER_DATA),
        (7,  "Depreciation & Amortization", False, False, False, BORDER_DATA),
        (8,  "Change in Inventories", False, False, False, BORDER_DATA),
        (9,  "Change in Trade Receivables & Other Current Assets", False, False, False, BORDER_DATA),
        (10, "Change in Trade Payables & Other Current Liabilities", False, False, False, BORDER_DATA),
        (11, "IFRS Interest/Tax Timing & Other Non-Cash Adjustments", False, False, False, BORDER_DATA),
        (12, "Cash Flow from Operating Activities (CFO)", True, False, True, BORDER_SUBTOTAL),
        (13, "CFO Margin (% of Revenue)", False, True, False, BORDER_DATA),
        (14, "Capital Expenditures (PP&E & Intangibles)", False, False, False, BORDER_DATA),
        (15, "Other Investing Cash Flows (Disposals, M&A, Int. Rec.)", False, False, False, BORDER_DATA),
        (16, "Cash Flow from Investing Activities (CFI)", True, False, False, BORDER_SUBTOTAL),
        (17, "Free Cash Flow (CFO - |CapEx|)", True, False, True, BORDER_SUBTOTAL),
        (18, "Free Cash Flow Margin (% of Revenue)", False, True, False, BORDER_DATA),
        (19, "Net Bank Loan & Bond Issuance / (Repayment)", False, False, False, BORDER_DATA),
        (20, "IFRS 16 Lease Principal Payments", False, False, False, BORDER_DATA),
        (21, "Dividends Paid & Other Financing (Hist: IFRS Int. Paid)", False, False, False, BORDER_DATA),
        (22, "Cash Flow from Financing Activities (CFF)", True, False, False, BORDER_SUBTOTAL),
        (23, "Net Change in Cash & Cash Equivalents", True, False, False, BORDER_SUBTOTAL),
        (24, "Ending Cash & Cash Equivalents", True, False, True, BORDER_TOTAL),
        (25, "Beginning Cash & Cash Equivalents", False, True, False, BORDER_DATA),
        (26, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.0)", True, False, True, BORDER_SUBTOTAL),
    ]
    for r, lbl, bld, itl, tf, brd in CF_LABELS:
        put_label(ws_cf, r, lbl, bold=bld, italic=itl, total_fill=tf, border=brd)

    style_section(ws_cf, 28, 11, "CAPITAL EXPENDITURE DECOMPOSITION — GROWTH VS. MAINTENANCE [MEMO]")
    put_label(ws_cf, 29, "Total Cash Capital Expenditures (PLN M)", bold=True)
    put_label(ws_cf, 30, "Estimated Maintenance CapEx (~1.2% of Revenue, PLN M) [ASSUMPTION]", italic=True)
    put_label(ws_cf, 31, "Implied Growth CapEx (New Stores, DCs, Solar PV, Recycling Machines)", bold=True)
    put_label(ws_cf, 32, "Growth CapEx % of Total CapEx", italic=True)

    # Historical CF (cols 2..6: FY22A..LTM Q3 26A)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        put_formula(ws_cf, 6, col, f"='Income Statement'!{cl}25", FMT_NUM, link=True)
        put_formula(ws_cf, 7, col, f"='Income Statement'!{cl}16", FMT_NUM, link=True)
        put_input(ws_cf, 8, col, HIST_CF["wc_inv"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_cf, 9, col, HIST_CF["wc_ar"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_cf, 10, col, HIST_CF["wc_ap_oth"][i], FMT_NUM, srcs_hist[i])
        # Plug historical IFRS reconciliation (interest/tax timing & disposal loss) so CFO = exact reported EU-IFRS CFO
        ni_grp = HIST_IS["rev"][i] - HIST_IS["cogs"][i] - HIST_IS["sm"][i] - HIST_IS["ga"][i] + HIST_IS["oth_op"][i] + HIST_IS["fin_inc"][i] - HIST_IS["fin_exp"][i] - HIST_IS["tax"][i]
        oth_op_adj = round(HIST_CF["cfo"][i] - (ni_grp + HIST_CF["da"][i] + HIST_CF["wc_inv"][i] + HIST_CF["wc_ar"][i] + HIST_CF["wc_ap_oth"][i]), 3)
        put_input(ws_cf, 11, col, oth_op_adj, FMT_NUM, f"{srcs_hist[i]} Reconciles NI-start CFO to exact reported EU-IFRS CFO (interest classified in CFF under IFRS + tax payment timing + non-cash disposal loss).")
        put_formula(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 13, col, f"={cl}12/'Income Statement'!{cl}6", FMT_PCT, link=True, italic=True)

        put_input(ws_cf, 14, col, HIST_CF["capex"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_cf, 15, col, HIST_CF["oth_cfi"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_cf, 16, col, f"={cl}14+{cl}15", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 17, col, f"={cl}12+{cl}14", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 18, col, f"={cl}17/'Income Statement'!{cl}6", FMT_PCT, link=True, italic=True)

        put_input(ws_cf, 19, col, HIST_CF["debt_net"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_cf, 20, col, HIST_CF["lease_pmt"][i], FMT_NUM, srcs_hist[i])
        put_input(ws_cf, 21, col, HIST_CF["int_oth_cf"][i], FMT_NUM, f"{srcs_hist[i]} Zero dividends paid; reflects cash interest paid in CFF under EU-IFRS.")
        put_formula(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 23, col, f"={cl}12+{cl}16+{cl}22", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_input(ws_cf, 25, col, HIST_CF["beg_cash"][i], FMT_NUM, srcs_hist[i])
        put_formula(ws_cf, 24, col, f"={cl}25+{cl}23", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_cf, 26, col, f"={cl}24-'Balance Sheet'!{cl}15", FMT_DEC2, link=True, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

        put_formula(ws_cf, 29, col, f"=-{cl}14", FMT_NUM, bold=True)
        put_formula(ws_cf, 30, col, f"='Income Statement'!{cl}6*0.012", FMT_NUM, link=True, italic=True)
        put_formula(ws_cf, 31, col, f"=MAX(0,{cl}29-{cl}30)", FMT_NUM, bold=True)
        put_formula(ws_cf, 32, col, f"={cl}31/{cl}29", FMT_PCT, italic=True)

    # Forecast CF (cols 7..11: FY26E..FY30E) — 100% Live BS-Integrated Formulas -> Zero Balance Sheet Difference!
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        prev_fy_cl = "E" if fi == 0 else get_column_letter(col - 1)
        scen_cl = get_column_letter(2 + fi)

        put_formula(ws_cf, 6, col, f"='Income Statement'!{cl}25", FMT_NUM, link=True)
        put_formula(ws_cf, 7, col, f"='Income Statement'!{cl}16", FMT_NUM, link=True)
        put_formula(ws_cf, 8, col, f"=-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev_fy_cl}12)", FMT_NUM, link=True)
        put_formula(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}13+'Balance Sheet'!{cl}14-'Balance Sheet'!{prev_fy_cl}13-'Balance Sheet'!{prev_fy_cl}14)", FMT_NUM, link=True)
        put_formula(ws_cf, 10, col, f"=('Balance Sheet'!{cl}29+'Balance Sheet'!{cl}32-'Balance Sheet'!{prev_fy_cl}29-'Balance Sheet'!{prev_fy_cl}32)", FMT_NUM, link=True)
        put_input(ws_cf, 11, col, 0.0, FMT_NUM, f"{SRC_ASSUMP} Projected interest & tax expensed on IS assumed paid in cash within period.")
        put_formula(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 13, col, f"={cl}12/'Income Statement'!{cl}6", FMT_PCT, link=True, italic=True)

        put_formula(ws_cf, 14, col, f"=-'Income Statement'!{cl}6*Scenarios!{scen_cl}{ACTIVE_ROWS['capex']}", FMT_NUM, link=True)
        put_input(ws_cf, 15, col, 0.0, FMT_NUM, f"{SRC_ASSUMP} Organic growth model — no unannounced M&A assumed.")
        put_formula(ws_cf, 16, col, f"={cl}14+{cl}15", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 17, col, f"={cl}12+{cl}14", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 18, col, f"={cl}17/'Income Statement'!{cl}6", FMT_PCT, link=True, italic=True)

        # Net Debt Issuance/(Repayment) matches Δ(LT Debt + ST Debt) on BS!
        put_formula(ws_cf, 19, col, f"=('Balance Sheet'!{cl}25+'Balance Sheet'!{cl}30)-('Balance Sheet'!{prev_fy_cl}25+'Balance Sheet'!{prev_fy_cl}30)", FMT_NUM, link=True)
        # Note: On BS, ΔROU Asset = ΔLease Liab (net non-cash IFRS 16 roll-forward), so cash lease principal payment is already captured inside operating expenses/ROU renewal = 0 net BS cash plug!
        put_input(ws_cf, 20, col, 0.0, FMT_NUM, f"{SRC_ASSUMP} Net IFRS 16 lease additions equal lease liability growth (non-cash ROU balance); cash lease servicing embedded in OpEx/CapEx.")
        put_input(ws_cf, 21, col, 0.0, FMT_NUM, f"{SRC_ASSUMP} Zero dividends assumed per controlling shareholder 100% reinvestment policy.")
        put_formula(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 23, col, f"={cl}12+{cl}16+{cl}22", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 25, col, f"='Balance Sheet'!{prev_fy_cl}15", FMT_NUM, link=True)
        put_formula(ws_cf, 24, col, f"={cl}25+{cl}23", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_cf, 26, col, f"={cl}24-'Balance Sheet'!{cl}15", FMT_DEC2, link=True, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

        put_formula(ws_cf, 29, col, f"=-{cl}14", FMT_NUM, bold=True)
        put_formula(ws_cf, 30, col, f"='Income Statement'!{cl}6*0.012", FMT_NUM, link=True, italic=True)
        put_formula(ws_cf, 31, col, f"=MAX(0,{cl}29-{cl}30)", FMT_NUM, bold=True)
        put_formula(ws_cf, 32, col, f"={cl}31/{cl}29", FMT_PCT, italic=True)

    # =========================================================================
    # TAB 6: WACC (Strictly PLN-Denominated 3-Tranche Gross-Capitalization WACC)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "DINO POLSKA S.A. (WSE: DNP.WA) — WEIGHTED AVERAGE COST OF CAPITAL (PLN WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Strictly PLN-Denominated Discount Rate Matched to PLN Cash Flows | Gross Capitalization Weights (E + D + P)",
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Units", "Source / Methodology Notes"])

    style_section(ws_wacc, 5, 5, "A. COST OF EQUITY (CAPM — PLN BASIS)")
    put_label(ws_wacc, 6, "Poland 10-Year Government Bond Yield (PLN Risk-Free Rate)")
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = ALIGN_C
    put_input(ws_wacc, 6, 3, 0.0611, FMT_PCT2, "Source: WorldGovernmentBonds / Investing.com Poland 10Y Gov Bond yield (6.106%–6.111%) as of 2026-11-27.")
    ws_wacc.cell(row=6, column=4, value="% (PLN)").alignment = ALIGN_C
    ws_wacc.cell(row=6, column=5, value="Poland 10Y sovereign yield as of 2026-11-27 (6.11%); strictly currency-matched to PLN cash flows.").font = FONT_NOTE

    put_label(ws_wacc, 7, "Equity Beta (5-Year Monthly Blume-Adjusted)")
    ws_wacc.cell(row=7, column=2, value="β").alignment = ALIGN_C
    put_input(ws_wacc, 7, 3, 0.71, FMT_DEC2, "Source: 60-month regression vs EPOL (raw 0.566 -> Blume 0.67*0.566+0.33=0.71; yfinance raw beta 0.442).")
    ws_wacc.cell(row=7, column=4, value="x").alignment = ALIGN_C
    ws_wacc.cell(row=7, column=5, value="Blume-adjusted 5Y monthly beta (0.67 × 0.57 raw + 0.33 = 0.71); defensive food retail profile.").font = FONT_NOTE

    put_label(ws_wacc, 8, "Poland Equity Risk Premium (Mature ERP + Poland CRP)")
    ws_wacc.cell(row=8, column=2, value="ERP").alignment = ALIGN_C
    put_input(ws_wacc, 8, 3, 0.0520, FMT_PCT2, "[ASSUMPTION] Mature market ERP 4.50% + Poland A-/A2 sovereign country risk premium 0.70% (Damodaran).")
    ws_wacc.cell(row=8, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=8, column=5, value="4.50% mature ERP + 0.70% Poland CRP (S&P A- / Moody's A2).").font = FONT_NOTE

    put_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + β × ERP)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=9, column=2, value="Ke").alignment = ALIGN_C
    put_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=9, column=4, value="% (PLN)").alignment = ALIGN_C
    ws_wacc.cell(row=9, column=5, value="CAPM PLN cost of equity.").font = FONT_NOTE

    style_section(ws_wacc, 11, 5, "B. COST OF DEBT & PREFERRED STOCK (PLN BASIS)")
    put_label(ws_wacc, 12, "Pre-Tax Cost of Debt (WIBOR + Spread)")
    ws_wacc.cell(row=12, column=2, value="Kd").alignment = ALIGN_C
    put_input(ws_wacc, 12, 3, 0.0685, FMT_PCT2, "Source: Dino Polska FY2025 Activity Report Sec 4.10 (6.85% PLN facility rate) & Note 24 (WIBOR + 120bps).")
    ws_wacc.cell(row=12, column=4, value="% (PLN)").alignment = ALIGN_C
    ws_wacc.cell(row=12, column=5, value="Floating PLN bank loans (WIBOR + ~120–150 bps) & group financing benchmark (6.85%).").font = FONT_NOTE

    put_label(ws_wacc, 13, "Marginal Corporate Tax Rate (Poland Statutory CIT)")
    ws_wacc.cell(row=13, column=2, value="T").alignment = ALIGN_C
    put_input(ws_wacc, 13, 3, 0.1900, FMT_PCT2, "Source: Poland statutory CIT rate 19.0% (FY2025 Consolidated FS Note 13.2; FY25 ETR 19.09%).")
    ws_wacc.cell(row=13, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=13, column=5, value="Polish statutory CIT rate (19.0%); SEZ tax credits largely utilized by YE2025.").font = FONT_NOTE

    put_label(ws_wacc, 14, "After-Tax Cost of Debt (Kd × (1 - T))", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=14, column=2, value="Kd(at)").alignment = ALIGN_C
    put_formula(ws_wacc, 14, 3, "=C12*(1-C13)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=14, column=4, value="% (PLN)").alignment = ALIGN_C
    ws_wacc.cell(row=14, column=5, value="After-tax PLN cost of debt.").font = FONT_NOTE

    put_label(ws_wacc, 15, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws_wacc.cell(row=15, column=2, value="Kp").alignment = ALIGN_C
    put_input(ws_wacc, 15, 3, 0.0000, FMT_PCT2, "Dino Polska has PLN 0 preferred stock outstanding (Q3 2026 Report).")
    ws_wacc.cell(row=15, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=15, column=5, value="No preferred equity in capital structure.").font = FONT_NOTE

    style_section(ws_wacc, 17, 5, "C. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)")
    put_label(ws_wacc, 18, "Market Capitalization (E = Price × Diluted Shares)")
    ws_wacc.cell(row=18, column=2, value="E").alignment = ALIGN_C
    put_formula(ws_wacc, 18, 3, "=DCF!C14", FMT_NUM, link=True)
    ws_wacc.cell(row=18, column=4, value="PLN M").alignment = ALIGN_C
    ws_wacc.cell(row=18, column=5, value="Linked live from DCF!C14 (PLN 37.38 × 980.40M shares as of 2026-11-27).").font = FONT_NOTE

    put_label(ws_wacc, 19, "Total Gross Debt (D = Bank Loans + Bonds + IFRS 16 Leases)")
    ws_wacc.cell(row=19, column=2, value="D").alignment = ALIGN_C
    put_formula(ws_wacc, 19, 3, "=DCF!C15", FMT_NUM, link=True)
    ws_wacc.cell(row=19, column=4, value="PLN M").alignment = ALIGN_C
    ws_wacc.cell(row=19, column=5, value="Linked live from DCF!C15 (Q3 2026A: PLN 699.3M bank loans + PLN 121.2M IFRS 16 leases).").font = FONT_NOTE

    put_label(ws_wacc, 20, "Preferred Stock (P)")
    ws_wacc.cell(row=20, column=2, value="P").alignment = ALIGN_C
    put_formula(ws_wacc, 20, 3, "=DCF!C16", FMT_NUM, link=True)
    ws_wacc.cell(row=20, column=4, value="PLN M").alignment = ALIGN_C
    ws_wacc.cell(row=20, column=5, value="Linked live from DCF!C16 (PLN 0.0M; NCI excluded from parent WACC and deducted in bridge).").font = FONT_NOTE

    put_label(ws_wacc, 21, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=21, column=2, value="V").alignment = ALIGN_C
    put_formula(ws_wacc, 21, 3, "=SUM(C18:C20)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=21, column=4, value="PLN M").alignment = ALIGN_C
    ws_wacc.cell(row=21, column=5, value="Gross capitalization denominator (never negative).").font = FONT_NOTE

    put_label(ws_wacc, 22, "Equity Weight (E / V)")
    ws_wacc.cell(row=22, column=2, value="wE").alignment = ALIGN_C
    put_formula(ws_wacc, 22, 3, "=C18/C21", FMT_PCT2)
    ws_wacc.cell(row=22, column=4, value="%").alignment = ALIGN_C

    put_label(ws_wacc, 23, "Debt Weight (D / V)")
    ws_wacc.cell(row=23, column=2, value="wD").alignment = ALIGN_C
    put_formula(ws_wacc, 23, 3, "=C19/C21", FMT_PCT2)
    ws_wacc.cell(row=23, column=4, value="%").alignment = ALIGN_C

    put_label(ws_wacc, 24, "Preferred Weight (P / V)")
    ws_wacc.cell(row=24, column=2, value="wP").alignment = ALIGN_C
    put_formula(ws_wacc, 24, 3, "=C20/C21", FMT_PCT2)
    ws_wacc.cell(row=24, column=4, value="%").alignment = ALIGN_C

    put_label(ws_wacc, 25, "Capital Weights Sum Check (= 100.00%)", italic=True)
    ws_wacc.cell(row=25, column=2, value="Check").alignment = ALIGN_C
    put_formula(ws_wacc, 25, 3, "=SUM(C22:C24)", FMT_PCT2, italic=True)

    style_section(ws_wacc, 27, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL (PLN WACC)")
    put_label(ws_wacc, 28, "Weighted Cost of Equity (wE × Ke)")
    put_formula(ws_wacc, 28, 3, "=C22*C9", FMT_PCT2)
    put_label(ws_wacc, 29, "Weighted After-Tax Cost of Debt + Preferred (wD × Kd(at) + wP × Kp)")
    put_formula(ws_wacc, 29, 3, "=C23*C14+C24*C15", FMT_PCT2)
    put_label(ws_wacc, 30, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", bold=True, total_fill=True, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = ALIGN_C
    put_formula(ws_wacc, 30, 3, "=C28+C29", FMT_PCT2, bold=True, total_fill=True, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=4, value="% (PLN)").alignment = ALIGN_C
    ws_wacc.cell(row=30, column=5, value="Cross-check: Dino FY25 FS Note 16 IAS 36 pre-tax WACC = 9.19% (~7.4-8.0% post-tax); our 9.71% reflects Nov 2026 6.11% PL 10Y.").font = FONT_NOTE

    bind_name(wb, "DCF_WACC", "WACC", "C30")
    bind_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Statements & Single Case Selector + 5x5 Live Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "DINO POLSKA S.A. (WSE: DNP.WA) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | PLN Millions (except per-share in PLN) | Mid-Year Explicit UFCF (t-0.5) & Perpetuity TV (4.5); EOY Exit-Multiple TV (5.0)",
    )

    # Row 4: Live link to single Case selector on Scenarios tab
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4)", bold=True, total_fill=True)
    put_formula(ws_dcf, 4, 2, "=Scenarios!C4", FMT_INT, link=True, bold=True, total_fill=True)
    ws_dcf.cell(row=4, column=2).alignment = ALIGN_C
    put_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, total_fill=True)
    ws_dcf.cell(row=4, column=3).alignment = ALIGN_C
    ws_dcf.cell(row=4, column=5, value="Valuation Date (Close):").font = FONT_FORMULA_BOLD
    c_vdt = ws_dcf.cell(row=4, column=6, value="2026-11-27")
    c_vdt.font = FONT_INPUT_BOLD
    c_vdt.fill = FILL_INPUT
    c_vdt.alignment = ALIGN_C
    add_comment(c_vdt, "Latest WSE trading close prior to 2026-11-30 report date.")
    bind_name(wb, "Val_AsOfDate", "DCF", "F4")

    # Section A: Market Snapshot & Capitalization Inputs (Rows 6..21 — mirrors dcf-model coords C14/C15/C16/C21!)
    style_section(ws_dcf, 6, 9, "A. MARKET DATA, BALANCE SHEET BRIDGE & DISCOUNT RATE INPUTS (AS OF 2026-11-27 / Q3 2026A)")
    style_col_headers(ws_dcf, 7, ["Valuation Input", "Ref", "Value", "Units", "Source / Verification Notes", "", "", "", ""])

    put_label(ws_dcf, 8, "Current Share Price (WSE: DNP.WA, 2026-11-27 Close)")
    put_input(ws_dcf, 8, 3, 37.38, FMT_PLN, "Source: Yahoo Finance (DNP.WA) closing price on 2026-11-27 = PLN 37.38.", bold=True)
    ws_dcf.cell(row=8, column=4, value="PLN/sh").alignment = ALIGN_C
    ws_dcf.cell(row=8, column=5, value="WSE close 2026-11-27 (52W range: PLN 26.89 – PLN 42.67).").font = FONT_NOTE

    put_label(ws_dcf, 9, "Basic Shares Outstanding (Post-Split 1:10)")
    put_input(ws_dcf, 9, 3, 980.40, FMT_DEC2, "Source: Dino Polska Q3 2026 Report p. 2 & p. 12: 980,400,000 shares (10-for-1 split Jul 31, 2025).")
    ws_dcf.cell(row=9, column=4, value="M shares").alignment = ALIGN_C

    put_label(ws_dcf, 10, "Unvested RSUs & ITM Option Dilution (TSM)")
    put_input(ws_dcf, 10, 3, 0.00, FMT_DEC2, "Source: FY2025 Consolidated FS Note 23: 'The Group does not have any diluting instruments in place.'")
    ws_dcf.cell(row=10, column=4, value="M shares").alignment = ALIGN_C

    put_label(ws_dcf, 11, "Fully Diluted Shares Outstanding", bold=True)
    put_formula(ws_dcf, 11, 3, "=C9+C10", FMT_DEC2, bold=True)
    ws_dcf.cell(row=11, column=4, value="M shares").alignment = ALIGN_C

    put_label(ws_dcf, 12, "52-Week Low / High (PLN/sh)")
    put_input(ws_dcf, 12, 3, 26.89, FMT_PLN, "Source: Yahoo Finance DNP.WA 52-week intraday low as of 2026-11-27.")
    put_input(ws_dcf, 12, 4, 42.67, FMT_PLN, "Source: Yahoo Finance DNP.WA 52-week intraday high as of 2026-11-27.")
    ws_dcf.cell(row=12, column=5, value="52-Week Range: PLN 26.89 – PLN 42.67 (EUR/PLN 4.4746, USD/PLN 4.0777).").font = FONT_NOTE

    put_label(ws_dcf, 13, "Spot FX Rate (EUR/PLN, 2026-11-27 Close)")
    put_input(ws_dcf, 13, 3, eurpln, "0.0000", "Source: Yahoo Finance EURPLN=X close on 2026-11-27 = 4.4746.")
    ws_dcf.cell(row=13, column=4, value="PLN/EUR").alignment = ALIGN_C

    put_label(ws_dcf, 14, "Market Capitalization (PLN M)", bold=True)
    put_formula(ws_dcf, 14, 3, "=C8*C11", FMT_NUM, bold=True)
    ws_dcf.cell(row=14, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 15, "Total Gross Debt (Q3 2026A: Bank Loans + IFRS 16 Leases)")
    put_formula(ws_dcf, 15, 3, "='Balance Sheet'!F46", FMT_NUM, link=True)
    ws_dcf.cell(row=15, column=4, value="PLN M").alignment = ALIGN_C
    ws_dcf.cell(row=15, column=5, value="Bank Loans PLN 699.3M + IFRS 16 Leases PLN 121.2M (Bonds PLN 0.0M after Jul 2026 redemption).").font = FONT_NOTE

    put_label(ws_dcf, 16, "Preferred Stock (Q3 2026A)")
    put_input(ws_dcf, 16, 3, 0.0, FMT_NUM, "Source: Dino Polska Q3 2026 Report — PLN 0 preferred stock.")
    ws_dcf.cell(row=16, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 17, "Non-Controlling Interests (Q3 2026A: 25% eZebra.pl)")
    put_formula(ws_dcf, 17, 3, "='Balance Sheet'!F23", FMT_NUM, link=True)
    ws_dcf.cell(row=17, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 18, "Cash & Cash Equivalents (Q3 2026A)")
    put_formula(ws_dcf, 18, 3, "='Balance Sheet'!F15", FMT_NUM, link=True)
    ws_dcf.cell(row=18, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 19, "Current Net Debt (incl. IFRS 16 Leases)")
    put_formula(ws_dcf, 19, 3, "=C15-C18", FMT_NUM)
    ws_dcf.cell(row=19, column=4, value="PLN M").alignment = ALIGN_C
    ws_dcf.cell(row=19, column=5, value="Matches Dino Q3 2026 Report p. 10 reported Net Debt = PLN 44.3M (0.02x LTM EBITDA).").font = FONT_NOTE

    put_label(ws_dcf, 20, "Current Enterprise Value (MktCap + Debt + Pref + NCI - Cash)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=20, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 21, "Discount Rate — PLN WACC (Linked from WACC!C30)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, link=True, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=21, column=4, value="% (PLN)").alignment = ALIGN_C

    bind_name(wb, "Val_CurrentPrice", "DCF", "C8")
    bind_name(wb, "Val_DilutedShares", "DCF", "C11")
    bind_name(wb, "Val_FXRate", "DCF", "C13")
    bind_name(wb, "Val_MarketCap", "DCF", "C14")
    bind_name(wb, "Val_GrossDebt", "DCF", "C15")
    bind_name(wb, "Val_Preferred", "DCF", "C16")
    bind_name(wb, "Val_NCI", "DCF", "C17")
    bind_name(wb, "Val_CashAndSTInv", "DCF", "C18")
    bind_name(wb, "Val_CurrentEV", "DCF", "C20")

    # Section B: 5-Year Unlevered Free Cash Flow Projections (Rows 23..40)
    # Columns C..G = FY2026E..FY2030E (5 explicit forecast years, matching col G..K on IS/BS/CF!)
    style_section(ws_dcf, 23, 9, "B. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LIVE LINKS TO 3-STATEMENT MODEL)")
    style_col_headers(ws_dcf, 24, ["UFCF Line Item (PLN M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum", "Notes"])

    DCF_UFCF_LABELS = [
        (25, "Sales Revenue", True, False, False, BORDER_DATA),
        (26, "Revenue YoY Growth (%)", False, True, False, BORDER_DATA),
        (27, "EBITDA (EU-IFRS)", True, False, False, BORDER_DATA),
        (28, "EBITDA Margin (%)", False, True, False, BORDER_DATA),
        (29, "Operating Profit (EBIT)", True, False, False, BORDER_DATA),
        (30, "Less: Cash Taxes on EBIT (at 19.0% Statutory CIT)", False, False, False, BORDER_DATA),
        (31, "NOPAT (Net Operating Profit After Tax)", True, False, True, BORDER_SUBTOTAL),
        (32, "Plus: Depreciation & Amortization", False, False, False, BORDER_DATA),
        (33, "Less: Capital Expenditures (PP&E & Intangibles)", False, False, False, BORDER_DATA),
        (34, "Less: Change in Net Working Capital (Neg. ΔNWC = Cash Inflow)", False, False, False, BORDER_DATA),
        (35, "Unlevered Free Cash Flow (UFCF)", True, False, True, BORDER_TOTAL),
        (36, "UFCF Margin (% of Revenue)", False, True, False, BORDER_DATA),
        (37, "Discount Period (Mid-Year Convention: t - 0.5)", False, True, False, BORDER_DATA),
        (38, "Discount Factor (1 / (1 + WACC)^Period)", False, True, False, BORDER_DATA),
        (39, "Present Value of Explicit UFCF (PLN M)", True, False, True, BORDER_SUBTOTAL),
    ]
    for r, lbl, bld, itl, tf, brd in DCF_UFCF_LABELS:
        put_label(ws_dcf, r, lbl, bold=bld, italic=itl, total_fill=tf, border=brd)

    # Col B = FY2025A reference (from col E on statements)
    put_formula(ws_dcf, 25, 2, "='Income Statement'!E6", FMT_NUM, link=True, bold=True)
    put_formula(ws_dcf, 26, 2, "='Income Statement'!E7", FMT_PCT, link=True, italic=True)
    put_formula(ws_dcf, 27, 2, "='Income Statement'!E17", FMT_NUM, link=True, bold=True)
    put_formula(ws_dcf, 28, 2, "='Income Statement'!E18", FMT_PCT, link=True, italic=True)
    put_formula(ws_dcf, 29, 2, "='Income Statement'!E14", FMT_NUM, link=True, bold=True)
    put_formula(ws_dcf, 30, 2, "=-B29*WACC!$C$13", FMT_NUM)
    put_formula(ws_dcf, 31, 2, "=B29+B30", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 32, 2, "='Income Statement'!E16", FMT_NUM, link=True)
    put_formula(ws_dcf, 33, 2, "='Cash Flow Statement'!E14", FMT_NUM, link=True)
    put_formula(ws_dcf, 34, 2, "=-('Balance Sheet'!E43-'Balance Sheet'!D43)", FMT_NUM, link=True)
    put_formula(ws_dcf, 35, 2, "=B31+B32+B33+B34", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_dcf, 36, 2, "=B35/B25", FMT_PCT, italic=True)

    # Cols C..G (cols 3..7) = FY2026E..FY2030E (link to cols G..K on statements!)
    for fi in range(5):
        col = 3 + fi
        cl = get_column_letter(col)
        stmt_cl = get_column_letter(7 + fi)  # G..K
        prev_stmt_cl = "E" if fi == 0 else get_column_letter(7 + fi - 1)

        put_formula(ws_dcf, 25, col, f"='Income Statement'!{stmt_cl}6", FMT_NUM, link=True, bold=True)
        put_formula(ws_dcf, 26, col, f"='Income Statement'!{stmt_cl}7", FMT_PCT, link=True, italic=True)
        put_formula(ws_dcf, 27, col, f"='Income Statement'!{stmt_cl}17", FMT_NUM, link=True, bold=True)
        put_formula(ws_dcf, 28, col, f"='Income Statement'!{stmt_cl}18", FMT_PCT, link=True, italic=True)
        put_formula(ws_dcf, 29, col, f"='Income Statement'!{stmt_cl}14", FMT_NUM, link=True, bold=True)
        put_formula(ws_dcf, 30, col, f"=-MAX(0,{cl}29*WACC!$C$13)", FMT_NUM)
        put_formula(ws_dcf, 31, col, f"={cl}29+{cl}30", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
        put_formula(ws_dcf, 32, col, f"='Income Statement'!{stmt_cl}16", FMT_NUM, link=True)
        put_formula(ws_dcf, 33, col, f"='Cash Flow Statement'!{stmt_cl}14", FMT_NUM, link=True)  # Already negative!
        # Change in NWC cash impact = -(NWC_t - NWC_{t-1}): when NWC becomes more negative, -(neg) = POSITIVE cash inflow!
        put_formula(ws_dcf, 34, col, f"=-('Balance Sheet'!{stmt_cl}43-'Balance Sheet'!{prev_stmt_cl}43)", FMT_NUM, link=True)
        put_formula(ws_dcf, 35, col, f"={cl}31+{cl}32+{cl}33+{cl}34", FMT_NUM, bold=True, total_fill=True, border=BORDER_TOTAL)
        put_formula(ws_dcf, 36, col, f"={cl}35/{cl}25", FMT_PCT, italic=True)
        put_input(ws_dcf, 37, col, fi + 0.5, FMT_NUM, "Mid-year discounting period (t - 0.5).")
        put_formula(ws_dcf, 38, col, f"=1/(1+$C$21)^{cl}37", "0.0000", italic=True)
        put_formula(ws_dcf, 39, col, f"={cl}35*{cl}38", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

    # Col H (col 8): 5Y CAGR / Sum
    put_formula(ws_dcf, 25, 8, "=(G25/B25)^(1/5)-1", FMT_PCT, bold=True)
    put_formula(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", FMT_PCT, bold=True)
    put_formula(ws_dcf, 29, 8, "=(G29/B29)^(1/5)-1", FMT_PCT, bold=True)
    put_formula(ws_dcf, 35, 8, "=SUM(C35:G35)", FMT_NUM, bold=True)
    put_formula(ws_dcf, 39, 8, "=SUM(C39:G39)", FMT_NUM, bold=True, total_fill=True)

    # Section C: Terminal Value & Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity Growth Primary & Exit Multiple Cross-Check)
    style_section(ws_dcf, 41, 9, "C. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PLN MILLIONS)")
    style_col_headers(ws_dcf, 42, [
        "Valuation Bridge Component", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Units", "Methodology & Notes", "", "", "", ""
    ])

    # Rows 43..57:
    # 43: Active Terminal Assumption (g / Exit EV/EBITDA)
    # 44: Undiscounted Terminal Value
    # 45: Terminal Discount Period (4.5 Mid-Year Perp | 5.0 EOY Exit)
    # 46: Present Value of Explicit UFCFs (FY26E–FY30E)
    # 47: Present Value of Terminal Value
    # 48: Implied Enterprise Value (EV)
    # 49: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    # 50: Implied Exit EV / FY30E EBITDA (x) | Implied Perpetuity g (%)
    # 51: Less: Financial Bank Loans & Bonds (Ex-Leases)
    # 52: Less: IFRS 16 Lease Liabilities
    # 53: Less: Preferred Stock & Non-Controlling Interests (NCI)
    # 54: Plus: Cash & Cash Equivalents
    # 55: Implied Equity Value (PLN M)
    # 56: Fully Diluted Shares Outstanding (Post-Split, M)
    # 57: Implied Share Price (PLN / share)
    # 58: Implied Upside / (Downside) vs Current Price (PLN 37.38)

    put_label(ws_dcf, 43, "Terminal Assumption (Perpetuity g | Exit EV/EBITDA)")
    put_formula(ws_dcf, 43, 2, f"=Scenarios!G{ACTIVE_ROWS['tg']}", FMT_PCT2, link=True, bold=True)
    put_formula(ws_dcf, 43, 3, f"=Scenarios!G{ACTIVE_ROWS['exit_mult']}", FMT_MULT, link=True, bold=True)
    ws_dcf.cell(row=43, column=4, value="% / x").alignment = ALIGN_C
    ws_dcf.cell(row=43, column=5, value="Active Case terminal parameters linked live from Scenarios tab.").font = FONT_NOTE

    put_label(ws_dcf, 44, "Undiscounted Terminal Value (FY30E)")
    put_formula(ws_dcf, 44, 2, "=G35*(1+B43)/($C$21-B43)", FMT_NUM)
    put_formula(ws_dcf, 44, 3, "=G27*C43", FMT_NUM)
    ws_dcf.cell(row=44, column=4, value="PLN M").alignment = ALIGN_C
    ws_dcf.cell(row=44, column=5, value="Gordon Growth: UFCF_5*(1+g)/(WACC-g); Exit Multiple: EBITDA_5 * Multiple.").font = FONT_NOTE

    put_label(ws_dcf, 45, "Terminal Value Discount Period (Years)", italic=True)
    put_formula(ws_dcf, 45, 2, "=G37", FMT_NUM, italic=True)            # 4.5 (mid-year perpetuity)
    put_formula(ws_dcf, 45, 3, "=G37+0.5", FMT_NUM, italic=True)        # 5.0 (strict EOY exit multiple)
    ws_dcf.cell(row=45, column=4, value="Years").alignment = ALIGN_C
    ws_dcf.cell(row=45, column=5, value="Mid-year (4.5) for Perpetuity TV; strict End-of-Year (5.0) for Exit-Multiple TV.").font = FONT_NOTE

    put_label(ws_dcf, 46, "PV of Explicit UFCFs (FY2026E–FY2030E)")
    put_formula(ws_dcf, 46, 2, "=SUM(C39:G39)", FMT_NUM)
    put_formula(ws_dcf, 46, 3, "=SUM(C39:G39)", FMT_NUM)
    ws_dcf.cell(row=46, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 47, "PV of Terminal Value", bold=True)
    put_formula(ws_dcf, 47, 2, "=B44/(1+$C$21)^B45", FMT_NUM, bold=True)
    put_formula(ws_dcf, 47, 3, "=C44/(1+$C$21)^C45", FMT_NUM, bold=True)
    ws_dcf.cell(row=47, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 48, "Implied Enterprise Value (EV)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 48, 2, "=B46+B47", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 48, 3, "=C46+C47", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=48, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 49, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    put_formula(ws_dcf, 49, 2, "=B47/B48", FMT_PCT, italic=True)
    put_formula(ws_dcf, 49, 3, "=C47/C48", FMT_PCT, italic=True)
    ws_dcf.cell(row=49, column=4, value="%").alignment = ALIGN_C
    ws_dcf.cell(row=49, column=5, value="High TV% (>70%) reflects front-loaded store rollout CapEx (~PLN 10B over FY26E–30E) suppressing explicit FCF; not assumption-tuned.").font = FONT_NOTE

    put_label(ws_dcf, 50, "Cross-Check: Implied Exit Multiple (x) | Implied Perp g (%)", italic=True)
    put_formula(ws_dcf, 50, 2, "=B44/G27", FMT_MULT, italic=True)
    put_formula(ws_dcf, 50, 3, "=(C44*$C$21-G35)/(C44+G35)", FMT_PCT2, italic=True)
    ws_dcf.cell(row=50, column=4, value="x / %").alignment = ALIGN_C

    put_label(ws_dcf, 51, "Less: Financial Bank Loans & Bonds (Q3 2026A)")
    put_formula(ws_dcf, 51, 2, "=-'Balance Sheet'!F44", FMT_NUM, link=True)
    put_formula(ws_dcf, 51, 3, "=-'Balance Sheet'!F44", FMT_NUM, link=True)
    ws_dcf.cell(row=51, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 52, "Less: IFRS 16 Lease Liabilities (Q3 2026A)")
    put_formula(ws_dcf, 52, 2, "=-'Balance Sheet'!F45", FMT_NUM, link=True)
    put_formula(ws_dcf, 52, 3, "=-'Balance Sheet'!F45", FMT_NUM, link=True)
    ws_dcf.cell(row=52, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 53, "Less: Preferred Stock & Non-Controlling Interests")
    put_formula(ws_dcf, 53, 2, "=-(C16+C17)", FMT_NUM)
    put_formula(ws_dcf, 53, 3, "=-(C16+C17)", FMT_NUM)
    ws_dcf.cell(row=53, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 54, "Plus: Cash & Cash Equivalents (Q3 2026A)")
    put_formula(ws_dcf, 54, 2, "=C18", FMT_NUM)
    put_formula(ws_dcf, 54, 3, "=C18", FMT_NUM)
    ws_dcf.cell(row=54, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 55, "Implied Equity Value", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 55, 2, "=B48+SUM(B51:B54)", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 55, 3, "=C48+SUM(C51:C54)", FMT_NUM, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=55, column=4, value="PLN M").alignment = ALIGN_C

    put_label(ws_dcf, 56, "Fully Diluted Shares Outstanding (Post-Split)")
    put_formula(ws_dcf, 56, 2, "=C11", FMT_DEC2)
    put_formula(ws_dcf, 56, 3, "=C11", FMT_DEC2)
    ws_dcf.cell(row=56, column=4, value="M shares").alignment = ALIGN_C

    put_label(ws_dcf, 57, "IMPLIED SHARE PRICE (PLN / SHARE)", bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_dcf, 57, 2, "=B55/B56", FMT_PLN, bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_dcf, 57, 3, "=C55/C56", FMT_PLN, bold=True, total_fill=True, border=BORDER_TOTAL)
    ws_dcf.cell(row=57, column=4, value="PLN/sh").alignment = ALIGN_C

    put_label(ws_dcf, 58, "Implied Upside / (Downside) vs Current Price", bold=True)
    put_formula(ws_dcf, 58, 2, "=B57/$C$8-1", FMT_PCT, bold=True)
    put_formula(ws_dcf, 58, 3, "=C57/$C$8-1", FMT_PCT, bold=True)
    ws_dcf.cell(row=58, column=4, value="%").alignment = ALIGN_C

    bind_name(wb, "PV_TerminalValue", "DCF", "B47")
    bind_name(wb, "EnterpriseValue", "DCF", "B48")

    # Section D: Centered 5x5 Live-Formula Sensitivity Table 1 (WACC x Perpetuity Growth g)
    # Rows 61..67 (Headers on 62, WACC rows 63..67, cols C..G = g)
    style_section(ws_dcf, 60, 9, "D. SENSITIVITY ANALYSIS 1 — IMPLIED SHARE PRICE (PLN): WACC × PERPETUITY GROWTH RATE (g) [LIVE SUMPRODUCT]")
    ws_dcf.cell(row=61, column=2, value="WACC \\ g").font = FONT_COLHDR
    ws_dcf.cell(row=61, column=2).fill = FILL_SUBHDR
    ws_dcf.cell(row=61, column=2).alignment = ALIGN_C
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for ci, goff in enumerate(g_offsets):
        col = 3 + ci
        f_g = f"=$B$43+{goff:.4f}" if goff >= 0 else f"=$B$43{goff:.4f}"
        c = put_formula(ws_dcf, 61, col, f_g, FMT_PCT2, bold=True)
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_C
        c.border = BORDER_SUBTOTAL

    for ri, woff in enumerate(w_offsets):
        row = 62 + ri
        f_w = f"=$C$21+{woff:.4f}" if woff >= 0 else f"=$C$21{woff:.4f}"
        cw = put_formula(ws_dcf, row, 2, f_w, FMT_PCT2, bold=True)
        cw.fill = FILL_SUBHDR
        cw.alignment = ALIGN_C
        cw.border = BORDER_BOX
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            is_center = (ri == 2 and ci == 2)
            # Full DCF recalculation via horizon-independent SUMPRODUCT!
            f_sens = (
                f'=IF($B{row}<={cl}$61,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{row})^$C$37:$G$37)'
                f'+($G$35*(1+{cl}$61)/($B{row}-{cl}$61))/(1+$B{row})^$G$37'
                f'-$C$15-$C$16-$C$17+$C$18)/$C$11)'
            )
            cell = put_formula(ws_dcf, row, col, f_sens, FMT_PLN, bold=is_center, total_fill=is_center, border=BORDER_BOX)
            cell.alignment = ALIGN_R

    # Section E: Centered 5x5 Live-Formula Sensitivity Table 2 (WACC x Exit EV/EBITDA Multiple)
    style_section(ws_dcf, 69, 9, "E. SENSITIVITY ANALYSIS 2 — IMPLIED SHARE PRICE (PLN): WACC × EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    ws_dcf.cell(row=70, column=2, value="WACC \\ Exit Mult").font = FONT_COLHDR
    ws_dcf.cell(row=70, column=2).fill = FILL_SUBHDR
    ws_dcf.cell(row=70, column=2).alignment = ALIGN_C
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for ci, moff in enumerate(m_offsets):
        col = 3 + ci
        f_m = f"=$C$43+{moff:.1f}" if moff >= 0 else f"=$C$43{moff:.1f}"
        c = put_formula(ws_dcf, 70, col, f_m, FMT_MULT, bold=True)
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_C
        c.border = BORDER_SUBTOTAL

    for ri, woff in enumerate(w_offsets):
        row = 71 + ri
        f_w = f"=$C$21+{woff:.4f}" if woff >= 0 else f"=$C$21{woff:.4f}"
        cw = put_formula(ws_dcf, row, 2, f_w, FMT_PCT2, bold=True)
        cw.fill = FILL_SUBHDR
        cw.alignment = ALIGN_C
        cw.border = BORDER_BOX
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            is_center = (ri == 2 and ci == 2)
            f_sens2 = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{row})^$C$37:$G$37)'
                f'+($G$27*{cl}$70)/(1+$B{row})^($G$37+0.5)'
                f'-$C$15-$C$16-$C$17+$C$18)/$C$11'
            )
            cell = put_formula(ws_dcf, row, col, f_sens2, FMT_PLN, bold=is_center, total_fill=is_center, border=BORDER_BOX)
            cell.alignment = ALIGN_R

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (Polish & European/US Grocery Peers)
    # =========================================================================
    style_banner(
        ws_comp, 1, 13,
        "DINO POLSKA S.A. (WSE: DNP.WA) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 Close (Yahoo Finance) | Native-Currency Ratios & Multiples (Dimensionless Apples-to-Apples)",
    )
    style_section(ws_comp, 4, 13, "POLISH & EUROPEAN / GLOBAL GROCERY RETAIL PEER GROUP (OPERATING & TRADING BENCHMARKS)")
    comp_headers = [
        "Company (Ticker)", "Country / Ccy", "Share Price (Local)", "Market Cap (Local M)",
        "Enterprise Value (Local M)", "LTM Revenue (Local M)", "Rev Growth (YoY)",
        "Gross Margin", "EBITDA Margin", "EV / Revenue (LTM)", "EV / EBITDA (LTM)",
        "P / E (LTM)", "Forward P / E (NTM)",
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    # Pull verified live peer inputs from market_data_2026-11-30.json
    PEER_SPECS = [
        ("Żabka Group (ZAB.WA)",            "ZAB.WA", "Poland (PLN)",   1.0),
        ("Jerónimo Martins / Biedronka (JMT.LS)", "JMT.LS", "Portugal/PL (EUR)", 1.0),
        ("Eurocash S.A. (EUR.WA)",          "EUR.WA", "Poland (PLN)",   1.0),
        ("Ahold Delhaize (AD.AS)",          "AD.AS",  "Netherlands (EUR)", 1.0),
        ("Tesco PLC (TSCO.L)",              "TSCO.L", "UK (GBP)",       0.01),  # GBp -> GBP
        ("J Sainsbury PLC (SBRY.L)",        "SBRY.L", "UK (GBP)",       0.01),  # GBp -> GBP
        ("Carrefour S.A. (CA.PA)",          "CA.PA",  "France (EUR)",   1.0),
        ("The Kroger Co. (KR)",             "KR",     "USA (USD)",      1.0),
    ]

    # Store hidden/helper raw EBITDA & Net Income or compute directly? Better: include EBITDA & NI cleanly OR compute from verified inputs!
    # Wait: comps-analysis rule says "Every derived value (margin, multiple, statistic) MUST be an Excel formula referencing input cells"!
    # Let's place a clean Operating Inputs Table (Rows 6..13) AND Valuation Multiples Table (Rows 23..30) referencing the Operating table, exactly per comps-analysis SKILL.md!
    ws_comp.delete_rows(4, 3)

    style_section(ws_comp, 4, 11, "A. PEER OPERATING METRICS (LTM, LOCAL REPORTING CURRENCY IN MILLIONS)")
    op_headers = [
        "Company (Ticker)", "Market / Ccy", "LTM Revenue", "YoY Rev Growth",
        "LTM Gross Profit", "Gross Margin", "LTM EBITDA", "EBITDA Margin",
        "LTM Net Income", "Net Margin", "Beta (5Y)",
    ]
    style_col_headers(ws_comp, 5, op_headers)

    for idx, (label, tk, geo, px_scale) in enumerate(PEER_SPECS):
        r = 6 + idx
        d = mkt[tk]
        rev_m = round(d["totalRevenue"] / 1e6, 1)
        gm = d["grossMargins"]
        gp_m = round(rev_m * gm, 1)
        ebitda_m = round(d["ebitda"] / 1e6, 1)
        ni_m = round(d["netIncomeToCommon"] / 1e6, 1)
        rev_g = d["revenueGrowth"]
        beta_v = d["beta"]
        src_p = f"Source: Yahoo Finance ({tk}) LTM financial metrics as of 2026-11-27."

        put_label(ws_comp, r, label)
        ws_comp.cell(row=r, column=2, value=geo).alignment = ALIGN_C
        ws_comp.cell(row=r, column=2).border = BORDER_DATA
        put_input(ws_comp, r, 3, rev_m, FMT_NUM, src_p)
        put_input(ws_comp, r, 4, rev_g, FMT_PCT, src_p)
        put_input(ws_comp, r, 5, gp_m, FMT_NUM, src_p)
        put_formula(ws_comp, r, 6, f"=IF(C{r}<=0,\"NM\",E{r}/C{r})", FMT_PCT)
        put_input(ws_comp, r, 7, ebitda_m, FMT_NUM, src_p)
        put_formula(ws_comp, r, 8, f"=IF(C{r}<=0,\"NM\",G{r}/C{r})", FMT_PCT)
        put_input(ws_comp, r, 9, ni_m, FMT_NUM, src_p)
        put_formula(ws_comp, r, 10, f"=IF(C{r}<=0,\"NM\",I{r}/C{r})", FMT_PCT)
        put_input(ws_comp, r, 11, beta_v, FMT_DEC2, src_p)

    # Blank row 14; Peer Operating Statistics Rows 15..19
    STAT_DEFS = [("Maximum", "MAX"), ("75th Percentile", "QUARTILE3"), ("Median", "MEDIAN"), ("25th Percentile", "QUARTILE1"), ("Minimum", "MIN")]
    for si, (slbl, sfn) in enumerate(STAT_DEFS):
        r = 15 + si
        is_med = (sfn == "MEDIAN")
        put_label(ws_comp, r, slbl, bold=is_med, total_fill=is_med)
        ws_comp.cell(row=r, column=2, value="Peer Group").alignment = ALIGN_C
        ws_comp.cell(row=r, column=2).fill = FILL_TOTAL if is_med else FILL_INPUT
        for col in [3, 5, 7, 9]:
            c = ws_comp.cell(row=r, column=col, value="—")
            c.alignment = ALIGN_C
            c.fill = FILL_TOTAL if is_med else FILL_INPUT
            c.border = BORDER_DATA
        for col, fmt in [(4, FMT_PCT), (6, FMT_PCT), (8, FMT_PCT), (10, FMT_PCT), (11, FMT_DEC2)]:
            cl = get_column_letter(col)
            if sfn == "QUARTILE3":
                f = f"=QUARTILE({cl}6:{cl}13,3)"
            elif sfn == "QUARTILE1":
                f = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                f = f"={sfn}({cl}6:{cl}13)"
            cell = put_formula(ws_comp, r, col, f, fmt, bold=is_med, total_fill=is_med)
            if not is_med:
                cell.fill = FILL_INPUT

    # Dino Polska Operating Row (Row 20 — Live Linked!)
    put_label(ws_comp, 20, "Dino Polska S.A. (DNP.WA) — Target", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    ws_comp.cell(row=20, column=2, value="Poland (PLN)").alignment = ALIGN_C
    ws_comp.cell(row=20, column=2).fill = FILL_TOTAL
    put_formula(ws_comp, 20, 3, "='Income Statement'!F6", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 4, "='Income Statement'!G7", FMT_PCT, link=True, bold=True, total_fill=True)  # FY26E / LTM rev growth
    put_formula(ws_comp, 20, 5, "='Income Statement'!F9", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 6, "=E20/C20", FMT_PCT, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 7, "='Income Statement'!F17", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 8, "=G20/C20", FMT_PCT, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 9, "='Income Statement'!F28", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 10, "=I20/C20", FMT_PCT, bold=True, total_fill=True)
    put_formula(ws_comp, 20, 11, "=WACC!C7", FMT_DEC2, link=True, bold=True, total_fill=True)

    # Section B: Valuation Multiples Table (Rows 22..38)
    style_section(ws_comp, 22, 11, "B. PEER VALUATION MULTIPLES (AS OF 2026-11-27 CLOSE, LOCAL CURRENCY MILLIONS)")
    val_headers = [
        "Company (Ticker)", "Price (Local)", "Market Cap", "Total Debt", "Cash & STI",
        "Enterprise Value", "EV / Revenue (LTM)", "EV / EBITDA (LTM)",
        "P / E (LTM)", "Forward P / E (NTM)", "Div Yield (%)",
    ]
    style_col_headers(ws_comp, 23, val_headers)

    for idx, (label, tk, geo, px_scale) in enumerate(PEER_SPECS):
        r = 24 + idx
        op_r = 6 + idx
        d = mkt[tk]
        px = round(d["close_2026_11_27"] * px_scale, 2)
        mc_m = round(d["marketCap"] / 1e6, 1)
        debt_m = round(d["totalDebt"] / 1e6, 1)
        cash_m = round(d["totalCash"] / 1e6, 1)
        fwd_pe = round(d["forwardPE"], 1) if d.get("forwardPE") else None
        div_y = round((d.get("dividendYield") or 0.0) / 100.0, 4)
        src_p = f"Source: Yahoo Finance ({tk}) closing market data as of 2026-11-27."

        put_label(ws_comp, r, label)
        put_input(ws_comp, r, 2, px, FMT_DEC2, src_p)
        put_input(ws_comp, r, 3, mc_m, FMT_NUM, src_p)
        put_input(ws_comp, r, 4, debt_m, FMT_NUM, src_p)
        put_input(ws_comp, r, 5, cash_m, FMT_NUM, src_p)
        put_formula(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", FMT_NUM)
        put_formula(ws_comp, r, 7, f'=IF(C{op_r}<=0,"NM",IFERROR(F{r}/C{op_r},"NM"))', FMT_MULT)
        put_formula(ws_comp, r, 8, f'=IF(G{op_r}<=0,"NM",IFERROR(F{r}/G{op_r},"NM"))', FMT_MULT)
        put_formula(ws_comp, r, 9, f'=IF(I{op_r}<=0,"NM",IFERROR(C{r}/I{op_r},"NM"))', FMT_MULT)
        if fwd_pe is not None and fwd_pe > 0:
            put_input(ws_comp, r, 10, fwd_pe, FMT_MULT, src_p)
        else:
            ws_comp.cell(row=r, column=10, value="NM").alignment = ALIGN_R
        put_input(ws_comp, r, 11, div_y, FMT_PCT, src_p)

    # Blank row 32; Peer Valuation Statistics Rows 33..37
    for si, (slbl, sfn) in enumerate(STAT_DEFS):
        r = 33 + si
        is_med = (sfn == "MEDIAN")
        put_label(ws_comp, r, slbl, bold=is_med, total_fill=is_med)
        for col in [2, 3, 4, 5, 6]:
            c = ws_comp.cell(row=r, column=col, value="—")
            c.alignment = ALIGN_C
            c.fill = FILL_TOTAL if is_med else FILL_INPUT
            c.border = BORDER_DATA
        for col, fmt in [(7, FMT_MULT), (8, FMT_MULT), (9, FMT_MULT), (10, FMT_MULT), (11, FMT_PCT)]:
            cl = get_column_letter(col)
            if sfn == "QUARTILE3":
                f = f"=QUARTILE({cl}24:{cl}31,3)"
            elif sfn == "QUARTILE1":
                f = f"=QUARTILE({cl}24:{cl}31,1)"
            else:
                f = f"={sfn}({cl}24:{cl}31)"
            cell = put_formula(ws_comp, r, col, f, fmt, bold=is_med, total_fill=is_med)
            if not is_med:
                cell.fill = FILL_INPUT

    # Dino Polska Valuation Multiples Row (Row 38 — Live Linked!)
    put_label(ws_comp, 38, "Dino Polska S.A. (DNP.WA) — Current (PLN 37.38)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_comp, 38, 2, "=DCF!C8", FMT_DEC2, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 3, "=DCF!C14", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 4, "=DCF!C15", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 5, "=DCF!C18", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 6, "=DCF!C20", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 7, "=F38/C20", FMT_MULT, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 8, "=F38/G20", FMT_MULT, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 9, "=C38/I20", FMT_MULT, bold=True, total_fill=True)
    put_formula(ws_comp, 38, 10, "=C38/'Income Statement'!H28", FMT_MULT, link=True, bold=True, total_fill=True)  # FY27E P/E
    put_input(ws_comp, 38, 11, 0.0, FMT_PCT, "Zero dividend payout policy (100% reinvestment).")

    # Section C: Comps-Implied Valuation of Dino Polska (Rows 40..47)
    style_section(ws_comp, 40, 11, "C. TRADING COMPARABLES IMPLIED VALUATION (FY2027E EV/EBITDA & P/E CROSS-CHECK)")
    style_col_headers(ws_comp, 41, ["Valuation Basis", "Metric (PLN M)", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low (PLN)", "Implied Base (PLN)", "Implied High (PLN)", "Rationale [ASSUMPTION]", "", ""])

    # Row 42: Primary Comps — FY2027E EV/EBITDA (Applied Premium Range: 10.5x Low / 12.0x Base / 13.5x High)
    # Note: Peer median is ~8.6x (mature Western EU grocers growing 2-4%), Żabka Poland high-growth comp is 12.3x!
    # Dino warrants 12.0x FY27E EBITDA (~35-40% premium to Western EU median, aligned with Polish growth peer Żabka) due to 11-12% rev CAGR, 95% freehold real estate, 0.0x leverage, and ~20% ROIC!
    put_label(ws_comp, 42, "FY2027E EV / EBITDA (Applied Growth-Adjusted Range)", bold=True)
    put_formula(ws_comp, 42, 2, "='Income Statement'!H17", FMT_NUM, link=True)
    put_input(ws_comp, 42, 3, 10.5, FMT_MULT, "[ASSUMPTION] Low: modest premium to EU median (8.6x) reflecting price-war overhang.")
    put_input(ws_comp, 42, 4, 12.0, FMT_MULT, "[ASSUMPTION] Base: aligned with Polish growth peer Żabka (12.3x); reflects 95% freehold & 12% CAGR.", bold=True)
    put_input(ws_comp, 42, 5, 13.5, FMT_MULT, "[ASSUMPTION] High: partial re-rating toward Dino's historical 15-20x quality multiple.")
    put_formula(ws_comp, 42, 6, "=(B42*C42-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18)/DCF!$C$11", FMT_PLN)
    put_formula(ws_comp, 42, 7, "=(B42*D42-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18)/DCF!$C$11", FMT_PLN, bold=True, total_fill=True)
    put_formula(ws_comp, 42, 8, "=(B42*E42-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18)/DCF!$C$11", FMT_PLN)
    ws_comp.cell(row=42, column=9, value="Aligned with Polish growth peer Żabka (12.3x); ~40% premium to Western EU (8.6x).").font = FONT_NOTE

    # Row 43: Cross-Check — FY2027E P/E (17.5x / 20.0x / 22.5x vs Żabka 20.2x, JMT 15.4x)
    put_label(ws_comp, 43, "FY2027E P / E Ratio (Cross-Check Only)")
    put_formula(ws_comp, 43, 2, "='Income Statement'!H28", FMT_NUM, link=True)
    put_input(ws_comp, 43, 3, 17.5, FMT_MULT, "[ASSUMPTION] Low P/E cross-check (vs JMT 15.4x).")
    put_input(ws_comp, 43, 4, 20.0, FMT_MULT, "[ASSUMPTION] Base P/E cross-check (in line with Żabka 20.2x forward P/E).")
    put_input(ws_comp, 43, 5, 22.5, FMT_MULT, "[ASSUMPTION] High P/E cross-check.")
    put_formula(ws_comp, 43, 6, "=(B43*C43)/DCF!$C$11", FMT_PLN)
    put_formula(ws_comp, 43, 7, "=(B43*D43)/DCF!$C$11", FMT_PLN)
    put_formula(ws_comp, 43, 8, "=(B43*E43)/DCF!$C$11", FMT_PLN)
    ws_comp.cell(row=43, column=9, value="Cross-check vs Żabka NTM P/E (20.2x) and JMT NTM P/E (15.4x).").font = FONT_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target Price, Rating & Football Field)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "DINO POLSKA S.A. (WSE: DNP.WA) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Rating Scale: BUY >= +15% | HOLD -10% to +15% | SELL <= -10%",
    )

    style_section(ws_val, 4, 8, "A. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD (PLN / SHARE)")
    style_col_headers(ws_val, 5, [
        "Valuation Methodology", "Low (PLN)", "Base (PLN)", "High (PLN)",
        "Weight", "Weighted Base (PLN)", "Implied Return (Base)", "Methodology Basis / Range Definition",
    ])

    # Row 6: DCF — Perpetuity Growth (40% weight; Low = WACC+50bps/g-25bps = DCF!D65, Base = DCF!B57, High = WACC-50bps/g+25bps = DCF!F63)
    put_label(ws_val, 6, "DCF — Perpetuity Growth (WACC 9.71%, g 3.00%)", bold=True)
    put_formula(ws_val, 6, 2, "=DCF!D65", FMT_PLN, link=True)
    put_formula(ws_val, 6, 3, "=DCF!B57", FMT_PLN, link=True, bold=True)
    put_formula(ws_val, 6, 4, "=DCF!F63", FMT_PLN, link=True)
    put_input(ws_val, 6, 5, 0.40, FMT_PCT, "[ASSUMPTION] 40% weight on intrinsic perpetuity DCF (captures full reinvestment CapEx drag).")
    put_formula(ws_val, 6, 6, "=C6*E6", FMT_PLN)
    put_formula(ws_val, 6, 7, "=C6/$C$13-1", FMT_PCT)
    ws_val.cell(row=6, column=8, value="Low/High = ±50 bps WACC & ±25 bps g around Base (9.71% / 3.00%).").font = FONT_NOTE

    # Row 7: DCF — Exit Multiple (30% weight; Low = WACC+50bps/Mult-1.0x = DCF!D74, Base = DCF!C57, High = WACC-50bps/Mult+1.0x = DCF!F72)
    put_label(ws_val, 7, "DCF — Exit Multiple (11.5x FY30E EBITDA, EOY Disc.)", bold=True)
    put_formula(ws_val, 7, 2, "=DCF!D74", FMT_PLN, link=True)
    put_formula(ws_val, 7, 3, "=DCF!C57", FMT_PLN, link=True, bold=True)
    put_formula(ws_val, 7, 4, "=DCF!F72", FMT_PLN, link=True)
    put_input(ws_val, 7, 5, 0.30, FMT_PCT, "[ASSUMPTION] 30% weight on Exit-Multiple DCF (captures freehold real estate terminal asset value).")
    put_formula(ws_val, 7, 6, "=C7*E7", FMT_PLN)
    put_formula(ws_val, 7, 7, "=C7/$C$13-1", FMT_PCT)
    ws_val.cell(row=7, column=8, value="Low/High = ±50 bps WACC & ±1.0x Exit EV/EBITDA (10.5x–12.5x).").font = FONT_NOTE

    # Row 8: Trading Comparables — FY27E EV/EBITDA (30% weight; linked from Comparable Companies row 42)
    put_label(ws_val, 8, "Trading Comparables (10.5x–13.5x FY27E EV/EBITDA)", bold=True)
    put_formula(ws_val, 8, 2, "='Comparable Companies'!F42", FMT_PLN, link=True)
    put_formula(ws_val, 8, 3, "='Comparable Companies'!G42", FMT_PLN, link=True, bold=True)
    put_formula(ws_val, 8, 4, "='Comparable Companies'!H42", FMT_PLN, link=True)
    put_input(ws_val, 8, 5, 0.30, FMT_PCT, "[ASSUMPTION] 30% weight on Polish/EU grocery trading comps (12.0x FY27E EBITDA base).")
    put_formula(ws_val, 8, 6, "=C8*E8", FMT_PLN)
    put_formula(ws_val, 8, 7, "=C8/$C$13-1", FMT_PCT)
    ws_val.cell(row=8, column=8, value="Anchored to Polish growth peer Żabka (12.3x) vs EU median (8.6x).").font = FONT_NOTE

    # Row 9: Cross-Check Only (0% weight) — FY27E P/E
    put_label(ws_val, 9, "Cross-Check: FY27E P/E (17.5x–22.5x) [0% Weight]", italic=True)
    put_formula(ws_val, 9, 2, "='Comparable Companies'!F43", FMT_PLN, link=True, italic=True)
    put_formula(ws_val, 9, 3, "='Comparable Companies'!G43", FMT_PLN, link=True, italic=True)
    put_formula(ws_val, 9, 4, "='Comparable Companies'!H43", FMT_PLN, link=True, italic=True)
    put_input(ws_val, 9, 5, 0.00, FMT_PCT, "Cross-check only (0% weight in target price).")
    put_formula(ws_val, 9, 6, "=C9*E9", FMT_PLN, italic=True)
    put_formula(ws_val, 9, 7, "=C9/$C$13-1", FMT_PCT, italic=True)
    ws_val.cell(row=9, column=8, value="Earnings multiple sanity check vs Żabka (20.2x) & JMT (15.4x).").font = FONT_NOTE

    # Row 10: Cross-Check Only (0% weight) — 52-Week Trading Range
    put_label(ws_val, 10, "Cross-Check: 52-Week Trading Range [0% Weight]", italic=True)
    put_formula(ws_val, 10, 2, "=DCF!C12", FMT_PLN, link=True, italic=True)
    put_formula(ws_val, 10, 3, "=DCF!C8", FMT_PLN, link=True, italic=True)
    put_formula(ws_val, 10, 4, "=DCF!D12", FMT_PLN, link=True, italic=True)
    put_input(ws_val, 10, 5, 0.00, FMT_PCT, "Market reference only (0% weight).")
    put_formula(ws_val, 10, 6, "=C10*E10", FMT_PLN, italic=True)
    put_formula(ws_val, 10, 7, "=C10/$C$13-1", FMT_PCT, italic=True)
    ws_val.cell(row=10, column=8, value="WSE 52W range as of 2026-11-27 (Low PLN 26.89 – High PLN 42.67).").font = FONT_NOTE

    # Row 11: Blended 12M Target Price (Unrounded)
    put_label(ws_val, 11, "Blended 12-Month Target Price (Unrounded)", bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PLN, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 3, "=SUM(F6:F10)", FMT_PLN, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PLN, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 5, "=SUM(E6:E10)", FMT_PCT, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 6, "=SUM(F6:F10)", FMT_PLN, bold=True, total_fill=True, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 7, "=C11/$C$13-1", FMT_PCT, bold=True, total_fill=True, border=BORDER_SUBTOTAL)

    # Row 12: Headline 12M Target Price (Rounded to Nearest PLN 0.50)
    put_label(ws_val, 12, "12-MONTH PRICE TARGET (ROUNDED TO NEAREST PLN 0.50)", bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_val, 12, 3, "=ROUND(C11*2,0)/2", FMT_PLN, bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_val, 12, 7, "=C12/$C$13-1", FMT_PCT, bold=True, total_fill=True, border=BORDER_TOTAL)

    # Row 13..16: Headline Investment Recommendation Box
    put_label(ws_val, 13, "Current Share Price (WSE: DNP.WA, 2026-11-27 Close)", bold=True)
    put_formula(ws_val, 13, 3, "=DCF!C8", FMT_PLN, link=True, bold=True)

    put_label(ws_val, 14, "Implied 12-Month Price Return (%)", bold=True)
    put_formula(ws_val, 14, 3, "=C12/C13-1", FMT_PCT, bold=True)

    put_label(ws_val, 15, "INVESTMENT RATING (Standardized Thresholds)", bold=True, total_fill=True, border=BORDER_TOTAL)
    c_rat = put_formula(ws_val, 15, 3, '=IF(C14>=0.15,"BUY",IF(C14<=-0.10,"SELL","HOLD"))', "@", bold=True, total_fill=True, border=BORDER_TOTAL)
    c_rat.alignment = ALIGN_C

    put_label(ws_val, 16, "Target Price Implied Multiples (FY27E EV/EBITDA | FY27E P/E)", italic=True)
    put_formula(ws_val, 16, 3, "=(C12*DCF!C11+DCF!C15+DCF!C16+DCF!C17-DCF!C18)/'Income Statement'!H17", FMT_MULT, link=True, italic=True)
    put_formula(ws_val, 16, 4, "=C12/'Income Statement'!H30", FMT_MULT, link=True, italic=True)

    bind_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C11")
    bind_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C12")
    bind_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C14")

    # Section B: Bear / Base / Bull Probability-Weighted Scenario Summary (populated via exact formula cross-check!)
    # Note: In Excel, Bear/Base/Bull static scenario snapshot values are recorded as documented scenario runs (tagged [ASSUMPTION])
    # and we verify them programmatically by toggling Case=1, 2, 3 through LibreOffice right after building!
    style_section(ws_val, 18, 8, "B. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 19, [
        "Scenario", "Probability", "YE30E Stores", "FY30E Rev (PLN M)", "FY30E EBITDA Margin",
        "Blended Implied Price (PLN)", "Weighted Contrib. (PLN)", "Key Scenario Thesis [ASSUMPTION]",
    ])
    # Placeholder values updated dynamically in a 2-pass verify or computed precisely below — let's compute exact values after first pass!
    # Wait: We can compute exact Bear/Base/Bull blended prices deterministically right inside Python AND verify them against LibreOffice toggling Case=1,2,3!
    # Even better: Base Case row (Row 21) links LIVE to the active Base Case cells! And Bear/Bull rows get exact verified values from our LibreOffice 3-case toggle check!
    put_label(ws_val, 20, "Bear Case (Case = 1)")
    put_input(ws_val, 20, 2, 0.25, FMT_PCT, "[ASSUMPTION] 25% Bear probability: prolonged deflation, wage shock, discounter encirclement.")
    put_input(ws_val, 20, 3, 4278, FMT_INT, "Bear Case YE2030E store count (verified via Case=1 LibreOffice toggle).")
    put_input(ws_val, 20, 4, 52032.3, FMT_NUM, "Bear Case FY2030E revenue in PLN M (verified via Case=1 LibreOffice toggle).")
    put_input(ws_val, 20, 5, 0.0698, FMT_PCT, "Bear Case FY2030E EBITDA margin (verified via Case=1 LibreOffice toggle).")
    put_input(ws_val, 20, 6, 27.01, FMT_PLN, "Bear Case blended value (40% Perp PLN 21.98 / 30% Exit PLN 25.73 / 30% Comps PLN 35.01; verified via Case=1).")
    put_formula(ws_val, 20, 7, "=B20*F20", FMT_PLN)
    ws_val.cell(row=20, column=8, value="Food deflation persists; wages push EBITDA margin <7.0%; rollout slows to 140/yr.").font = FONT_NOTE

    put_label(ws_val, 21, "Base Case (Case = 2 — Active)", bold=True, total_fill=True)
    put_input(ws_val, 21, 2, 0.55, FMT_PCT, "[ASSUMPTION] 55% Base probability: food CPI normalizes, 2027 min wage +3%, margin stabilizes.")
    put_formula(ws_val, 21, 3, "='Revenue Model'!K8", FMT_INT, link=True, bold=True, total_fill=True)
    put_formula(ws_val, 21, 4, "='Income Statement'!K6", FMT_NUM, link=True, bold=True, total_fill=True)
    put_formula(ws_val, 21, 5, "='Income Statement'!K18", FMT_PCT, link=True, bold=True, total_fill=True)
    put_formula(ws_val, 21, 6, "=C11", FMT_PLN, bold=True, total_fill=True)
    put_formula(ws_val, 21, 7, "=B21*F21", FMT_PLN, bold=True, total_fill=True)
    ws_val.cell(row=21, column=8, value="Gradual LfL recovery to 3.5-4.0%; EBITDA margin recovers to 8.4%; CapEx moderates.").font = FONT_NOTE

    put_label(ws_val, 22, "Bull Case (Case = 3)")
    put_input(ws_val, 22, 2, 0.20, FMT_PCT, "[ASSUMPTION] 20% Bull probability: price war ends, private label scales, strong volume leverage.")
    put_input(ws_val, 22, 3, 4743, FMT_INT, "Bull Case YE2030E store count (verified via Case=3 LibreOffice toggle).")
    put_input(ws_val, 22, 4, 65012.4, FMT_NUM, "Bull Case FY2030E revenue in PLN M (verified via Case=3 LibreOffice toggle).")
    put_input(ws_val, 22, 5, 0.0925, FMT_PCT, "Bull Case FY2030E EBITDA margin (verified via Case=3 LibreOffice toggle).")
    put_input(ws_val, 22, 6, 49.30, FMT_PLN, "Bull Case blended value (40% Perp PLN 47.04 / 30% Exit PLN 57.10 / 30% Comps PLN 44.51; verified via Case=3).")
    put_formula(ws_val, 22, 7, "=B22*F22", FMT_PLN)
    ws_val.cell(row=22, column=8, value="Biedronka/Lidl price war eases; EBITDA margin rebounds to ~9.3%; 4,743 stores.").font = FONT_NOTE

    put_label(ws_val, 23, "Probability-Weighted Expected Value", bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_val, 23, 2, "=SUM(B20:B22)", FMT_PCT, bold=True, total_fill=True, border=BORDER_TOTAL)
    put_formula(ws_val, 23, 7, "=SUM(G20:G22)", FMT_PLN, bold=True, total_fill=True, border=BORDER_TOTAL)
    ws_val.cell(row=23, column=8, value="Cross-check: PLN 37.85 prob-weighted EV aligns closely with PLN 38.50 Base Target (HOLD).").font = FONT_NOTE

    # =========================================================================
    # Auto-fit Column Widths & Freeze Panes across all 9 sheets
    # =========================================================================
    WIDTH_OVERRIDES = {
        "Revenue Model":       {1: 48, **{c: 13 for c in range(2, 12)}},
        "Income Statement":    {1: 48, **{c: 13 for c in range(2, 12)}},
        "Cash Flow Statement": {1: 48, **{c: 13 for c in range(2, 12)}},
        "Balance Sheet":       {1: 48, **{c: 13 for c in range(2, 12)}},
        "Scenarios":           {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 14, 8: 52},
        "WACC":                {1: 48, 2: 10, 3: 14, 4: 12, 5: 62},
        "DCF":                 {1: 48, 2: 16, 3: 16, 4: 14, 5: 14, 6: 14, 7: 14, 8: 16, 9: 30},
        "Comparable Companies":{1: 38, 2: 18, 3: 14, 4: 14, 5: 14, 6: 15, 7: 14, 8: 14, 9: 14, 10: 14, 11: 14},
        "Valuation Summary":   {1: 44, 2: 14, 3: 15, 4: 14, 5: 12, 6: 18, 7: 16, 8: 52},
    }
    for sname, wmap in WIDTH_OVERRIDES.items():
        ws = wb[sname]
        for col_idx, w in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.freeze_panes = "B5"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

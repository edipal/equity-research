#!/usr/bin/env python3
"""
Costco Wholesale Corporation (NASDAQ: COST)
Integrated 9-Tab Financial & Valuation Model Generator (Tasks 2 & 3)
As of: 2026-11-28 (Market Close: 2026-11-27 = $1,097.81, ex-$30 special dividend)

Primary Sources:
- FY2026 Form 10-K (52 weeks ended Aug 30, 2026; filed Oct 7, 2026)
- FY2024 Form 10-K (FY2022-FY2024 historicals; filed Oct 9, 2024)
- Form 8-K (Nov 10, 2026): $30/sh special cash dividend (~$13.3B) & $4B repurchase program
- Q4 FY2026 Earnings Release & Call (Sept 24, 2026): FY27E 33 openings (5 relocations), ~$7.5B CapEx
- Yahoo Finance (yfinance) as of Nov 27, 2026: Share price, peer comps, beta, 10Y Treasury (^TNX)
"""

from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/COST/models/COST_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# INSTITUTIONAL STYLING PALETTE (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HEADER = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LABEL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_OUTPUT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(style="thin", color="BFBFBF")
THIN_DARK = Side(style="thin", color="000000")
DOUBLE_DARK = Side(style="double", color="000000")

BORDER_HEADER = Border(top=THIN_DARK, bottom=THIN_DARK, left=THIN, right=THIN)
BORDER_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK)
BORDER_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
BORDER_BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

FMT_CURR = '$#,##0;($#,##0);"-"'
FMT_CURR_DEC = '$#,##0.0;($#,##0.0);"-"'
FMT_PRICE = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_DEC1 = '#,##0.0;(#,##0.0);"-"'
FMT_DEC2 = '#,##0.00;(#,##0.00);"-"'

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")


def style_banner(ws, row, max_col, text):
    ws.cell(row=row, column=1, value=text)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = F_BANNER
        cell.alignment = ALIGN_L if c == 1 else ALIGN_C
    ws.row_dimensions[row].height = 22


def style_title(ws, max_col, title, subtitle):
    ws.cell(row=1, column=1, value=title)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = FILL_NAVY
        cell.font = F_TITLE
        cell.alignment = ALIGN_L if c == 1 else ALIGN_C
    ws.row_dimensions[1].height = 26
    ws.cell(row=2, column=1, value=subtitle).font = F_SUBTITLE
    ws.row_dimensions[2].height = 18


def style_col_headers(ws, row, headers, start_col=1):
    for idx, text in enumerate(headers):
        c = start_col + idx
        cell = ws.cell(row=row, column=c, value=text)
        cell.fill = FILL_HEADER
        cell.font = F_HEADER
        cell.border = BORDER_HEADER
        cell.alignment = ALIGN_L if idx == 0 else ALIGN_C
    ws.row_dimensions[row].height = 20


def put_input(ws, row, col, val, num_fmt=FMT_CURR, comment_text=None, bold=False, fill=FILL_INPUT):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = F_INPUT_BOLD if bold else F_INPUT
    if fill:
        cell.fill = fill
    if num_fmt:
        cell.number_format = num_fmt
    cell.alignment = ALIGN_R
    if comment_text:
        cell.comment = Comment(comment_text, "EquityResearchHarness")
    return cell


def put_formula(ws, row, col, formula, num_fmt=FMT_CURR, bold=False, is_link=False, fill=None, border=None):
    cell = ws.cell(row=row, column=col, value=formula)
    if is_link:
        cell.font = F_LINK_BOLD if bold else F_LINK
    else:
        cell.font = F_FORMULA_BOLD if bold else F_FORMULA
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if num_fmt:
        cell.number_format = num_fmt
    cell.alignment = ALIGN_R
    return cell


def put_label(ws, row, col, text, bold=False, fill=None, border=None, indent=0):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = F_LABEL_BOLD if bold else F_LABEL
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def auto_fit(ws, col_widths):
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.views.sheetView[0].showGridLines = True


# ---------------------------------------------------------------------------
# HISTORICAL ACTUALS (FY2022A - FY2026A) — VERIFIED SEC EDGAR 10-K FILINGS
# Units: $ Millions (except shares in millions, EPS/prices in $, counts in units/000s)
# ---------------------------------------------------------------------------
HIST_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A"]
PROJ_YEARS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
ALL_YEARS = HIST_YEARS + PROJ_YEARS  # Columns C (3) .. L (12)

# Revenue Model Historicals (FY24 & FY26 10-K Note 11 & Item 1/2)
H_FOODS = [85629, 96175, 101463, 109564, 116788]
H_NONFOODS = [61100, 60865, 63973, 71190, 77375]
H_FRESH = [29527, 31977, 34220, 37988, 41715]
H_ANCILLARY = [46474, 48693, 49969, 51170, 61369]
H_MEM_FEES = [4224, 4580, 4828, 5323, 5907]

H_GEO_US = [165294, 176630, 184143, 200046, 219823]
H_GEO_CAN = [31675, 33056, 34874, 36923, 40561]
H_GEO_INTL = [29985, 32604, 35436, 38266, 42770]

H_WH_US = [578, 591, 614, 629, 647]       # Verified FY24 (614) & FY26 (647) 10-K; FY22/23/25 per 10-K historicals
H_WH_CAN = [107, 107, 108, 110, 115]
H_WH_INTL = [153, 163, 168, 175, 177]     # Sums: 838, 861, 890, 914, 939 (exact 10-K totals!)

H_PAID_MEM = [65.8, 71.0, 76.2, 81.0, 84.1]     # millions
H_EXEC_MEM = [29.1, 32.3, 35.4, 38.7, 42.3]     # millions
H_CARDHOLDERS = [118.9, 127.9, 136.8, 145.2, 150.4]

# Income Statement Historicals (FY24 & FY26 10-K Item 8)
H_MERCH_COSTS = [199382, 212586, 222358, 239886, 264279]
H_SGA = [19779, 21590, 22810, 24966, 27190]
H_INT_EXP = [158, 160, 169, 154, 145]           # positive expense magnitude
H_INT_INC_OTH = [205, 533, 624, 589, 711]
H_TAX = [1925, 2195, 2373, 2719, 3025]
H_NCI_NI = [71, 0, 0, 0, 0]                     # positive deduction attributable to NCI
H_BASIC_SH = [443.651, 443.854, 443.914, 443.985, 443.953]
H_DIL_SH = [444.757, 444.452, 444.759, 444.803, 444.427]
H_DA = [1900, 2077, 2237, 2426, 2674]
H_SBC = [724, 774, 818, 860, 924]
H_REG_DPS = [3.38, 3.96, 4.36, 4.92, 5.54]      # FY26 10-K MD&A Dividends ($5.54 FY26, $4.92 FY25)
H_SPEC_DPS = [0.00, 0.00, 15.00, 0.00, 0.00]    # $15 special dividend paid Jan 2024 (FY24)

# Cash Flow Statement Historicals (FY24 & FY26 10-K Item 8)
H_NONCASH_LEASE = [377, 412, 315, 303, 318]
H_DEFTAX_OTH_NC = [39, 495, -9, -117, 355]      # FY26: 306 def tax + 49 other = 355; FY25: -108 - 9 = -117; FY24: -60+51=-9
H_WC_INV = [-4003, 1228, -2068, 559, -1153]
H_WC_AP = [1891, -382, 1938, 404, 2755]
H_WC_OTH = [549, 172, 741, 801, 718]
H_CAPEX = [-3891, -4323, -4710, -5498, -6435]
H_ST_INV_NET = [24, -685, 320, 113, 23]         # maturities - purchases
H_OTH_INV = [-48, 36, -19, 74, 34]
H_ST_DEBT_NET = [47, -18, 8, -46, -24]
H_LT_DEBT_REP = [-800, -75, -1077, -103, -69]
H_LT_DEBT_ISS = [0, 0, 498, 0, 496]
H_RSU_TAX = [-363, -303, -315, -393, -361]
H_BUYBACK = [-439, -676, -700, -903, -848]
H_DIV_PAID = [-1498, -1251, -9041, -2183, -2458]
H_FIN_OTH = [-1230, -291, -137, -147, -91]      # FY22 includes -208 NCI div & -842 Taiwan NCI buyout & -180 fin lease
H_FX_CASH = [-249, 15, 40, 6, -38]
H_BEG_CASH = [11258, 10203, 13700, 9906, 14161]

# Balance Sheet Historicals (FY24 & FY26 10-K Item 8 + XBRL FY22)
H_CASH = [10203, 13700, 9906, 14161, 20207]
H_ST_INV = [846, 1534, 1238, 1123, 1094]
H_AR = [2241, 2285, 2721, 3203, 3959]
H_INV = [17907, 16651, 18647, 18116, 19324]
H_OTH_CA = [1499, 1709, 1734, 1777, 1998]
H_PPE = [24646, 26684, 29032, 31909, 35633]
H_ROU = [2774, 2713, 2617, 2725, 2697]
H_OTH_LTA = [4050, 3718, 3936, 4085, 4133]

H_AP = [17848, 17483, 19421, 19783, 22591]
H_ACC_SAL = [4381, 4278, 4794, 5205, 5641]
H_ACC_REW = [1911, 2150, 2435, 2677, 3037]
H_DEF_MEM = [2174, 2337, 2501, 2854, 3006]
H_CURR_DEBT = [73, 1081, 103, 75, 2248]
H_OTH_CL = [5611, 6254, 6210, 6514, 7429]
H_LT_DEBT = [6484, 5377, 5794, 5713, 3914]
H_LT_OP_LEASE = [2482, 2426, 2375, 2460, 2414]
H_OTH_LTL = [2555, 2550, 2576, 2654, 2962]

H_COMMON = [2, 2, 2, 2, 2]
H_APIC = [6884, 7340, 7829, 8282, 8830]
H_AOCI = [-1829, -1805, -1828, -1770, -1620]
H_RE = [15585, 19521, 17619, 22650, 28591]
H_NCI_EQ = [5, 0, 0, 0, 0]
H_FIN_LEASE = [1350, 1410, 1445, 1479, 1413]    # Memo: Total finance lease liab (Note 5: $1,413M FY26, $1,479M FY25)

# ---------------------------------------------------------------------------
# SCENARIO DRIVERS (Bear = 1, Base = 2, Bull = 3) [ASSUMPTION]
# ---------------------------------------------------------------------------
SCENARIOS = {
    "Bear": {
        "net_sales_g": [0.060, 0.052, 0.048, 0.045, 0.042],
        "mem_fee_g":   [0.065, 0.055, 0.050, 0.050, 0.055],
        "merch_gm":    [0.1100, 0.1095, 0.1095, 0.1095, 0.1095],
        "sga_pct":     [0.0905, 0.0910, 0.0912, 0.0915, 0.0915],
        "da_pct":      [0.0092, 0.0095, 0.0097, 0.0099, 0.0100],
        "capex_pct":   [0.0232, 0.0225, 0.0220, 0.0215, 0.0210],
        "net_wh_add":  [25, 24, 24, 23, 23],
        "tg":          0.0275,
        "exit_mult":   22.0,
    },
    "Base": {
        "net_sales_g": [0.085, 0.076, 0.072, 0.068, 0.065],
        "mem_fee_g":   [0.085, 0.078, 0.075, 0.075, 0.115],  # FY31E reflects cyclical ~$5/$10 NA fee hike
        "merch_gm":    [0.1115, 0.1120, 0.1125, 0.1130, 0.1135],
        "sga_pct":     [0.0895, 0.0892, 0.0890, 0.0888, 0.0885],
        "da_pct":      [0.0090, 0.0091, 0.0092, 0.0093, 0.0094],
        "capex_pct":   [0.0228, 0.0215, 0.0205, 0.0195, 0.0185],  # FY27E ~$7.5B matches mgmt guide
        "net_wh_add":  [28, 30, 30, 30, 30],                      # FY27E 33 openings - 5 relocations = 28 net
        "tg":          0.0325,
        "exit_mult":   26.0,
    },
    "Bull": {
        "net_sales_g": [0.102, 0.095, 0.090, 0.085, 0.080],
        "mem_fee_g":   [0.100, 0.092, 0.090, 0.110, 0.125],
        "merch_gm":    [0.1125, 0.1135, 0.1145, 0.1155, 0.1165],
        "sga_pct":     [0.0888, 0.0880, 0.0872, 0.0865, 0.0860],
        "da_pct":      [0.0088, 0.0089, 0.0090, 0.0091, 0.0092],
        "capex_pct":   [0.0225, 0.0210, 0.0198, 0.0188, 0.0178],
        "net_wh_add":  [30, 33, 34, 34, 35],
        "tg":          0.0350,
        "exit_mult":   30.0,
    },
}

# Market & Peer Data (yfinance as of 2026-11-27 close)
COST_PRICE = 1097.81
COST_BASIC_SH = 443.266         # FY26 10-K BS (Aug 30, 2026)
COST_RSUS = 2.000               # FY26 10-K Note 7 (Aug 30, 2026; 0 stock options)
COST_SPEC_DIV_PAYABLE = 13298.0 # $30.00/sh * 443.266M shares (declared Nov 10, ex-div Nov 24, payable Dec 4, 2026)
COST_RF = 0.0494                # 10Y US Treasury ^TNX close Nov 27, 2026 (4.936%)
COST_BETA = 0.85                # 5Y monthly levered beta vs S&P 500 (yfinance 0.852)
COST_ERP = 0.0500               # Institutional US implied ERP [ASSUMPTION]
COST_KD_PRETAX = 0.0545         # 10Y UST 4.94% + ~51 bps AA-/Aa3 IG credit spread [ASSUMPTION]
COST_TAX_RATE = 0.2500          # Marginal federal + state + foreign blended tax rate (FY24-26 ETR: 24.4%-25.1%)

# Peer Comps Data (yfinance as of 2026-11-27 close, $M)
PEERS = [
    # ticker, name, price, mcap, debt, cash, ltm_rev, ltm_ebitda, gm, om, rev_g, fwd_pe, tr_pe, ntm_rev_mult_est, ntm_ebitda_est
    ("WMT",  "Walmart Inc.",              133.13, 1059459, 81152, 13432, 745179,  48684, 0.253, 0.045, 0.052, 41.2, 48.2),
    ("BJ",   "BJ's Wholesale Club",       100.51,   12693,  2655,    29,  23747,   1023, 0.176, 0.030, 0.175, 19.9, 22.0),
    ("PSMT", "PriceSmart, Inc.",          175.32,    5422,   361,   333,   5876,    364, 0.177, 0.045, 0.139, 27.3, 32.5),
    ("TGT",  "Target Corporation",        171.97,   77858, 19168,  4464, 109502,   8871, 0.287, 0.052, 0.071, 17.6, 16.0),
    ("KR",   "The Kroger Co.",             69.36,   40963, 24158,  1676, 149326,   8043, 0.239, 0.032, 0.020, 12.6, 38.7),
    ("DG",   "Dollar General Corp.",      138.84,   30630, 15773,  1590,  43638,   3582, 0.312, 0.057, 0.052, 16.7, 18.0),
    ("DLTR", "Dollar Tree, Inc.",         148.53,   27615,  7745,   966,  20396,   2497, 0.371, 0.088, 0.069, 18.6, 18.4),
    ("AMZN", "Amazon.com, Inc.",          254.12, 2747835,304841,114226, 797455, 183719, 0.514, 0.131, 0.121, 23.3, 20.5),
]

# ---------------------------------------------------------------------------
# BUILD WORKBOOK
# ---------------------------------------------------------------------------
wb = Workbook()

# Create 9 canonical tabs in institutional order
ws_scen = wb.active
ws_scen.title = "Scenarios"
ws_rev = wb.create_sheet("Revenue Model")
ws_is = wb.create_sheet("Income Statement")
ws_cf = wb.create_sheet("Cash Flow Statement")
ws_bs = wb.create_sheet("Balance Sheet")
ws_wacc = wb.create_sheet("WACC")
ws_dcf = wb.create_sheet("DCF")
ws_comp = wb.create_sheet("Comparable Companies")
ws_sum = wb.create_sheet("Valuation Summary")

# ===========================================================================
# TAB 1: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull Blocks)
# ===========================================================================
style_title(
    ws_scen, 8,
    "COSTCO WHOLESALE CORPORATION (NASDAQ: COST) — SCENARIO CONTROL & ASSUMPTIONS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Assumptions Tagged [ASSUMPTION]"
)

# Row 4: Master Case Selector
put_label(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True)
put_input(ws_scen, 4, 2, 2, num_fmt="0", bold=True, fill=FILL_OUTPUT,
          comment_text="Master workbook scenario switch: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement and DCF tabs.")
ws_scen["B4"].border = BORDER_TOTAL
ws_scen["B4"].alignment = ALIGN_C
put_formula(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
            num_fmt=None, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_scen["C4"].alignment = ALIGN_C

dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
dv_case.errorTitle = "Invalid Scenario Case"
ws_scen.add_data_validation(dv_case)
dv_case.add("B4")

# Uniform 12-row stride stacked blocks: Bear (Row 6), Base (Row 18), Bull (Row 30)
# Inside each block (start r):
#   r+0: Banner
#   r+1: Col headers (Driver | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | Units/Notes)
#   r+2 (offset 1): Net Sales Growth (%)
#   r+3 (offset 2): Membership Fee Growth (%)
#   r+4 (offset 3): Merchandise Gross Margin (% of Net Sales)
#   r+5 (offset 4): SG&A Expense (% of Total Revenue)
#   r+6 (offset 5): D&A (% of Total Revenue)
#   r+7 (offset 6): CapEx (% of Total Revenue)
#   r+8 (offset 7): Net New Warehouses Opened (Units)
#   r+9 (offset 8): Terminal Growth Rate (g) [col C scalar]
#   r+10 (offset 9): Exit EV/EBITDA Multiple (x) [col C scalar]
#   r+11: blank spacer

SCEN_BLOCKS = [("Bear", 6, 1), ("Base", 18, 2), ("Bull", 30, 3)]
DRIVER_META = [
    ("Net Sales Growth (%)",               "net_sales_g", FMT_PCT,  False, "Comp sales + net new warehouse contribution [ASSUMPTION]"),
    ("Membership Fee Growth (%)",          "mem_fee_g",   FMT_PCT,  False, "Paid member growth + Executive mix + cyclical fee hike [ASSUMPTION]"),
    ("Merchandise Gross Margin (% Sales)", "merch_gm",    FMT_PCT,  False, "FY26A = 11.09%; Costco caps markups ~14-15% [ASSUMPTION]"),
    ("SG&A Expense (% Total Revenue)",     "sga_pct",     FMT_PCT,  False, "FY26A = 8.97% of Total Rev (9.15% of Net Sales) [ASSUMPTION]"),
    ("D&A (% Total Revenue)",              "da_pct",      FMT_PCT,  False, "FY26A = 0.88% of Total Rev; rises slightly on $7.5B CapEx [ASSUMPTION]"),
    ("CapEx (% Total Revenue)",            "capex_pct",   FMT_PCT,  False, "FY26A = 2.12%; FY27E mgmt guide ~$7.5B (~2.28%) [ASSUMPTION]"),
    ("Net New Warehouses Added",           "net_wh_add",  FMT_INT,  False, "FY27E mgmt guide: 33 gross openings - 5 relocations = 28 net [ASSUMPTION]"),
    ("Terminal Growth Rate (g)",           "tg",          FMT_PCT2, True,  "Perpetuity g <= 3.5% nominal GDP ceiling and < WACC [ASSUMPTION]"),
    ("Exit EV/EBITDA Multiple (x)",        "exit_mult",   FMT_MULT, True,  "End-of-FY31E franchise exit multiple vs. WMT 23.2x / peers [ASSUMPTION]"),
]

for sname, start_r, sidx in SCEN_BLOCKS:
    style_banner(ws_scen, start_r, 8, f"CASE {sidx}: {sname.upper()} CASE ASSUMPTIONS [ASSUMPTION]")
    style_col_headers(ws_scen, start_r + 1, ["Operating / Valuation Driver", "Basis"] + PROJ_YEARS + ["Rationale / Notes"])
    sd = SCENARIOS[sname]
    for offset, (lbl, key, nfmt, is_scalar, note) in enumerate(DRIVER_META):
        r = start_r + 2 + offset
        put_label(ws_scen, r, 1, lbl)
        ws_scen.cell(row=r, column=2, value="Scalar" if is_scalar else "Annual").font = F_NOTE
        ws_scen.cell(row=r, column=2).alignment = ALIGN_C
        if is_scalar:
            put_input(ws_scen, r, 3, sd[key], num_fmt=nfmt, comment_text=f"{sname} Case: {note}")
        else:
            for i, val in enumerate(sd[key]):
                put_input(ws_scen, r, 3 + i, val, num_fmt=nfmt, comment_text=f"{sname} Case {PROJ_YEARS[i]}: {note}")
        ws_scen.cell(row=r, column=8, value=note).font = F_NOTE

# Active Case Consolidation Block (Rows 42-52) via INDEX over C8:G40 (stride 12)
ACT_START = 42
style_banner(ws_scen, ACT_START, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMIC INDEX FROM MASTER CASE SELECTOR)")
style_col_headers(ws_scen, ACT_START + 1, ["Active Driver", "Case"] + PROJ_YEARS + ["Formula Source"])
for offset, (lbl, key, nfmt, is_scalar, note) in enumerate(DRIVER_META):
    r = ACT_START + 2 + offset
    k = offset + 1
    put_label(ws_scen, r, 1, lbl, bold=(key in ("tg", "exit_mult")))
    put_formula(ws_scen, r, 2, '=CHOOSE(INT($B$4),"Bear","Base","Bull")', num_fmt=None)
    ws_scen.cell(row=r, column=2).alignment = ALIGN_C
    if is_scalar:
        put_formula(ws_scen, r, 3, f"=INDEX(C$8:C$40,(INT($B$4)-1)*12+{k})", num_fmt=nfmt, bold=True, fill=FILL_OUTPUT)
    else:
        for i in range(5):
            col_l = get_column_letter(3 + i)
            put_formula(ws_scen, r, 3 + i, f"=INDEX({col_l}$8:{col_l}$40,(INT($B$4)-1)*12+{k})", num_fmt=nfmt)
    ws_scen.cell(row=r, column=8, value="Live INDEX formula").font = F_NOTE

# Row map on Scenarios Active Block:
# R44: Net Sales Growth (C44:G44)
# R45: Membership Fee Growth (C45:G45)
# R46: Merchandise GM % (C46:G46)
# R47: SG&A % Total Rev (C47:G47)
# R48: D&A % Total Rev (C48:G48)
# R49: CapEx % Total Rev (C49:G49)
# R50: Net New Warehouses (C50:G50)
# R51: Active Terminal Growth (C51)
# R52: Active Exit Multiple (C52)

# Active Case Financial & Valuation Summary (Rows 54-63) — live green links to downstream tabs
style_banner(ws_scen, 54, 8, "ACTIVE CASE OUTPUT SUMMARY (LIVE LINKS TO FINANCIAL STATEMENTS & DCF)")
style_col_headers(ws_scen, 55, ["Summary Metric ($M, except per share)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Chg"])

SCEN_OUT_ROWS = [
    (56, "Total Revenue ($M)",       "='Income Statement'!{c}9",  FMT_CURR,  True,  "=(G56/B56)^(1/5)-1", FMT_PCT),
    (57, "Operating Income / EBIT",  "='Income Statement'!{c}16", FMT_CURR,  False, "=(G57/B57)^(1/5)-1", FMT_PCT),
    (58, "Operating Margin (%)",     "='Income Statement'!{c}17", FMT_PCT,   False, "=G58-B58",           FMT_PCT),
    (59, "GAAP EBITDA ($M)",         "='Income Statement'!{c}19", FMT_CURR,  True,  "=(G59/B59)^(1/5)-1", FMT_PCT),
    (60, "Net Income ($M)",          "='Income Statement'!{c}26", FMT_CURR,  False, "=(G60/B60)^(1/5)-1", FMT_PCT),
    (61, "Diluted EPS ($)",          "='Income Statement'!{c}30", FMT_PRICE, True,  "=(G61/B61)^(1/5)-1", FMT_PCT),
    (62, "Levered Free Cash Flow",   "='Cash Flow Statement'!{c}25", FMT_CURR, False, "=(G62/B62)^(1/5)-1", FMT_PCT),
    (63, "Ending Warehouses (#)",    "='Revenue Model'!{c}10",    FMT_INT,   False, "=G63-B63",           FMT_INT),
]
for r, lbl, pat, nfmt, is_b, cagr_f, cagr_fmt in SCEN_OUT_ROWS:
    put_label(ws_scen, r, 1, lbl, bold=is_b)
    # B = FY26A (col G on statements), C..G = FY27E..FY31E (cols H..L on statements)
    stmt_cols = ["G", "H", "I", "J", "K", "L"]
    for idx, sc in enumerate(stmt_cols):
        put_formula(ws_scen, r, 2 + idx, pat.format(c=sc), num_fmt=nfmt, bold=is_b, is_link=True)
    put_formula(ws_scen, r, 8, cagr_f, num_fmt=cagr_fmt, bold=is_b)

# Side-by-Side Scenario Comparison Reference Table (Rows 65-72) — live formulas across all 3 scenarios!
style_banner(ws_scen, 65, 8, "BEAR / BASE / BULL 5-YEAR SCENARIO COMPARISON (LIVE FORMULA CHECK)")
style_col_headers(ws_scen, 66, ["Scenario Case", "Prob. Weight", "FY26-31E Sales CAGR", "FY31E Total Rev ($M)", "FY31E EBIT Margin", "FY31E EBITDA ($M)", "Term. Growth (g)", "Exit Multiple (x)"])

# Live exact formulas for Bear (rows 8-16), Base (rows 20-28), Bull (rows 32-40)
SCEN_REF_SPEC = [
    (67, "Bear Case (Case = 1)", 0.25, 8,  9,  10, 11, 12, 15, 16),
    (68, "Base Case (Case = 2)", 0.55, 20, 21, 22, 23, 24, 27, 28),
    (69, "Bull Case (Case = 3)", 0.20, 32, 33, 34, 35, 36, 39, 40),
]
for r, lbl, prob, r_sg, r_mg, r_gm, r_sga, r_da, r_tg, r_ex in SCEN_REF_SPEC:
    put_label(ws_scen, r, 1, lbl, bold=(r == 68))
    put_input(ws_scen, r, 2, prob, num_fmt=FMT_PCT, comment_text="Scenario probability weight [ASSUMPTION]")
    # FY31E Net Sales = FY26A Net Sales ('Revenue Model'!G25) * PROD(1+g)
    # FY31E Mem Fees = FY26A Mem Fees ('Revenue Model'!G26) * PROD(1+mg)
    ns_expr = f"('Revenue Model'!$G$25*(1+C{r_sg})*(1+D{r_sg})*(1+E{r_sg})*(1+F{r_sg})*(1+G{r_sg}))"
    mf_expr = f"('Revenue Model'!$G$26*(1+C{r_mg})*(1+D{r_mg})*(1+E{r_mg})*(1+F{r_mg})*(1+G{r_mg}))"
    put_formula(ws_scen, r, 3, f"=(D{r}/$B$56)^(1/5)-1", num_fmt=FMT_PCT, bold=(r == 68))
    put_formula(ws_scen, r, 4, f"={ns_expr}+{mf_expr}", num_fmt=FMT_CURR, bold=(r == 68))
    # FY31E EBIT = NS*GM + MF - TotalRev*SGA
    ebit_expr = f"({ns_expr}*G{r_gm}+{mf_expr}-D{r}*G{r_sga})"
    put_formula(ws_scen, r, 5, f"={ebit_expr}/D{r}", num_fmt=FMT_PCT, bold=(r == 68))
    put_formula(ws_scen, r, 6, f"={ebit_expr}+D{r}*G{r_da}", num_fmt=FMT_CURR, bold=(r == 68))
    put_formula(ws_scen, r, 7, f"=C{r_tg}", num_fmt=FMT_PCT2)
    put_formula(ws_scen, r, 8, f"=C{r_ex}", num_fmt=FMT_MULT)

put_label(ws_scen, 70, 1, "Probability-Weighted Expected", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_scen, 70, 2, "=SUM(B67:B69)", num_fmt=FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
for col_i, nfmt in [(3, FMT_PCT), (4, FMT_CURR), (5, FMT_PCT), (6, FMT_CURR), (7, FMT_PCT2), (8, FMT_MULT)]:
    cl = get_column_letter(col_i)
    put_formula(ws_scen, 70, col_i, f"=SUMPRODUCT($B$67:$B$69,{cl}67:{cl}69)", num_fmt=nfmt, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

auto_fit(ws_scen, {"A": 38, "B": 13, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 46})


# ===========================================================================
# TAB 2: REVENUE MODEL (Warehouses, Membership KPIs, Product Mix & Geography)
# Columns: A=Line Item, B=Source/Unit, C..G=FY22A..FY26A, H..L=FY27E..FY31E
# ===========================================================================
style_title(
    ws_rev, 12,
    "COSTCO WHOLESALE CORPORATION (COST) — REVENUE MODEL & OPERATING KPIs",
    "USD Millions (except warehouse counts, members in millions, $/member) | Historicals: FY2024 & FY2026 Form 10-K (Note 11 & Item 1/2) | Projections: [ASSUMPTION]"
)
style_col_headers(ws_rev, 4, ["Line Item / KPI", "Units"] + ALL_YEARS)

# Section A: Warehouse Fleet & Membership KPIs (Rows 5-18)
style_banner(ws_rev, 5, 12, "A. WAREHOUSE FLEET & MEMBERSHIP ECONOMICS")
put_label(ws_rev, 6, 1, "Net New Warehouses Added (Active Case)")
ws_rev["B6"] = "Units"
for i, v in enumerate([23, 23, 29, 24, 25]):  # FY22-26 net openings (815->838->861->890->914->939)
    put_input(ws_rev, 6, 3 + i, v, FMT_INT, "FY2024 & FY2026 Form 10-K net annual warehouse additions")
for i in range(5):
    sc_col = get_column_letter(3 + i)
    put_formula(ws_rev, 6, 8 + i, f"=Scenarios!{sc_col}50", FMT_INT, is_link=True)

# Regional warehouse breakdown (U.S. ~48%, Canada ~12%, Other Int'l ~40% of net new adds [ASSUMPTION])
for r, lbl, hist_arr, share in [
    (7, "  United States & Puerto Rico Warehouses", H_WH_US, 0.48),
    (8, "  Canada Warehouses",                      H_WH_CAN, 0.12),
    (9, "  Other International Warehouses",         H_WH_INTL, 0.40),
]:
    put_label(ws_rev, r, 1, lbl)
    ws_rev.cell(row=r, column=2, value="Clubs").font = F_NOTE
    for i, v in enumerate(hist_arr):
        put_input(ws_rev, r, 3 + i, v, FMT_INT, "FY2024 & FY2026 Form 10-K Item 2 Warehouse Properties")
    for i in range(5):
        col = 8 + i
        prev_c = get_column_letter(col - 1)
        curr_c = get_column_letter(col)
        if r == 7:
            put_formula(ws_rev, r, col, f"={prev_c}{r}+ROUND({curr_c}$6*{share},0)", FMT_INT)
        elif r == 8:
            put_formula(ws_rev, r, col, f"={prev_c}{r}+ROUND({curr_c}$6*{share},0)", FMT_INT)
        else:
            put_formula(ws_rev, r, col, f"={prev_c}{r}+({curr_c}$6-({curr_c}7-{prev_c}7)-({curr_c}8-{prev_c}8))", FMT_INT)

put_label(ws_rev, 10, 1, "Total Ending Warehouses", bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
ws_rev["B10"] = "Clubs"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_rev, 10, col, f"=SUM({cl}7:{cl}9)", FMT_INT, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)

put_label(ws_rev, 11, 1, "Average Annual Net Sales per Warehouse ($M)")
ws_rev["B11"] = "$M/Club"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_rev, 11, col, f"={cl}25/{cl}10", FMT_DEC1)

put_label(ws_rev, 12, 1, "Paid Members (Millions)")
ws_rev["B12"] = "M"
for i, v in enumerate(H_PAID_MEM):
    put_input(ws_rev, 12, 3 + i, v, FMT_DEC1, "FY2024 & FY2026 Form 10-K Item 1 Membership")
# Project Paid Members growing ~1.3% faster than warehouse unit growth [ASSUMPTION]
for i in range(5):
    col = 8 + i
    prev_c = get_column_letter(col - 1)
    curr_c = get_column_letter(col)
    put_formula(ws_rev, 12, col, f"={prev_c}12*(1+({curr_c}10/{prev_c}10-1)+0.012)", FMT_DEC1)

put_label(ws_rev, 13, 1, "Executive Members (Millions)")
ws_rev["B13"] = "M"
for i, v in enumerate(H_EXEC_MEM):
    put_input(ws_rev, 13, 3 + i, v, FMT_DEC1, "FY2024 & FY2026 Form 10-K Item 1 Membership")
for i in range(5):
    col = 8 + i
    curr_c = get_column_letter(col)
    put_formula(ws_rev, 13, col, f"={curr_c}12*{curr_c}14", FMT_DEC1)

put_label(ws_rev, 14, 1, "Executive Penetration (% of Paid Members)")
ws_rev["B14"] = "%"
for i in range(5):
    cl = get_column_letter(3 + i)
    put_formula(ws_rev, 14, 3 + i, f"={cl}13/{cl}12", FMT_PCT)
for i, pct in enumerate([0.515, 0.528, 0.540, 0.552, 0.565]):
    put_input(ws_rev, 14, 8 + i, pct, FMT_PCT, "Gradual international Executive upgrade runway [ASSUMPTION]")

put_label(ws_rev, 15, 1, "Implied Avg Annual Fee per Paid Member ($)")
ws_rev["B15"] = "$/Mem"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_rev, 15, col, f"={cl}26/{cl}12", FMT_PRICE)

# Section B: Disaggregated Revenue by Product / Merchandise Category (Note 11) (Rows 17-34)
style_banner(ws_rev, 17, 12, "B. DISAGGREGATED REVENUE BY MERCHANDISE CATEGORY & MEMBERSHIP FEES (10-K NOTE 11)")

# Category share assumptions for projections (smooth evolution from FY26A actual mix: 39.3% / 26.0% / 14.0% / 20.6%)
CAT_SHARES_PROJ = {
    18: [0.391, 0.389, 0.387, 0.385, 0.383],  # Foods & Sundries
    19: [0.262, 0.264, 0.266, 0.268, 0.270],  # Non-Foods (digital/big-and-bulky lift)
    20: [0.142, 0.144, 0.146, 0.148, 0.150],  # Fresh Foods (traffic anchor)
    # Ancillary & Other = remainder (1 - sum) so exact reconciliation!
}
CAT_META = [
    (21, "Foods and Sundries", H_FOODS),
    (22, "Non-Foods", H_NONFOODS),
    (23, "Fresh Foods", H_FRESH),
    (24, "Warehouse Ancillary and Other Businesses", H_ANCILLARY),
]
# First place active Net Sales Growth & Membership Fee Growth driver rows at 18-19, wait—let's put drivers cleanly at 18-20!
put_label(ws_rev, 18, 1, "Driver: Net Sales YoY Growth (Active Case)")
ws_rev["B18"] = "%"
for i in range(5):
    cl = get_column_letter(3 + i)
    if i == 0:
        ws_rev.cell(row=18, column=3, value="N/A").alignment = ALIGN_C
    else:
        prev_c = get_column_letter(2 + i)
        put_formula(ws_rev, 18, 3 + i, f"={cl}25/{prev_c}25-1", FMT_PCT)
for i in range(5):
    sc_col = get_column_letter(3 + i)
    put_formula(ws_rev, 18, 8 + i, f"=Scenarios!{sc_col}44", FMT_PCT, is_link=True)

put_label(ws_rev, 19, 1, "Driver: Membership Fees YoY Growth (Active Case)")
ws_rev["B19"] = "%"
for i in range(5):
    cl = get_column_letter(3 + i)
    if i == 0:
        ws_rev.cell(row=19, column=3, value="N/A").alignment = ALIGN_C
    else:
        prev_c = get_column_letter(2 + i)
        put_formula(ws_rev, 19, 3 + i, f"={cl}26/{prev_c}26-1", FMT_PCT)
for i in range(5):
    sc_col = get_column_letter(3 + i)
    put_formula(ws_rev, 19, 8 + i, f"=Scenarios!{sc_col}45", FMT_PCT, is_link=True)

# Category dollar rows: 21..24, Total Net Sales: 25, Membership Fees: 26, Total Consolidated Revenue: 27
for idx_cat, (r, lbl, hist_arr) in enumerate(CAT_META):
    put_label(ws_rev, r, 1, f"  {lbl}")
    ws_rev.cell(row=r, column=2, value="$M").font = F_NOTE
    for i, v in enumerate(hist_arr):
        put_input(ws_rev, r, 3 + i, v, FMT_CURR, f"FY2024 & FY2026 Form 10-K Note 11 Disaggregated Revenue ({lbl})")
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        mix_row = 30 + idx_cat
        put_formula(ws_rev, r, col, f"={cl}$25*{cl}{mix_row}", FMT_CURR)

put_label(ws_rev, 25, 1, "Total Net Sales", bold=True, border=BORDER_SUBTOTAL)
ws_rev["B25"] = "$M"
for i in range(5):
    cl = get_column_letter(3 + i)
    put_formula(ws_rev, 25, 3 + i, f"=SUM({cl}21:{cl}24)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_rev, 25, col, f"={prev_c}25*(1+{cl}18)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

put_label(ws_rev, 26, 1, "Membership Fees")
ws_rev["B26"] = "$M"
for i, v in enumerate(H_MEM_FEES):
    put_input(ws_rev, 26, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Consolidated Statements of Income")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_rev, 26, col, f"={prev_c}26*(1+{cl}19)", FMT_CURR)

put_label(ws_rev, 27, 1, "Total Consolidated Revenue", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_rev["B27"] = "$M"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_rev, 27, col, f"={cl}25+{cl}26", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

put_label(ws_rev, 28, 1, "Total Revenue YoY Growth (%)")
ws_rev["B28"] = "%"
ws_rev["C28"] = "N/A"
ws_rev["C28"].alignment = ALIGN_C
for col in range(4, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_rev, 28, col, f"={cl}27/{prev_c}27-1", FMT_PCT)

# Category % of Net Sales Mix Block (Rows 30-33)
MIX_PROJ = [
    (30, "  Foods & Sundries (% of Net Sales)",      21, [0.391, 0.389, 0.387, 0.385, 0.383]),
    (31, "  Non-Foods (% of Net Sales)",             22, [0.262, 0.264, 0.266, 0.268, 0.270]),
    (32, "  Fresh Foods (% of Net Sales)",           23, [0.142, 0.144, 0.146, 0.148, 0.150]),
    (33, "  Ancillary & Other (% of Net Sales)",     24, None),  # Plug = 1 - SUM(30:32)
]
for r, lbl, src_r, proj_vals in MIX_PROJ:
    put_label(ws_rev, r, 1, lbl)
    ws_rev.cell(row=r, column=2, value="%").font = F_NOTE
    for i in range(5):
        cl = get_column_letter(3 + i)
        put_formula(ws_rev, r, 3 + i, f"={cl}{src_r}/{cl}$25", FMT_PCT)
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        if proj_vals is not None:
            put_input(ws_rev, r, col, proj_vals[i], FMT_PCT, "Projected merchandise category mix [ASSUMPTION]")
        else:
            put_formula(ws_rev, r, col, f"=1-SUM({cl}30:{cl}32)", FMT_PCT)

# Section C: Revenue by Geographic Segment (Note 11) (Rows 35-46)
style_banner(ws_rev, 35, 12, "C. TOTAL REVENUE BY GEOGRAPHIC SEGMENT (10-K NOTE 11)")
GEO_META = [
    (36, "United States (incl. Puerto Rico)", H_GEO_US,   None),  # Plug = Total - Can - Intl so exact 0.0 check
    (37, "Canada",                            H_GEO_CAN,  [0.133, 0.132, 0.131, 0.130, 0.129]),
    (38, "Other International (12 Markets)",  H_GEO_INTL, [0.145, 0.150, 0.155, 0.160, 0.165]),
]
for idx_g, (r, lbl, hist_arr, _) in enumerate(GEO_META):
    put_label(ws_rev, r, 1, f"  {lbl}")
    ws_rev.cell(row=r, column=2, value="$M").font = F_NOTE
    for i, v in enumerate(hist_arr):
        put_input(ws_rev, r, 3 + i, v, FMT_CURR, f"FY2024 & FY2026 Form 10-K Note 11 Segment Reporting ({lbl})")
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        mix_r = 41 + idx_g
        put_formula(ws_rev, r, col, f"={cl}$27*{cl}{mix_r}", FMT_CURR)

put_label(ws_rev, 39, 1, "Total Geographic Segment Revenue", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_rev["B39"] = "$M"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_rev, 39, col, f"=SUM({cl}36:{cl}38)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

put_label(ws_rev, 40, 1, "Reconciliation Check (Geo Total - Product Total)", bold=True)
ws_rev["B40"] = "Check=0"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_rev, 40, col, f"={cl}39-{cl}27", FMT_CURR_DEC, bold=True)

for idx_g, (r_src, lbl, _, proj_mix) in enumerate(GEO_META):
    r = 41 + idx_g
    put_label(ws_rev, r, 1, f"  {lbl} (% of Total Revenue)")
    ws_rev.cell(row=r, column=2, value="%").font = F_NOTE
    for i in range(5):
        cl = get_column_letter(3 + i)
        put_formula(ws_rev, r, 3 + i, f"={cl}{r_src}/{cl}$39", FMT_PCT)
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        if proj_mix is not None:
            put_input(ws_rev, r, col, proj_mix[i], FMT_PCT, f"Projected {lbl} share of revenue [ASSUMPTION]")
        else:
            put_formula(ws_rev, r, col, f"=1-{cl}42-{cl}43", FMT_PCT)

# YoY Growth by Geography (Rows 44-46)
for idx_g, (r_src, lbl, _, _) in enumerate(GEO_META):
    r = 44 + idx_g
    put_label(ws_rev, r, 1, f"  {lbl} YoY Growth (%)")
    ws_rev.cell(row=r, column=2, value="%").font = F_NOTE
    ws_rev.cell(row=r, column=3, value="N/A").alignment = ALIGN_C
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev_c = get_column_letter(col - 1)
        put_formula(ws_rev, r, col, f"={cl}{r_src}/{prev_c}{r_src}-1", FMT_PCT)

auto_fit(ws_rev, {"A": 42, "B": 10, **{get_column_letter(c): 13 for c in range(3, 13)}})


# ===========================================================================
# TAB 3: INCOME STATEMENT (Full US GAAP P&L — FY2022A to FY2031E)
# ===========================================================================
style_title(
    ws_is, 12,
    "COSTCO WHOLESALE CORPORATION (COST) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
    "USD Millions (except shares in millions & per-share data) | FY22-26A: SEC Form 10-K | FY27-31E: Active Case [ASSUMPTION] | SBC Retained as Real Operating Expense"
)
style_col_headers(ws_is, 4, ["Income Statement ($M, except per share)", "Basis"] + ALL_YEARS)

style_banner(ws_is, 5, 12, "REVENUE & GROSS PROFIT")
# Row 7: Net Sales, Row 8: Membership Fees, Row 9: Total Revenue
put_label(ws_is, 7, 1, "Net Sales")
ws_is["B7"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 7, col, f"='Revenue Model'!{cl}25", FMT_CURR, is_link=True)

put_label(ws_is, 8, 1, "Membership Fees")
ws_is["B8"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 8, col, f"='Revenue Model'!{cl}26", FMT_CURR, is_link=True)

put_label(ws_is, 9, 1, "Total Revenue", bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
ws_is["B9"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 9, col, f"={cl}7+{cl}8", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)

put_label(ws_is, 10, 1, "  Total Revenue YoY Growth (%)")
ws_is["B10"] = "%"
ws_is["C10"] = "N/A"
ws_is["C10"].alignment = ALIGN_C
for col in range(4, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_is, 10, col, f"={cl}9/{prev_c}9-1", FMT_PCT)

# Row 11: Merchandise Costs
put_label(ws_is, 11, 1, "Merchandise Costs (COGS)")
ws_is["B11"] = "GAAP"
for i, v in enumerate(H_MERCH_COSTS):
    put_input(ws_is, 11, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Consolidated Statements of Income")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    sc_col = get_column_letter(3 + i)
    put_formula(ws_is, 11, col, f"={cl}7*(1-Scenarios!{sc_col}46)", FMT_CURR)

# Row 12: Merchandise Gross Profit & Row 13: Total Gross Profit (incl. Membership Fees)
put_label(ws_is, 12, 1, "Merchandise Gross Profit (Net Sales - Merch Costs)")
ws_is["B12"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 12, col, f"={cl}7-{cl}11", FMT_CURR)

put_label(ws_is, 13, 1, "  Merchandise Gross Margin (% of Net Sales)")
ws_is["B13"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 13, col, f"={cl}12/{cl}7", FMT_PCT)

put_label(ws_is, 14, 1, "Total Gross Profit (incl. Membership Fees)", bold=True, border=BORDER_SUBTOTAL)
ws_is["B14"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 14, col, f"={cl}9-{cl}11", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

# Row 15: SG&A Expenses
put_label(ws_is, 15, 1, "Selling, General & Administrative (SG&A) Expenses")
ws_is["B15"] = "GAAP"
for i, v in enumerate(H_SGA):
    put_input(ws_is, 15, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (includes store wages, D&A, and SBC)")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    sc_col = get_column_letter(3 + i)
    put_formula(ws_is, 15, col, f"={cl}9*Scenarios!{sc_col}47", FMT_CURR)

# Row 16: Operating Income (EBIT) & Row 17: EBIT Margin
put_label(ws_is, 16, 1, "Operating Income (EBIT)", bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
ws_is["B16"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 16, col, f"={cl}14-{cl}15", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)

put_label(ws_is, 17, 1, "  Operating Margin (% of Total Revenue)")
ws_is["B17"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 17, col, f"={cl}16/{cl}9", FMT_PCT)

# Memo: D&A, GAAP EBITDA, EBITDA Margin, SBC
put_label(ws_is, 18, 1, "  Memo: Depreciation & Amortization (embedded above)")
ws_is["B18"] = "Memo"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 18, col, f"='Cash Flow Statement'!{cl}9", FMT_CURR, is_link=True)

put_label(ws_is, 19, 1, "Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", bold=True)
ws_is["B19"] = "Memo"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 19, col, f"={cl}16+{cl}18", FMT_CURR, bold=True)

put_label(ws_is, 20, 1, "  GAAP EBITDA Margin (% of Total Revenue)")
ws_is["B20"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 20, col, f"={cl}19/{cl}9", FMT_PCT)

# Non-Operating Items, Taxes & Net Income (Rows 21-27)
put_label(ws_is, 21, 1, "Interest Expense")
ws_is["B21"] = "GAAP"
for i, v in enumerate(H_INT_EXP):
    put_input(ws_is, 21, 3 + i, -v, FMT_CURR, "FY2024 & FY2026 Form 10-K (Senior Notes & Finance Leases)")
# Projected Interest Expense = -(Beg Total Debt + Beg Finance Leases) * avg effective rate (~2.4% on low-coupon notes + fin leases, rising modestly on new debt)
for i in range(5):
    col = 8 + i
    prev_c = get_column_letter(col - 1)
    # Use beginning debt (Current + LT Debt + Finance Leases) to avoid circularity
    put_formula(ws_is, 21, col, f"=-('Balance Sheet'!{prev_c}32+'Balance Sheet'!{prev_c}35+'Balance Sheet'!{prev_c}48)*0.026", FMT_CURR)

put_label(ws_is, 22, 1, "Interest Income and Other, Net")
ws_is["B22"] = "GAAP"
for i, v in enumerate(H_INT_INC_OTH):
    put_input(ws_is, 22, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K ($601M int inc + $110M FX/other in FY26)")
# FY27E explicitly reflects $13.3B special dividend outflow in Dec 2026 reducing avg cash balance; FY28-31E earn 3.5% on beginning Cash+ST Inv
for i in range(5):
    col = 8 + i
    prev_c = get_column_letter(col - 1)
    if i == 0:
        put_formula(ws_is, 22, col, f"=MAX(0,('Balance Sheet'!{prev_c}7+'Balance Sheet'!{prev_c}8-13298)*0.036)+80", FMT_CURR)
    else:
        put_formula(ws_is, 22, col, f"=('Balance Sheet'!{prev_c}7+'Balance Sheet'!{prev_c}8)*0.035+80", FMT_CURR)

put_label(ws_is, 23, 1, "Income Before Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
ws_is["B23"] = "GAAP"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 23, col, f"={cl}16+{cl}21+{cl}22", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

put_label(ws_is, 24, 1, "Provision for Income Taxes")
ws_is["B24"] = "GAAP"
for i, v in enumerate(H_TAX):
    put_input(ws_is, 24, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Note 8 Taxes")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    put_formula(ws_is, 24, col, f"={cl}23*WACC!$C$14", FMT_CURR)

put_label(ws_is, 25, 1, "  Effective Tax Rate (%)")
ws_is["B25"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 25, col, f"={cl}24/{cl}23", FMT_PCT)

put_label(ws_is, 26, 1, "Net Income Attributable to Costco", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_is["B26"] = "GAAP"
for i in range(5):
    cl = get_column_letter(3 + i)
    if i == 0:
        put_formula(ws_is, 26, 3 + i, f"={cl}23-{cl}24-71", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    else:
        put_formula(ws_is, 26, 3 + i, f"={cl}23-{cl}24", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 26, col, f"={cl}23-{cl}24", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

put_label(ws_is, 27, 1, "  Net Profit Margin (% of Total Revenue)")
ws_is["B27"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 27, col, f"={cl}26/{cl}9", FMT_PCT)

# Per-Share Data & Dividends (Rows 28-35)
put_label(ws_is, 28, 1, "Weighted-Average Basic Shares (M)")
ws_is["B28"] = "M"
for i, v in enumerate(H_BASIC_SH):
    put_input(ws_is, 28, 3 + i, v, FMT_DEC2, "FY2024 & FY2026 Form 10-K")
for i in range(5):
    col = 8 + i
    prev_c = get_column_letter(col - 1)
    # RSU vesting (~0.9M/yr) roughly offset by ~$900M-$1,100M buybacks (~0.9M/yr) -> flat basic share count [ASSUMPTION]
    put_formula(ws_is, 28, col, f"={prev_c}28-0.1", FMT_DEC2)

put_label(ws_is, 29, 1, "Weighted-Average Diluted Shares (M)")
ws_is["B29"] = "M"
for i, v in enumerate(H_DIL_SH):
    put_input(ws_is, 29, 3 + i, v, FMT_DEC2, "FY2024 & FY2026 Form 10-K")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    put_formula(ws_is, 29, col, f"={cl}28+0.5", FMT_DEC2)

put_label(ws_is, 30, 1, "Diluted EPS ($)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_is["B30"] = "$/sh"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 30, col, f"={cl}26/{cl}29", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

put_label(ws_is, 31, 1, "  Diluted EPS YoY Growth (%)")
ws_is["B31"] = "%"
ws_is["C31"] = "N/A"
ws_is["C31"].alignment = ALIGN_C
for col in range(4, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_is, 31, col, f"={cl}30/{prev_c}30-1", FMT_PCT)

put_label(ws_is, 32, 1, "Regular Cash Dividend per Share ($)")
ws_is["B32"] = "$/sh"
for i, v in enumerate(H_REG_DPS):
    put_input(ws_is, 32, 3 + i, v, FMT_PRICE, "FY2024 & FY2026 Form 10-K Dividends ($1.47/qtr since Apr 2026)")
for i in range(5):
    col = 8 + i
    prev_c = get_column_letter(col - 1)
    if i == 0:
        put_input(ws_is, 32, col, 6.04, FMT_PRICE, "FY27E regular DPS: 2 qtrs @ $1.47 + 2 qtrs @ $1.55 [ASSUMPTION]")
    else:
        put_formula(ws_is, 32, col, f"={prev_c}32*1.10", FMT_PRICE)

put_label(ws_is, 33, 1, "Special Cash Dividend per Share ($)")
ws_is["B33"] = "$/sh"
for i, v in enumerate(H_SPEC_DPS):
    put_input(ws_is, 33, 3 + i, v, FMT_PRICE, "$15.00/sh special dividend paid Jan 2024 (FY24)")
put_input(ws_is, 33, 8, 30.00, FMT_PRICE, "Declared Nov 10, 2026 Form 8-K: $30.00/sh special cash dividend payable Dec 4, 2026")
for col in range(9, 13):
    put_input(ws_is, 33, col, 0.00, FMT_PRICE, "No additional special dividend assumed in explicit window [ASSUMPTION]")

put_label(ws_is, 34, 1, "Memo: Stock-Based Compensation (embedded in SG&A)")
ws_is["B34"] = "Memo"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 34, col, f"='Cash Flow Statement'!{cl}11", FMT_CURR, is_link=True)

put_label(ws_is, 35, 1, "  SG&A as % of Total Revenue")
ws_is["B35"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_is, 35, col, f"={cl}15/{cl}9", FMT_PCT)

auto_fit(ws_is, {"A": 44, "B": 10, **{get_column_letter(c): 13 for c in range(3, 13)}})


# ===========================================================================
# TAB 5: BALANCE SHEET (Built in lockstep with Cash Flow Statement)
# Exact Row Map on Balance Sheet:
#   7: Cash & cash equivalents           (=CF Ending Cash)
#   8: Short-term investments
#   9: Receivables, net
#  10: Merchandise inventories
#  11: Other current assets
#  12: Total Current Assets
#  14: Property and equipment, net       (Prior + CapEx - D&A)
#  15: Operating lease ROU assets
#  16: Other long-term assets
#  17: Total Non-Current Assets
#  18: TOTAL ASSETS
#  21: Accounts payable
#  22: Accrued salaries and benefits
#  23: Accrued member rewards
#  24: Deferred membership fees
#  25: Current portion of long-term debt
#  26: Other current liabilities
#  27: Total Current Liabilities
#  29: Long-term debt, excl. current
#  30: Long-term operating lease liabilities
#  31: Other long-term liabilities
#  32: Total Non-Current Liabilities     (WAIT: check IS Interest Expense link! Let's fix row numbers cleanly!)
# ===========================================================================
# Let's check exact row references we used in ws_is Row 21 & 22:
#   In ws_is Row 22: 'Balance Sheet'!{prev_c}7 + 'Balance Sheet'!{prev_c}8 -> Cash=Row 7, ST Inv=Row 8! Matches!
#   In ws_is Row 21: 'Balance Sheet'!{prev_c}32 + 'Balance Sheet'!{prev_c}35 + 'Balance Sheet'!{prev_c}48 -> let's update ws_is Row 21 AFTER placing BS rows so row indices match 100%!

style_title(
    ws_bs, 12,
    "COSTCO WHOLESALE CORPORATION (COST) — CONSOLIDATED BALANCE SHEET (US GAAP)",
    "USD Millions | FY22-26A: SEC Form 10-K (Aug 28, 2022 – Aug 30, 2026) | FY27-31E: Integrated 3-Statement Projections [ASSUMPTION] | Balance Check = 0.00 Every Period"
)
style_col_headers(ws_bs, 4, ["Balance Sheet ($M)", "Driver"] + ALL_YEARS)

style_banner(ws_bs, 5, 12, "ASSETS")
# Row 7: Cash & cash equivalents
put_label(ws_bs, 7, 1, "Cash and Cash Equivalents")
ws_bs["B7"] = "From CF"
for i, v in enumerate(H_CASH):
    put_input(ws_bs, 7, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 7, col, f"='Cash Flow Statement'!{cl}37", FMT_CURR, is_link=True)

# Row 8: Short-term investments
put_label(ws_bs, 8, 1, "Short-Term Investments")
ws_bs["B8"] = "Flat"
for i, v in enumerate(H_ST_INV):
    put_input(ws_bs, 8, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 8, col, f"={prev_c}8", FMT_CURR)

# Row 9: Receivables, net (~4.8 DSO of Total Rev; FY26 = 3959/303154*365 = 4.77 days)
put_label(ws_bs, 9, 1, "Receivables, Net")
ws_bs["B9"] = "4.8 DSO"
for i, v in enumerate(H_AR):
    put_input(ws_bs, 9, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 9, col, f"='Income Statement'!{cl}9*4.8/365", FMT_CURR)

# Row 10: Merchandise inventories (~26.7 DIO of Merch Costs; FY26 = 19324/264279*365 = 26.69 days)
put_label(ws_bs, 10, 1, "Merchandise Inventories")
ws_bs["B10"] = "26.7 DIO"
for i, v in enumerate(H_INV):
    put_input(ws_bs, 10, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 10, col, f"='Income Statement'!{cl}11*26.7/365", FMT_CURR)

# Row 11: Other current assets (0.66% of Total Rev; FY26 = 1998/303154 = 0.66%)
put_label(ws_bs, 11, 1, "Other Current Assets")
ws_bs["B11"] = "0.66% Rev"
for i, v in enumerate(H_OTH_CA):
    put_input(ws_bs, 11, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 11, col, f"='Income Statement'!{cl}9*0.0066", FMT_CURR)

# Row 12: Total Current Assets
put_label(ws_bs, 12, 1, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
ws_bs["B12"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 12, col, f"=SUM({cl}7:{cl}11)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

# Row 14: Property and equipment, net
put_label(ws_bs, 14, 1, "Property and Equipment, Net")
ws_bs["B14"] = "Roll-Fwd"
for i, v in enumerate(H_PPE):
    put_input(ws_bs, 14, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet (80.4% owned land & bldg)")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    # CapEx in CF row 21 is negative outflow, D&A in CF row 9 is positive
    put_formula(ws_bs, 14, col, f"={prev_c}14-'Cash Flow Statement'!{cl}21-'Cash Flow Statement'!{cl}9", FMT_CURR)

# Row 15: Operating lease ROU assets (steady +1.5%/yr on leased land)
put_label(ws_bs, 15, 1, "Operating Lease Right-of-Use Assets")
ws_bs["B15"] = "Flat"
for i, v in enumerate(H_ROU):
    put_input(ws_bs, 15, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (ASC 842 ROU assets)")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 15, col, f"={prev_c}15", FMT_CURR)

# Row 16: Other long-term assets
put_label(ws_bs, 16, 1, "Other Long-Term Assets")
ws_bs["B16"] = "Flat"
for i, v in enumerate(H_OTH_LTA):
    put_input(ws_bs, 16, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (incl. finance lease ROU assets & goodwill)")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 16, col, f"={prev_c}16", FMT_CURR)

# Row 17: Total Non-Current Assets
put_label(ws_bs, 17, 1, "Total Non-Current Assets", bold=True, border=BORDER_SUBTOTAL)
ws_bs["B17"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 17, col, f"=SUM({cl}14:{cl}16)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

# Row 18: TOTAL ASSETS
put_label(ws_bs, 18, 1, "TOTAL ASSETS", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_bs["B18"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 18, col, f"={cl}12+{cl}17", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

style_banner(ws_bs, 20, 12, "LIABILITIES & SHAREHOLDERS' EQUITY")
# Row 21: Accounts payable (~31.2 DPO of Merch Costs; FY26 = 22591/264279*365 = 31.20 days)
put_label(ws_bs, 21, 1, "Accounts Payable")
ws_bs["B21"] = "31.2 DPO"
for i, v in enumerate(H_AP):
    put_input(ws_bs, 21, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 21, col, f"='Income Statement'!{cl}11*31.2/365", FMT_CURR)

# Row 22: Accrued salaries and benefits (1.86% of Total Rev; FY26 = 5641/303154 = 1.86%)
put_label(ws_bs, 22, 1, "Accrued Salaries and Benefits")
ws_bs["B22"] = "1.86% Rev"
for i, v in enumerate(H_ACC_SAL):
    put_input(ws_bs, 22, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Balance Sheet")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 22, col, f"='Income Statement'!{cl}9*0.0186", FMT_CURR)

# Row 23: Accrued member rewards (1.02% of Net Sales; FY26 = 3037/297247 = 1.02%)
put_label(ws_bs, 23, 1, "Accrued Member Rewards")
ws_bs["B23"] = "1.02% Sales"
for i, v in enumerate(H_ACC_REW):
    put_input(ws_bs, 23, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (2% Executive reward accrual)")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 23, col, f"='Income Statement'!{cl}7*0.0102", FMT_CURR)

# Row 24: Deferred membership fees (50.9% of Annual Membership Fees; FY26 = 3006/5907 = 50.9%)
put_label(ws_bs, 24, 1, "Deferred Membership Fees")
ws_bs["B24"] = "50.9% Fees"
for i, v in enumerate(H_DEF_MEM):
    put_input(ws_bs, 24, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (ratable 12-month recognition)")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 24, col, f"='Income Statement'!{cl}8*0.509", FMT_CURR)

# Row 25: Current portion of long-term debt (FY26 = $2,248M due May/Jun 2027; FY27E retires $2,248M -> $75M; FY29E reclassifies $1,750M due Apr 2030)
put_label(ws_bs, 25, 1, "Current Portion of Long-Term Debt")
ws_bs["B25"] = "Schedule"
for i, v in enumerate(H_CURR_DEBT):
    put_input(ws_bs, 25, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Note 4 ($1B 3.0% May 27 + $1.25B 1.375% Jun 27)")
for i, v in enumerate([75, 75, 1825, 75, 1075]):  # FY29E current includes $1.75B Apr 2030 notes; FY31E includes $1.0B Apr 2032 notes
    put_input(ws_bs, 25, 8 + i, v, FMT_CURR, "Scheduled Senior Notes maturity roll-forward per Note 4 [ASSUMPTION]")

# Row 26: Other current liabilities (2.45% of Total Rev; FY26 = 7429/303154 = 2.45%)
put_label(ws_bs, 26, 1, "Other Current Liabilities")
ws_bs["B26"] = "2.45% Rev"
for i, v in enumerate(H_OTH_CL):
    put_input(ws_bs, 26, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (incl. current lease liab & sales tax)")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 26, col, f"='Income Statement'!{cl}9*0.0245", FMT_CURR)

# Row 27: Total Current Liabilities
put_label(ws_bs, 27, 1, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
ws_bs["B27"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 27, col, f"=SUM({cl}21:{cl}26)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

# Row 29: Long-term debt, excluding current portion (rolls forward with CF debt issuance + repayments - delta current portion)
put_label(ws_bs, 29, 1, "Long-Term Debt, Excluding Current Portion")
ws_bs["B29"] = "Roll-Fwd"
for i, v in enumerate(H_LT_DEBT):
    put_input(ws_bs, 29, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Note 4 Senior Notes & Japan Guaranteed Notes")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    # Total Debt (Curr + LT) = Prior Total Debt + LT Debt Issuance (CF row 29) + LT Debt Repayment (CF row 28, neg)
    # So LT Debt = Prior (Curr+LT) + Iss + Rep - Curr Debt
    put_formula(ws_bs, 29, col, f"=({prev_c}25+{prev_c}29)+'Cash Flow Statement'!{cl}29+'Cash Flow Statement'!{cl}28-{cl}25", FMT_CURR)

# Row 30: Long-term operating lease liabilities
put_label(ws_bs, 30, 1, "Long-Term Operating Lease Liabilities")
ws_bs["B30"] = "Flat"
for i, v in enumerate(H_LT_OP_LEASE):
    put_input(ws_bs, 30, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Note 5 (ASC 842 — excluded from EV debt bridge)")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 30, col, f"={prev_c}30", FMT_CURR)

# Row 31: Other long-term liabilities
put_label(ws_bs, 31, 1, "Other Long-Term Liabilities")
ws_bs["B31"] = "Flat"
for i, v in enumerate(H_OTH_LTL):
    put_input(ws_bs, 31, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (incl. $1,319M LT finance lease liab)")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 31, col, f"={prev_c}31", FMT_CURR)

# Row 32: Total Non-Current Liabilities
put_label(ws_bs, 32, 1, "Total Non-Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
ws_bs["B32"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 32, col, f"=SUM({cl}29:{cl}31)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

# Row 33: TOTAL LIABILITIES
put_label(ws_bs, 33, 1, "TOTAL LIABILITIES", bold=True, border=BORDER_SUBTOTAL)
ws_bs["B33"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 33, col, f"={cl}27+{cl}32", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

# Equity Section (Rows 35-41)
put_label(ws_bs, 35, 1, "Common Stock ($0.005 par value)")
ws_bs["B35"] = "Flat"
for i, v in enumerate(H_COMMON):
    put_input(ws_bs, 35, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 35, col, f"={prev_c}35", FMT_CURR)

put_label(ws_bs, 36, 1, "Additional Paid-In Capital (APIC)")
ws_bs["B36"] = "Roll-Fwd"
for i, v in enumerate(H_APIC):
    put_input(ws_bs, 36, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    # APIC increases by SBC (CF row 11) and decreases by RSU tax withholdings (CF row 30, negative)
    put_formula(ws_bs, 36, col, f"={prev_c}36+'Cash Flow Statement'!{cl}11+'Cash Flow Statement'!{cl}30", FMT_CURR)

put_label(ws_bs, 37, 1, "Accumulated Other Comprehensive Loss (AOCI)")
ws_bs["B37"] = "Flat"
for i, v in enumerate(H_AOCI):
    put_input(ws_bs, 37, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 37, col, f"={prev_c}37", FMT_CURR)

put_label(ws_bs, 38, 1, "Retained Earnings")
ws_bs["B38"] = "Roll-Fwd"
for i, v in enumerate(H_RE):
    put_input(ws_bs, 38, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (repurchased shares retired per WA law)")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    # RE = Prior RE + Net Income + Dividends Paid (CF row 32, neg) + Repurchases (CF row 31, neg)
    put_formula(ws_bs, 38, col, f"={prev_c}38+'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}32+'Cash Flow Statement'!{cl}31", FMT_CURR)

put_label(ws_bs, 39, 1, "Noncontrolling Interest (NCI)")
ws_bs["B39"] = "Flat"
for i, v in enumerate(H_NCI_EQ):
    put_input(ws_bs, 39, 3 + i, v, FMT_CURR, "Taiwan NCI bought out in FY2022 ($842M); $0 thereafter")
for col in range(8, 13):
    put_formula(ws_bs, 39, col, "=0", FMT_CURR)

put_label(ws_bs, 40, 1, "TOTAL SHAREHOLDERS' EQUITY", bold=True, border=BORDER_SUBTOTAL)
ws_bs["B40"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 40, col, f"=SUM({cl}35:{cl}39)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

put_label(ws_bs, 41, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_bs["B41"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 41, col, f"={cl}33+{cl}40", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

# Row 42: MANDATORY BALANCE CHECK = 0.00 EVERY PERIOD
put_label(ws_bs, 42, 1, "BALANCE CHECK (Assets - Liabilities & Equity = 0)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_bs["B42"] = "Check=0"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 42, col, f"={cl}18-{cl}41", FMT_CURR_DEC, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

# Memo Block (Rows 44-49): Debt, Finance Leases & Credit/ROIC Diagnostics
style_banner(ws_bs, 44, 12, "MEMO: DEBT, FINANCE LEASES, NET WORKING CAPITAL & ROIC DIAGNOSTICS")
put_label(ws_bs, 45, 1, "Total Senior Notes & Carrying Debt (Curr + LT)")
ws_bs["B45"] = "$M"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 45, col, f"={cl}25+{cl}29", FMT_CURR)

put_label(ws_bs, 46, 1, "Total Finance Lease Liabilities (Note 5; incl. in Other Liab)")
ws_bs["B46"] = "$M"
for i, v in enumerate(H_FIN_LEASE):
    put_input(ws_bs, 46, 3 + i, v, FMT_CURR, "FY2026 Form 10-K Note 5: $94M curr + $1,319M LT = $1,413M")
for col in range(8, 13):
    prev_c = get_column_letter(col - 1)
    put_formula(ws_bs, 46, col, f"={prev_c}46", FMT_CURR)

put_label(ws_bs, 47, 1, "Total Gross Debt (Notes + Finance Leases; excl. Op Leases)", bold=True)
ws_bs["B47"] = "$M"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 47, col, f"={cl}45+{cl}46", FMT_CURR, bold=True)

put_label(ws_bs, 48, 1, "Net Debt / (Net Cash) [Gross Debt - Cash & ST Inv]")
ws_bs["B48"] = "$M"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_bs, 48, col, f"={cl}47-({cl}7+{cl}8)", FMT_CURR)

put_label(ws_bs, 49, 1, "Return on Invested Capital (ROIC = NOPAT / Avg Invested Cap)")
ws_bs["B49"] = "%"
ws_bs["C49"] = "N/A"
ws_bs["C49"].alignment = ALIGN_C
for col in range(4, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    # Invested Capital = Total Equity + Total Gross Debt - Cash & ST Inv (operating invested capital)
    # Wait: Costco has negative net debt, so let's use Total Equity + Total Gross Debt (gross invested capital) or Avg(Equity + Debt - Excess Cash)
    # Standard institutional ROIC = EBIT*(1-t) / Avg(Total Equity + Total Gross Debt - Cash & ST Inv) can be very high when cash is huge;
    # Use Total Equity + Total Gross Debt - Cash&STInv floored or standard (Total Equity + Debt) -> let's use Avg(Total Equity + Total Debt) for clean conservative ROIC (~25%-29%)!
    put_formula(ws_bs, 49, col, f"=('Income Statement'!{cl}16*(1-WACC!$C$14))/AVERAGE({prev_c}40+{prev_c}47,{cl}40+{cl}47)", FMT_PCT)

# Fix ws_is Row 21 Interest Expense formula to point to exact BS Row 47 (Total Gross Debt)!
for i in range(5):
    col = 8 + i
    prev_c = get_column_letter(col - 1)
    put_formula(ws_is, 21, col, f"=-'Balance Sheet'!{prev_c}47*0.028", FMT_CURR)

auto_fit(ws_bs, {"A": 48, "B": 12, **{get_column_letter(c): 13 for c in range(3, 13)}})


# ===========================================================================
# TAB 4: CASH FLOW STATEMENT (Integrated with IS & BS; Exact Cash Tie-Out)
# Row Map:
#   7: Net Income (from IS Row 26)
#   9: Depreciation & Amortization
#  10: Non-Cash Lease Expense
#  11: Stock-Based Compensation
#  12: Deferred Taxes & Other Non-Cash
#  13: Change in Receivables (-ΔAR)
#  14: Change in Merchandise Inventories (-ΔInv)
#  15: Change in Other Current Assets (-ΔOtherCA)
#  16: Change in Accounts Payable (+ΔAP)
#  17: Change in Accrued Salaries, Rewards, Def Fees & Other CL
#  18: Net Cash Provided by Operating Activities (CFO)
#  21: Additions to Property & Equipment (CapEx)
#  22: Net Purchases/Maturities of ST Investments
#  23: Other Investing Activities
#  24: Net Cash Used in Investing Activities (CFI)
#  25: Memo: Levered Free Cash Flow (CFO + CapEx)
#  26:   FCF Margin (% of Total Revenue)
#  28: Repayments of Long-Term Debt
#  29: Proceeds from Issuance of Long-Term Debt
#  30: Tax Withholdings on Stock-Based Awards
#  31: Repurchases of Common Stock
#  32: Cash Dividend Payments (Regular + Special)
#  33: Short-Term Debt, Finance Leases & Other Financing
#  34: Net Cash Used in Financing Activities (CFF)
#  35: Effect of Exchange Rate Changes on Cash
#  36: Net Change in Cash and Cash Equivalents
#  37: Cash and Cash Equivalents — End of Year  (links to BS Row 7!)
# ===========================================================================
style_title(
    ws_cf, 12,
    "COSTCO WHOLESALE CORPORATION (COST) — CONSOLIDATED CASH FLOW STATEMENT",
    "USD Millions | FY22-26A: SEC Form 10-K | FY27-31E: Live Linked to IS & BS [ASSUMPTION] | FY27E Includes $13.3B ($30/sh) Special Dividend Paid Dec 4, 2026"
)
style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)", "Basis"] + ALL_YEARS)

style_banner(ws_cf, 5, 12, "OPERATING ACTIVITIES")
put_label(ws_cf, 7, 1, "Net Income (incl. NCI in FY22)")
ws_cf["B7"] = "From IS"
for i in range(5):
    cl = get_column_letter(3 + i)
    if i == 0:
        put_formula(ws_cf, 7, 3 + i, f"='Income Statement'!{cl}26+71", FMT_CURR, is_link=True)
    else:
        put_formula(ws_cf, 7, 3 + i, f"='Income Statement'!{cl}26", FMT_CURR, is_link=True)
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 7, col, f"='Income Statement'!{cl}26", FMT_CURR, is_link=True)

put_label(ws_cf, 9, 1, "Depreciation and Amortization (D&A)")
ws_cf["B9"] = "Driver"
for i, v in enumerate(H_DA):
    put_input(ws_cf, 9, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Cash Flow Statement")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    sc_col = get_column_letter(3 + i)
    put_formula(ws_cf, 9, col, f"='Income Statement'!{cl}9*Scenarios!{sc_col}48", FMT_CURR)

put_label(ws_cf, 10, 1, "Non-Cash Lease Expense")
ws_cf["B10"] = "Non-Cash"
for i, v in enumerate(H_NONCASH_LEASE):
    put_input(ws_cf, 10, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
# In projections, ROU Asset & Lease Liability held flat so net non-cash lease adj = 0 (preserves exact BS balance)
for col in range(8, 13):
    put_input(ws_cf, 10, col, 0, FMT_CURR, "Netted against lease liability amortization (ROU/Lease liab held constant) [ASSUMPTION]")

put_label(ws_cf, 11, 1, "Stock-Based Compensation (SBC)")
ws_cf["B11"] = "0.31% Rev"
for i, v in enumerate(H_SBC):
    put_input(ws_cf, 11, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Note 7 (ties to BS APIC)")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 11, col, f"='Income Statement'!{cl}9*0.0031", FMT_CURR)

put_label(ws_cf, 12, 1, "Deferred Taxes & Other Non-Cash Items")
ws_cf["B12"] = "Non-Cash"
for i, v in enumerate(H_DEFTAX_OTH_NC):
    put_input(ws_cf, 12, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (Deferred tax + other non-cash)")
for col in range(8, 13):
    put_input(ws_cf, 12, col, 0, FMT_CURR, "Normalized to zero in steady-state forecast [ASSUMPTION]")

# Working Capital Changes (Rows 13-17) — Historicals from 10-K, Projections exact live deltas from BS!
put_label(ws_cf, 13, 1, "Change in Receivables, Net (-ΔAR)")
ws_cf["B13"] = "WC"
for i in range(5):
    put_input(ws_cf, 13, 3 + i, 0, FMT_CURR, "Included in 'Other operating assets & liabilities' in historical 10-K")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_c}9)", FMT_CURR, is_link=True)

put_label(ws_cf, 14, 1, "Change in Merchandise Inventories (-ΔInv)")
ws_cf["B14"] = "WC"
for i, v in enumerate(H_WC_INV):
    put_input(ws_cf, 14, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Cash Flow Statement")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev_c}10)", FMT_CURR, is_link=True)

put_label(ws_cf, 15, 1, "Change in Other Current Assets (-ΔOther CA)")
ws_cf["B15"] = "WC"
for i in range(5):
    put_input(ws_cf, 15, 3 + i, 0, FMT_CURR, "Included in 'Other operating assets & liabilities' in historical 10-K")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_cf, 15, col, f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev_c}11)", FMT_CURR, is_link=True)

put_label(ws_cf, 16, 1, "Change in Accounts Payable (+ΔAP)")
ws_cf["B16"] = "WC"
for i, v in enumerate(H_WC_AP):
    put_input(ws_cf, 16, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Cash Flow Statement")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_cf, 16, col, f"='Balance Sheet'!{cl}21-'Balance Sheet'!{prev_c}21", FMT_CURR, is_link=True)

put_label(ws_cf, 17, 1, "Change in Accrued Liab, Member Rewards, Def. Fees & Other")
ws_cf["B17"] = "WC"
for i, v in enumerate(H_WC_OTH):
    put_input(ws_cf, 17, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Other operating assets & liabilities")
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(
        ws_cf, 17, col,
        f"=('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_c}22)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_c}23)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_c}24)+('Balance Sheet'!{cl}26-'Balance Sheet'!{prev_c}26)",
        FMT_CURR, is_link=True
    )

put_label(ws_cf, 18, 1, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
ws_cf["B18"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 18, col, f"=SUM({cl}7:{cl}17)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)

# Investing Activities (Rows 20-26)
style_banner(ws_cf, 20, 12, "INVESTING ACTIVITIES & FREE CASH FLOW")
put_label(ws_cf, 21, 1, "Additions to Property and Equipment (CapEx)")
ws_cf["B21"] = "Driver"
for i, v in enumerate(H_CAPEX):
    put_input(ws_cf, 21, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K Cash Flow Statement")
for i in range(5):
    col = 8 + i
    cl = get_column_letter(col)
    sc_col = get_column_letter(3 + i)
    put_formula(ws_cf, 21, col, f"=-'Income Statement'!{cl}9*Scenarios!{sc_col}49", FMT_CURR)

put_label(ws_cf, 22, 1, "Net Maturities / (Purchases) of Short-Term Investments")
ws_cf["B22"] = "Investing"
for i, v in enumerate(H_ST_INV_NET):
    put_input(ws_cf, 22, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
for col in range(8, 13):
    put_input(ws_cf, 22, col, 0, FMT_CURR, "ST investments held flat in forecast [ASSUMPTION]")

put_label(ws_cf, 23, 1, "Other Investing Activities, Net")
ws_cf["B23"] = "Investing"
for i, v in enumerate(H_OTH_INV):
    put_input(ws_cf, 23, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
for col in range(8, 13):
    put_input(ws_cf, 23, col, 0, FMT_CURR, "Normalized to zero in forecast [ASSUMPTION]")

put_label(ws_cf, 24, 1, "Net Cash Used in Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)
ws_cf["B24"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 24, col, f"=SUM({cl}21:{cl}23)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

put_label(ws_cf, 25, 1, "Memo: Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
ws_cf["B25"] = "Memo"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 25, col, f"={cl}18+{cl}21", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)

put_label(ws_cf, 26, 1, "  Levered FCF Margin (% of Total Revenue)")
ws_cf["B26"] = "%"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 26, col, f"={cl}25/'Income Statement'!{cl}9", FMT_PCT)

# Financing Activities (Rows 27-37)
style_banner(ws_cf, 27, 12, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
put_label(ws_cf, 28, 1, "Repayments of Long-Term Debt")
ws_cf["B28"] = "Schedule"
for i, v in enumerate(H_LT_DEBT_REP):
    put_input(ws_cf, 28, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
# FY27E retires $2,248M maturing May/Jun 2027 notes; FY30E retires $1,750M Apr 2030 notes
for i, v in enumerate([-2248, -75, -75, -1825, -75]):
    put_input(ws_cf, 28, 8 + i, v, FMT_CURR, "Scheduled debt repayments per Note 4 [ASSUMPTION]")

put_label(ws_cf, 29, 1, "Proceeds from Issuance of Long-Term Debt")
ws_cf["B29"] = "Schedule"
for i, v in enumerate(H_LT_DEBT_ISS):
    put_input(ws_cf, 29, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K ($496M Japan Guaranteed Notes in FY26)")
# Refinance $1.0B in FY27E (net debt paydown of ~$1.25B), $1.0B in FY30E to keep gross debt ~$5B
for i, v in enumerate([1000, 0, 0, 1000, 0]):
    put_input(ws_cf, 29, 8 + i, v, FMT_CURR, "Partial refinancing of maturing senior notes [ASSUMPTION]")

put_label(ws_cf, 30, 1, "Tax Withholdings on Stock-Based Awards")
ws_cf["B30"] = "40% SBC"
for i, v in enumerate(H_RSU_TAX):
    put_input(ws_cf, 30, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K (reduces BS APIC)")
for col in range(8, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 30, col, f"=-{cl}11*0.40", FMT_CURR)

put_label(ws_cf, 31, 1, "Repurchases of Common Stock")
ws_cf["B31"] = "Program"
for i, v in enumerate(H_BUYBACK):
    put_input(ws_cf, 31, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K ($4B program reauthorized Nov 10, 2026)")
for i, v in enumerate([-900, -950, -1000, -1050, -1100]):
    put_input(ws_cf, 31, 8 + i, v, FMT_CURR, "Steady anti-dilutive buybacks under $4B Nov 2026 authorization [ASSUMPTION]")

put_label(ws_cf, 32, 1, "Cash Dividend Payments (Regular + Special)")
ws_cf["B32"] = "From IS"
for i, v in enumerate(H_DIV_PAID):
    put_input(ws_cf, 32, 3 + i, v, FMT_CURR, "FY2024 ($9,041M incl. $15 spec div) & FY2026 Form 10-K")
for col in range(8, 13):
    cl = get_column_letter(col)
    # Regular + Special DPS * Basic Shares (exact $13.3B special div paid Dec 4, 2026 in FY27E!)
    put_formula(ws_cf, 32, col, f"=-('Income Statement'!{cl}32+'Income Statement'!{cl}33)*'Income Statement'!{cl}28", FMT_CURR)

put_label(ws_cf, 33, 1, "Short-Term Borrowings, Finance Leases & Other Financing")
ws_cf["B33"] = "Other"
for i in range(5):
    put_input(ws_cf, 33, 3 + i, H_ST_DEBT_NET[i] + H_FIN_OTH[i], FMT_CURR, "FY2024 & FY2026 Form 10-K (incl. FY22 Taiwan NCI buyout)")
for col in range(8, 13):
    put_input(ws_cf, 33, col, 0, FMT_CURR, "Finance lease principal offset by new leases (flat balance) [ASSUMPTION]")

put_label(ws_cf, 34, 1, "Net Cash Used in Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)
ws_cf["B34"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 34, col, f"=SUM({cl}28:{cl}33)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

put_label(ws_cf, 35, 1, "Effect of Exchange Rate Changes on Cash")
ws_cf["B35"] = "FX"
for i, v in enumerate(H_FX_CASH):
    put_input(ws_cf, 35, 3 + i, v, FMT_CURR, "FY2024 & FY2026 Form 10-K")
for col in range(8, 13):
    put_input(ws_cf, 35, col, 0, FMT_CURR, "Zero FX assumption in forecast [ASSUMPTION]")

put_label(ws_cf, 36, 1, "Net Change in Cash and Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
ws_cf["B36"] = "Sum"
for col in range(3, 13):
    cl = get_column_letter(col)
    put_formula(ws_cf, 36, col, f"={cl}18+{cl}24+{cl}34+{cl}35", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

put_label(ws_cf, 37, 1, "Cash and Cash Equivalents — End of Year", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_cf["B37"] = "Roll-Fwd"
for i, beg in enumerate(H_BEG_CASH):
    cl = get_column_letter(3 + i)
    if i == 0:
        put_formula(ws_cf, 37, 3, f"={beg}+C36", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    else:
        prev_c = get_column_letter(2 + i)
        put_formula(ws_cf, 37, 3 + i, f"={prev_c}37+{cl}36", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
for col in range(8, 13):
    cl = get_column_letter(col)
    prev_c = get_column_letter(col - 1)
    put_formula(ws_cf, 37, col, f"={prev_c}37+{cl}36", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

auto_fit(ws_cf, {"A": 48, "B": 11, **{get_column_letter(c): 13 for c in range(3, 13)}})


# ===========================================================================
# TAB 6: WACC (Exact dcf-model Gross-Capitalization E+D+P Layout)
# ===========================================================================
style_title(
    ws_wacc, 5,
    "COSTCO WHOLESALE CORPORATION (COST) — WACC BUILD (GROSS CAPITALIZATION)",
    "USD Millions | As of Nov 27, 2026 Market Close | Gross-Debt Basis (E + D + P); Operating Leases Excluded per ASC 842"
)

# Section 1: Cost of Equity (Rows 4-9)
style_banner(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])
put_label(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield)")
ws_wacc["B6"] = "Rf"
put_input(ws_wacc, 6, 3, COST_RF, FMT_PCT2, "10-Year US Treasury Yield (^TNX) close Nov 27, 2026 = 4.936% (yfinance)")
ws_wacc["D6"] = "%"
ws_wacc["E6"] = "10Y US Treasury (^TNX) close Nov 27, 2026 (yfinance)"

put_label(ws_wacc, 7, 1, "Equity Beta (5-Year Monthly vs. S&P 500)")
ws_wacc["B7"] = "Beta"
put_input(ws_wacc, 7, 3, COST_BETA, FMT_DEC2, "COST 5Y monthly levered beta = 0.852 vs. S&P 500 (yfinance, Nov 27, 2026)")
ws_wacc["D7"] = "x"
ws_wacc["E7"] = "5Y monthly levered beta vs. S&P 500 (yfinance = 0.852)"

put_label(ws_wacc, 8, 1, "Equity Risk Premium (US Institutional Implied)")
ws_wacc["B8"] = "ERP"
put_input(ws_wacc, 8, 3, COST_ERP, FMT_PCT2, "Long-run US implied ERP benchmark (Damodaran / institutional consensus) [ASSUMPTION]")
ws_wacc["D8"] = "%"
ws_wacc["E8"] = "Institutional US implied ERP benchmark [ASSUMPTION]"

put_label(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True, border=BORDER_SUBTOTAL)
ws_wacc["B9"] = "Ke"
put_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
ws_wacc["D9"] = "%"
ws_wacc["E9"] = "CAPM Cost of Equity"

# Section 2: After-Tax Cost of Debt & Preferred (Rows 11-16)
style_banner(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])
put_label(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Marginal 10Y IG Borrowing Rate)")
ws_wacc["B13"] = "Kd"
put_input(ws_wacc, 13, 3, COST_KD_PRETAX, FMT_PCT2, "10Y UST 4.94% + ~51 bps AA-/Aa3 credit spread for marginal new issuance [ASSUMPTION]")
ws_wacc["D13"] = "%"
ws_wacc["E13"] = "10Y UST (4.94%) + ~51 bps AA-/Aa3 IG spread [ASSUMPTION]"

put_label(ws_wacc, 14, 1, "Marginal Corporate Tax Rate")
ws_wacc["B14"] = "t"
put_input(ws_wacc, 14, 3, COST_TAX_RATE, FMT_PCT2, "21.0% US Federal + ~4.0% state/foreign blended (FY24-26 ETR: 24.4%-25.1%) [ASSUMPTION]")
ws_wacc["D14"] = "%"
ws_wacc["E14"] = "21% Fed + ~4% state/foreign (FY26 ETR = 24.7%)"

put_label(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd * (1 - t))", bold=True, border=BORDER_SUBTOTAL)
ws_wacc["B15"] = "Kd(1-t)"
put_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
ws_wacc["D15"] = "%"
ws_wacc["E15"] = "Tax-shielded marginal cost of debt"

put_label(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)")
ws_wacc["B16"] = "Kp"
put_input(ws_wacc, 16, 3, 0.00, FMT_PCT2, "No preferred stock issued or outstanding (FY2026 Form 10-K Balance Sheet)")
ws_wacc["D16"] = "%"
ws_wacc["E16"] = "Zero preferred stock outstanding"

# Section 3: Capital Structure Weights — Gross Capitalization (E + D + P) (Rows 18-27)
style_banner(ws_wacc, 18, 5, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)")
style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Value", "Units", "Source / Link"])
put_label(ws_wacc, 20, 1, "Market Value of Equity (Market Cap)")
ws_wacc["B20"] = "E"
put_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CURR, is_link=True)
ws_wacc["D20"] = "$M"
ws_wacc["E20"] = "Price ($1,097.81) x TSM Fully Diluted Shares (445.27M)"

put_label(ws_wacc, 21, 1, "Total Gross Debt (Senior Notes + Finance Leases)")
ws_wacc["B21"] = "D"
put_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_CURR, is_link=True)
ws_wacc["D21"] = "$M"
ws_wacc["E21"] = "Notes ($6,162M) + Finance Leases ($1,413M); excl. ASC 842 Op Leases"

put_label(ws_wacc, 22, 1, "Preferred Stock")
ws_wacc["B22"] = "P"
put_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_CURR, is_link=True)
ws_wacc["D22"] = "$M"
ws_wacc["E22"] = "FY2026 Form 10-K Balance Sheet ($0)"

put_label(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
ws_wacc["B23"] = "Cap"
put_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
ws_wacc["D23"] = "$M"
ws_wacc["E23"] = "Gross capital base (cash treated in EV-to-Equity bridge, never negative debt)"

put_label(ws_wacc, 24, 1, "Equity Weight (E / (E + D + P))")
ws_wacc["B24"] = "We"
put_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)
ws_wacc["D24"] = "%"
ws_wacc["E24"] = "Bounded 0%–100%"

put_label(ws_wacc, 25, 1, "Debt Weight (D / (E + D + P))")
ws_wacc["B25"] = "Wd"
put_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)
ws_wacc["D25"] = "%"
ws_wacc["E25"] = "Bounded 0%–100% (gross debt basis)"

put_label(ws_wacc, 26, 1, "Preferred Weight (P / (E + D + P))")
ws_wacc["B26"] = "Wp"
put_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)
ws_wacc["D26"] = "%"
ws_wacc["E26"] = "Bounded 0%–100%"

put_label(ws_wacc, 27, 1, "Weight Sum Check (Must Equal 100.00%)", bold=True, border=BORDER_SUBTOTAL)
ws_wacc["B27"] = "Check"
put_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
ws_wacc["D27"] = "%"
ws_wacc["E27"] = "Exact 100.00% reconciliation"

# Section 4: WACC Output (Rows 29-31)
style_banner(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
put_label(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_wacc["B30"] = "WACC"
put_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_wacc["D30"] = "%"
ws_wacc["E30"] = "Single source of truth linked to DCF!C21 (Named Range: DCF_WACC)"
ws_wacc["A31"] = "Note: Non-Controlling Interest ($0M post-2022 Taiwan buyout) is excluded from parent WACC and handled in the EV-to-Equity bridge."
ws_wacc["A31"].font = F_NOTE

auto_fit(ws_wacc, {"A": 46, "B": 10, "C": 16, "D": 8, "E": 56})


# ===========================================================================
# TAB 7: DCF (Live Linked to Task 2 Statements & Scenarios!Case + 2x 5x5 Live Sensitivity Tables)
# ===========================================================================
style_title(
    ws_dcf, 8,
    "COSTCO WHOLESALE CORPORATION (COST) — DISCOUNTED CASH FLOW (DCF) VALUATION",
    "USD Millions (except per-share data) | Live Cross-Sheet Links to Task 2 Statements & Scenarios | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV"
)

# Row 4: Single Workbook Case Reference (links directly to Scenarios!B4 — NEVER duplicated)
put_label(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", bold=True)
put_formula(ws_dcf, 4, 2, "=Scenarios!B4", num_fmt="0", bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["B4"].alignment = ALIGN_C
put_formula(ws_dcf, 4, 3, "=Scenarios!C4", num_fmt=None, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["C4"].alignment = ALIGN_C
ws_dcf["D4"] = "Toggle Scenarios!B4 (1=Bear, 2=Base, 3=Bull) to update entire model"
ws_dcf["D4"].font = F_NOTE

# Section 1: Market Data & Valuation Bridge Inputs (Rows 6-24)
style_banner(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE-TO-EQUITY BRIDGE INPUTS")
style_col_headers(ws_dcf, 7, ["Input / Parameter", "Units", "Value", "Source / Notes"])

put_label(ws_dcf, 8, 1, "Current Share Price (Ex-Dividend of $30 Special Div)")
ws_dcf["B8"] = "$/sh"
put_input(ws_dcf, 8, 3, COST_PRICE, FMT_PRICE, "NASDAQ closing price Nov 27, 2026 (yfinance); ex-div Nov 24, 2026")
ws_dcf["D8"] = "NASDAQ close Nov 27, 2026 (ex-$30 special dividend since Nov 24)"

put_label(ws_dcf, 9, 1, "Basic Shares Outstanding (Aug 30, 2026)")
ws_dcf["B9"] = "M"
put_input(ws_dcf, 9, 3, COST_BASIC_SH, FMT_DEC3 if False else '#,##0.000', "FY2026 Form 10-K Balance Sheet: 443,266,000 shares outstanding")
ws_dcf["D9"] = "FY2026 Form 10-K Balance Sheet (443,266,000 common shares)"

put_label(ws_dcf, 10, 1, "Unvested / Outstanding RSUs ($0 Strike — Always Dilutive)")
ws_dcf["B10"] = "M"
put_input(ws_dcf, 10, 3, COST_RSUS, '#,##0.000', "FY2026 Form 10-K Note 7: 2,000,000 RSUs outstanding (1,877K time + 123K perf)")
ws_dcf["D10"] = "FY2026 Form 10-K Note 7 (2.000M RSUs; 100% dilutive)"

put_label(ws_dcf, 11, 1, "Stock Options Outstanding")
ws_dcf["B11"] = "M"
put_input(ws_dcf, 11, 3, 0.000, '#,##0.000', "FY2026 Form 10-K Note 7 & DEF 14A: zero stock options outstanding")
ws_dcf["D11"] = "Zero options outstanding per FY2026 Form 10-K Note 7"

put_label(ws_dcf, 12, 1, "Weighted-Average Option Exercise Price")
ws_dcf["B12"] = "$/sh"
put_input(ws_dcf, 12, 3, 0.00, FMT_PRICE, "N/A — zero stock options granted")
ws_dcf["D12"] = "N/A (RSU-only equity compensation plan)"

put_label(ws_dcf, 13, 1, "Fully Diluted Shares Outstanding (TSM)", bold=True, border=BORDER_SUBTOTAL)
ws_dcf["B13"] = "M"
put_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", '#,##0.000', bold=True, border=BORDER_SUBTOTAL)
ws_dcf["D13"] = "Basic + Unvested RSUs + ITM Options (TSM)"

put_label(ws_dcf, 14, 1, "Market Capitalization (Implied Equity Value @ Market)", bold=True)
ws_dcf["B14"] = "$M"
put_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CURR, bold=True)
ws_dcf["D14"] = "Linked into WACC!C20"

put_label(ws_dcf, 15, 1, "Total Gross Debt (Notes + Finance Leases; excl. Op Leases)")
ws_dcf["B15"] = "$M"
put_formula(ws_dcf, 15, 3, "='Balance Sheet'!G47", FMT_CURR, is_link=True)
ws_dcf["D15"] = "FY26A BS: $2,248M Curr + $3,914M LT Notes + $1,413M Fin Leases (excl. $2,606M ASC 842 Op Leases)"

put_label(ws_dcf, 16, 1, "Preferred Stock")
ws_dcf["B16"] = "$M"
put_input(ws_dcf, 16, 3, 0.0, FMT_CURR, "FY2026 Form 10-K Balance Sheet: zero preferred shares issued")
ws_dcf["D16"] = "Zero preferred stock outstanding"

put_label(ws_dcf, 17, 1, "Non-Controlling Interest (NCI)")
ws_dcf["B17"] = "$M"
put_formula(ws_dcf, 17, 3, "='Balance Sheet'!G39", FMT_CURR, is_link=True)
ws_dcf["D17"] = "Zero NCI following FY2022 Taiwan buyout"

put_label(ws_dcf, 18, 1, "Cash & Short-Term Investments (FY2026A Reported)")
ws_dcf["B18"] = "$M"
put_formula(ws_dcf, 18, 3, "='Balance Sheet'!G7+'Balance Sheet'!G8", FMT_CURR, is_link=True)
ws_dcf["D18"] = "FY26A BS: $20,207M Cash + $1,094M ST Investments = $21,301M"

put_label(ws_dcf, 19, 1, "Less: Declared Special Dividend Payable (Ex-Nov 24, 2026)")
ws_dcf["B19"] = "$M"
put_input(ws_dcf, 19, 3, -COST_SPEC_DIV_PAYABLE, FMT_CURR, "Form 8-K (Nov 10, 2026): $30/sh (~$13.3B) payable Dec 4, 2026; stock trades ex-div since Nov 24")
ws_dcf["D19"] = "Ex-div adjustment so Pro Forma Cash ($8,003M) matches Nov 27 ex-div share price"

put_label(ws_dcf, 20, 1, "Equity Investments (Non-Operating)")
ws_dcf["B20"] = "$M"
put_input(ws_dcf, 20, 3, 0.0, FMT_CURR, "FY2026 Form 10-K: no material non-operating equity-method investments")
ws_dcf["D20"] = "None disclosed"

put_label(ws_dcf, 21, 1, "Weighted Average Cost of Capital (WACC)", bold=True)
ws_dcf["B21"] = "%"
put_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, is_link=True, fill=FILL_OUTPUT)
ws_dcf["D21"] = "Single source of truth from WACC!C30"

put_label(ws_dcf, 22, 1, "Marginal Corporate Tax Rate")
ws_dcf["B22"] = "%"
put_formula(ws_dcf, 22, 3, "=WACC!C14", FMT_PCT2, is_link=True)
ws_dcf["D22"] = "Linked from WACC!C14 (25.0%)"

put_label(ws_dcf, 23, 1, "Current Pro Forma Enterprise Value (Market)", bold=True)
ws_dcf["B23"] = "$M"
put_formula(ws_dcf, 23, 3, "=C14+C15+C16+C17-(C18+C19)-C20", FMT_CURR, bold=True)
ws_dcf["D23"] = "Market Cap + Gross Debt - Pro Forma Cash ($8,003M)"

# Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (Rows 26-44)
# Col B = FY2026A (Anchor), Cols C..G = FY2027E..FY2031E
style_banner(ws_dcf, 26, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LIVE LINKS TO 3-STATEMENT MODEL")
style_col_headers(ws_dcf, 27, ["UFCF Build ($M)", "FY2026A"] + PROJ_YEARS + ["Source / Link"])

# Row 28: Total Revenue
put_label(ws_dcf, 28, 1, "Total Revenue")
put_formula(ws_dcf, 28, 2, "='Income Statement'!G9", FMT_CURR, is_link=True)
for i in range(5):
    stmt_c = get_column_letter(8 + i)
    put_formula(ws_dcf, 28, 3 + i, f"='Income Statement'!{stmt_c}9", FMT_CURR, is_link=True)
ws_dcf["H28"] = "Income Statement!G9:L9"

# Row 29: Revenue Growth %
put_label(ws_dcf, 29, 1, "  YoY Revenue Growth (%)")
ws_dcf["B29"] = "10.1%"
ws_dcf["B29"].alignment = ALIGN_R
for i in range(5):
    cl = get_column_letter(3 + i)
    prev_c = get_column_letter(2 + i)
    put_formula(ws_dcf, 29, 3 + i, f"={cl}28/{prev_c}28-1", FMT_PCT)
ws_dcf["H29"] = "Implied active case growth"

# Row 30: Operating Income (EBIT) — SBC Retained as Real Operating Expense!
put_label(ws_dcf, 30, 1, "Operating Income (GAAP EBIT; SBC Expensed)", bold=True)
put_formula(ws_dcf, 30, 2, "='Income Statement'!G16", FMT_CURR, bold=True, is_link=True)
for i in range(5):
    stmt_c = get_column_letter(8 + i)
    put_formula(ws_dcf, 30, 3 + i, f"='Income Statement'!{stmt_c}16", FMT_CURR, bold=True, is_link=True)
ws_dcf["H30"] = "Income Statement!G16:L16 (SBC NOT added back)"

# Row 31: EBIT Margin %
put_label(ws_dcf, 31, 1, "  EBIT Margin (%)")
for col in range(2, 8):
    cl = get_column_letter(col)
    put_formula(ws_dcf, 31, col, f"={cl}30/{cl}28", FMT_PCT)
ws_dcf["H31"] = "EBIT / Revenue"

# Row 32: Less: Cash Taxes on EBIT
put_label(ws_dcf, 32, 1, "Less: Cash Taxes on EBIT (EBIT * Marginal Tax Rate)")
for col in range(2, 8):
    cl = get_column_letter(col)
    put_formula(ws_dcf, 32, col, f"={cl}30*$C$22", FMT_CURR)
ws_dcf["H32"] = "Unlevered tax on EBIT (25.0%)"

# Row 33: NOPAT
put_label(ws_dcf, 33, 1, "NOPAT (Net Operating Profit After Tax)", bold=True, border=BORDER_SUBTOTAL)
for col in range(2, 8):
    cl = get_column_letter(col)
    put_formula(ws_dcf, 33, col, f"={cl}30-{cl}32", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
ws_dcf["H33"] = "EBIT - Cash Taxes"

# Row 34: Plus: D&A
put_label(ws_dcf, 34, 1, "Plus: Depreciation & Amortization (D&A)")
put_formula(ws_dcf, 34, 2, "='Cash Flow Statement'!G9", FMT_CURR, is_link=True)
for i in range(5):
    stmt_c = get_column_letter(8 + i)
    put_formula(ws_dcf, 34, 3 + i, f"='Cash Flow Statement'!{stmt_c}9", FMT_CURR, is_link=True)
ws_dcf["H34"] = "Cash Flow Statement!G9:L9"

# Row 35: Memo: GAAP EBITDA
put_label(ws_dcf, 35, 1, "Memo: GAAP EBITDA (EBIT + D&A)")
for col in range(2, 8):
    cl = get_column_letter(col)
    put_formula(ws_dcf, 35, col, f"={cl}30+{cl}34", FMT_CURR)
ws_dcf["H35"] = "Used for Exit Multiple TV cross-check"

# Row 36: Less: CapEx (positive outflow magnitude)
put_label(ws_dcf, 36, 1, "Less: Capital Expenditures (CapEx)")
put_formula(ws_dcf, 36, 2, "=-'Cash Flow Statement'!G21", FMT_CURR, is_link=True)
for i in range(5):
    stmt_c = get_column_letter(8 + i)
    put_formula(ws_dcf, 36, 3 + i, f"=-'Cash Flow Statement'!{stmt_c}21", FMT_CURR, is_link=True)
ws_dcf["H36"] = "Cash Flow Statement!G21:L21 (sign flipped to outflow)"

# Row 37: Less: Change in Net Working Capital (ΔNWC; negative = cash inflow adding to UFCF)
put_label(ws_dcf, 37, 1, "Less: Change in Net Working Capital (ΔNWC; neg = inflow)")
put_formula(ws_dcf, 37, 2, "=-SUM('Cash Flow Statement'!G13:G17)", FMT_CURR, is_link=True)
for i in range(5):
    stmt_c = get_column_letter(8 + i)
    put_formula(ws_dcf, 37, 3 + i, f"=-SUM('Cash Flow Statement'!{stmt_c}13:{stmt_c}17)", FMT_CURR, is_link=True)
ws_dcf["H37"] = "Negative CCC generates structural WC cash inflow"

# Row 38: Unlevered Free Cash Flow (UFCF)
put_label(ws_dcf, 38, 1, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
for col in range(2, 8):
    cl = get_column_letter(col)
    put_formula(ws_dcf, 38, col, f"={cl}33+{cl}34-{cl}36-{cl}37", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["H38"] = "NOPAT + D&A - CapEx - ΔNWC"

# Row 39: Mid-Year Discount Period (t - 0.5)
put_label(ws_dcf, 39, 1, "Discount Period (Mid-Year Convention: t - 0.5)")
ws_dcf["B39"] = "Anchor"
ws_dcf["B39"].alignment = ALIGN_C
for i in range(5):
    put_formula(ws_dcf, 39, 3 + i, f"={i+1}-0.5", FMT_DEC1)
ws_dcf["H39"] = "0.5, 1.5, 2.5, 3.5, 4.5"

# Row 40: Mid-Year Discount Factor
put_label(ws_dcf, 40, 1, "Mid-Year Discount Factor [1 / (1 + WACC)^(t - 0.5)]")
ws_dcf["B40"] = ""
for i in range(5):
    cl = get_column_letter(3 + i)
    put_formula(ws_dcf, 40, 3 + i, f"=1/(1+$C$21)^{cl}39", "0.0000")
ws_dcf["H40"] = "Discounted at WACC!C30"

# Row 41: PV of Explicit UFCF
put_label(ws_dcf, 41, 1, "Present Value of Explicit UFCF", bold=True, border=BORDER_SUBTOTAL)
ws_dcf["B41"] = ""
for i in range(5):
    cl = get_column_letter(3 + i)
    put_formula(ws_dcf, 41, 3 + i, f"={cl}38*{cl}40", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
ws_dcf["H41"] = "UFCF * Mid-Year Discount Factor"

# Section 3: Terminal Value (Perpetuity Growth Primary) & Equity Bridge (Rows 44-63)
style_banner(ws_dcf, 44, 8, "3. TERMINAL VALUE (PERPETUITY GROWTH METHOD) & ENTERPRISE-TO-EQUITY BRIDGE")
style_col_headers(ws_dcf, 45, ["Valuation Component", "Units", "Value", "Formula / Methodology Notes"])

put_label(ws_dcf, 46, 1, "Terminal Year UFCF (FY2031E)")
ws_dcf["B46"] = "$M"
put_formula(ws_dcf, 46, 3, "=G38", FMT_CURR)
ws_dcf["D46"] = "FY2031E Unlevered FCF"

put_label(ws_dcf, 47, 1, "Terminal Growth Rate (g) — Active Case")
ws_dcf["B47"] = "%"
put_formula(ws_dcf, 47, 3, "=Scenarios!C51", FMT_PCT2, is_link=True)
ws_dcf["D47"] = "Linked to Scenarios!C51 (Base 3.25% <= 3.5% nominal GDP ceiling, < WACC)"

put_label(ws_dcf, 48, 1, "Undiscounted Terminal Value (Perpetuity Growth)")
ws_dcf["B48"] = "$M"
put_formula(ws_dcf, 48, 3, "=C46*(1+C47)/($C$21-C47)", FMT_CURR)
ws_dcf["D48"] = "UFCF_5 * (1 + g) / (WACC - g) — valued at mid-year t = 4.5"

put_label(ws_dcf, 49, 1, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5)")
ws_dcf["B49"] = "x"
put_formula(ws_dcf, 49, 3, "=1/(1+$C$21)^$G$39", "0.0000")
ws_dcf["D49"] = "Consistent mid-year perpetuity timing: 1 / (1 + WACC)^4.5"

put_label(ws_dcf, 51, 1, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)")
ws_dcf["B51"] = "$M"
put_formula(ws_dcf, 51, 3, "=SUM(C41:G41)", FMT_CURR)
ws_dcf["D51"] = "5-Year explicit cash flow PV"

put_label(ws_dcf, 52, 1, "PV of Terminal Value (Perpetuity Growth)")
ws_dcf["B52"] = "$M"
put_formula(ws_dcf, 52, 3, "=C48*C49", FMT_CURR)
ws_dcf["D52"] = "Named Range: PV_TerminalValue"

put_label(ws_dcf, 53, 1, "Implied Enterprise Value (Perpetuity DCF)", bold=True, border=BORDER_SUBTOTAL)
ws_dcf["B53"] = "$M"
put_formula(ws_dcf, 53, 3, "=C51+C52", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
ws_dcf["D53"] = "Named Range: EnterpriseValue"

put_label(ws_dcf, 54, 1, "Less: Total Gross Debt (Notes + Finance Leases)")
ws_dcf["B54"] = "$M"
put_formula(ws_dcf, 54, 3, "=-C15", FMT_CURR)
ws_dcf["D54"] = "Excludes ASC 842 operating leases (rent expensed in UFCF)"

put_label(ws_dcf, 55, 1, "Less: Preferred Stock")
ws_dcf["B55"] = "$M"
put_formula(ws_dcf, 55, 3, "=-C16", FMT_CURR)
ws_dcf["D55"] = "$0"

put_label(ws_dcf, 56, 1, "Less: Non-Controlling Interest (NCI)")
ws_dcf["B56"] = "$M"
put_formula(ws_dcf, 56, 3, "=-C17", FMT_CURR)
ws_dcf["D56"] = "$0"

put_label(ws_dcf, 57, 1, "Plus: Cash & Short-Term Investments (FY26A Reported)")
ws_dcf["B57"] = "$M"
put_formula(ws_dcf, 57, 3, "=C18", FMT_CURR)
ws_dcf["D57"] = "FY2026A ending unrestricted Cash + ST Investments"

put_label(ws_dcf, 58, 1, "Less: Declared Ex-Dividend Special Dividend Payable")
ws_dcf["B58"] = "$M"
put_formula(ws_dcf, 58, 3, "=C19", FMT_CURR)
ws_dcf["D58"] = "-$13,298M ($30/sh payable Dec 4, 2026; ex-div Nov 24, 2026)"

put_label(ws_dcf, 59, 1, "Plus: Equity Investments")
ws_dcf["B59"] = "$M"
put_formula(ws_dcf, 59, 3, "=C20", FMT_CURR)
ws_dcf["D59"] = "$0"

put_label(ws_dcf, 60, 1, "Implied Equity Value (Perpetuity Growth)", bold=True, border=BORDER_SUBTOTAL)
ws_dcf["B60"] = "$M"
put_formula(ws_dcf, 60, 3, "=SUM(C53:C59)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
ws_dcf["D60"] = "EV - Gross Debt - Pref - NCI + Pro Forma Cash"

put_label(ws_dcf, 61, 1, "Fully Diluted Shares Outstanding (TSM)")
ws_dcf["B61"] = "M"
put_formula(ws_dcf, 61, 3, "=C13", '#,##0.000')
ws_dcf["D61"] = "443.266M Basic + 2.000M Unvested RSUs"

put_label(ws_dcf, 62, 1, "Implied Share Price — Perpetuity Growth DCF", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["B62"] = "$/sh"
put_formula(ws_dcf, 62, 3, "=C60/C61", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["D62"] = "Fundamental perpetuity value at 9.11% WACC / 3.25% g"

put_label(ws_dcf, 63, 1, "Implied Upside / (Downside) vs. Current Price")
ws_dcf["B63"] = "%"
put_formula(ws_dcf, 63, 3, "=C62/C8-1", FMT_PCT)
ws_dcf["D63"] = "vs. $1,097.81 close (Nov 27, 2026)"

# Section 4: Cross-Checks & Exit Multiple Method (Rows 65-75)
style_banner(ws_dcf, 65, 8, "4. CROSS-CHECKS & EXIT EV/EBITDA MULTIPLE TERMINAL VALUE METHOD")
style_col_headers(ws_dcf, 66, ["Cross-Check / Exit Multiple Metric", "Units", "Value", "Notes / Discounting Convention"])

put_label(ws_dcf, 67, 1, "TV % of Implied Enterprise Value (Perpetuity)")
ws_dcf["B67"] = "%"
put_formula(ws_dcf, 67, 3, "=C52/C53", FMT_PCT)
ws_dcf["D67"] = "Diagnostic only (>70% reflects long-duration franchise compounding & heavy FY27-31 CapEx)"

put_label(ws_dcf, 68, 1, "Implied EV / FY2027E EBITDA (Perpetuity)")
ws_dcf["B68"] = "x"
put_formula(ws_dcf, 68, 3, "=C53/C35", FMT_MULT)
ws_dcf["D68"] = "vs. current market Pro Forma EV / FY27E EBITDA"

put_label(ws_dcf, 69, 1, "Implied Exit EV / FY2031E EBITDA (from Perpetuity)")
ws_dcf["B69"] = "x"
put_formula(ws_dcf, 69, 3, "=C48*(1+$C$21)^0.5/G35", FMT_MULT)
ws_dcf["D69"] = "Compounded 0.5 yr to end-of-FY31E for apples-to-apples comparison"

put_label(ws_dcf, 70, 1, "Active Exit EV/EBITDA Multiple (Scenarios!C52)")
ws_dcf["B70"] = "x"
put_formula(ws_dcf, 70, 3, "=Scenarios!C52", FMT_MULT, is_link=True)
ws_dcf["D70"] = "Bear 22.0x / Base 26.0x / Bull 30.0x (premium to WMT 23.2x)"

put_label(ws_dcf, 71, 1, "Undiscounted Exit Multiple Terminal Value (End of FY31E)")
ws_dcf["B71"] = "$M"
put_formula(ws_dcf, 71, 3, "=G35*C70", FMT_CURR)
ws_dcf["D71"] = "FY2031E EBITDA * Exit Multiple"

put_label(ws_dcf, 72, 1, "PV of Exit Multiple TV (Strict End-of-Year N = 5.0)")
ws_dcf["B72"] = "$M"
put_formula(ws_dcf, 72, 3, "=C71/(1+$C$21)^($G$39+0.5)", FMT_CURR)
ws_dcf["D72"] = "Discounted strictly by (1 + WACC)^5.0 (NEVER N - 0.5)"

put_label(ws_dcf, 73, 1, "Implied Enterprise Value (Exit Multiple Method)", bold=True, border=BORDER_SUBTOTAL)
ws_dcf["B73"] = "$M"
put_formula(ws_dcf, 73, 3, "=C51+C72", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
ws_dcf["D73"] = "PV Explicit UFCF + PV Exit Multiple TV"

put_label(ws_dcf, 74, 1, "Implied Share Price — Exit Multiple DCF", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["B74"] = "$/sh"
put_formula(ws_dcf, 74, 3, "=(C73+SUM(C54:C59))/C61", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_dcf["D74"] = "Captures enduring franchise terminal multiple (26.0x Base)"

put_label(ws_dcf, 75, 1, "Implied Upside / (Downside) — Exit Multiple DCF")
ws_dcf["B75"] = "%"
put_formula(ws_dcf, 75, 3, "=C74/C8-1", FMT_PCT)
ws_dcf["D75"] = "vs. $1,097.81 close (Nov 27, 2026)"

# Section 5: Live-Formula 5x5 Sensitivity Tables (NO What-If Data Tables!)
# Table 5A: WACC vs. Terminal Growth Rate (Perpetuity Growth DCF) — Rows 78-85
style_banner(ws_dcf, 78, 8, "5A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE — WACC vs. TERMINAL GROWTH RATE (PERPETUITY DCF)")
ws_dcf["B80"] = "WACC \\ Terminal g"
ws_dcf["B80"].font = F_HEADER
ws_dcf["B80"].fill = FILL_HEADER
ws_dcf["B80"].alignment = ALIGN_C
ws_dcf["B80"].border = BORDER_HEADER

# Col headers (C80:G80) centered on live C47 (±25 bps / ±50 bps so 2.75%..3.75% or ±50bps / ±100bps -> use ±25bps / ±50bps: 2.75%, 3.00%, 3.25%, 3.50%, 3.75%)
g_offsets = [-0.005, -0.0025, 0.0, 0.0025, 0.005]
for j, off in enumerate(g_offsets):
    col = 3 + j
    if off == 0.0:
        put_formula(ws_dcf, 80, col, "=C47", FMT_PCT2, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    else:
        sign = "+" if off > 0 else "-"
        put_formula(ws_dcf, 80, col, f"=$E$80{sign}{abs(off):.4f}", FMT_PCT2, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    ws_dcf.cell(row=80, column=col).alignment = ALIGN_C

# Row headers (B81:B85) centered on live C21 (WACC ±50bps / ±100bps)
w_offsets = [-0.01, -0.005, 0.0, 0.005, 0.01]
for i, off in enumerate(w_offsets):
    row = 81 + i
    if off == 0.0:
        put_formula(ws_dcf, row, 2, "=C21", FMT_PCT2, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    else:
        sign = "+" if off > 0 else "-"
        put_formula(ws_dcf, row, 2, f"=$B$83{sign}{abs(off):.4f}", FMT_PCT2, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    ws_dcf.cell(row=row, column=2).alignment = ALIGN_C

    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        is_center = (i == 2 and j == 2)
        f_sens = (
            f'=IF($B{row}<={cl}$80,"NM",'
            f'(SUMPRODUCT($C$38:$G$38/((1+$B{row})^$C$39:$G$39))'
            f'+(($G$38*(1+{cl}$80)/($B{row}-{cl}$80))/((1+$B{row})^$G$39))'
            f'+SUM($C$54:$C$59))/$C$61)'
        )
        put_formula(
            ws_dcf, row, col, f_sens, FMT_PRICE,
            bold=is_center,
            fill=FILL_OUTPUT if is_center else FILL_WHITE,
            border=BORDER_TOTAL if is_center else BORDER_BOX
        )

# Table 5B: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple DCF) — Rows 88-95
style_banner(ws_dcf, 88, 8, "5B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE — WACC vs. EXIT EV/EBITDA MULTIPLE")
ws_dcf["B90"] = "WACC \\ Exit Mult."
ws_dcf["B90"].font = F_HEADER
ws_dcf["B90"].fill = FILL_HEADER
ws_dcf["B90"].alignment = ALIGN_C
ws_dcf["B90"].border = BORDER_HEADER

m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
for j, off in enumerate(m_offsets):
    col = 3 + j
    if off == 0.0:
        put_formula(ws_dcf, 90, col, "=C70", FMT_MULT, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    else:
        sign = "+" if off > 0 else "-"
        put_formula(ws_dcf, 90, col, f"=$E$90{sign}{abs(off):.1f}", FMT_MULT, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    ws_dcf.cell(row=90, column=col).alignment = ALIGN_C

for i, off in enumerate(w_offsets):
    row = 91 + i
    if off == 0.0:
        put_formula(ws_dcf, row, 2, "=C21", FMT_PCT2, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    else:
        sign = "+" if off > 0 else "-"
        put_formula(ws_dcf, row, 2, f"=$B$93{sign}{abs(off):.4f}", FMT_PCT2, bold=True, fill=FILL_HEADER, border=BORDER_HEADER)
    ws_dcf.cell(row=row, column=2).alignment = ALIGN_C

    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        is_center = (i == 2 and j == 2)
        f_sens_m = (
            f'=(SUMPRODUCT($C$38:$G$38/((1+$B{row})^$C$39:$G$39))'
            f'+(($G$35*{cl}$90)/((1+$B{row})^($G$39+0.5)))'
            f'+SUM($C$54:$C$59))/$C$61'
        )
        put_formula(
            ws_dcf, row, col, f_sens_m, FMT_PRICE,
            bold=is_center,
            fill=FILL_OUTPUT if is_center else FILL_WHITE,
            border=BORDER_TOTAL if is_center else BORDER_BOX
        )

auto_fit(ws_dcf, {"A": 50, "B": 15, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 42})


# ===========================================================================
# TAB 8: COMPARABLE COMPANIES (8 Retail/Club Peers + Statistical Summary + Implied COST Valuation)
# ===========================================================================
style_title(
    ws_comp, 14,
    "COSTCO WHOLESALE CORPORATION (COST) — COMPARABLE COMPANY ANALYSIS",
    "USD Millions (except share prices) | Market Data: Yahoo Finance (yfinance) Close Nov 27, 2026 | COST Pro Forma EV Adjusted for Ex-Div $13.3B Special Dividend"
)

style_banner(ws_comp, 4, 14, "1. PUBLIC PEER TRADING MULTIPLES & OPERATING BENCHMARKS")
style_col_headers(ws_comp, 5, [
    "Company Name", "Ticker", "Share Price", "Market Cap", "Gross Debt", "Cash & STI",
    "Enterprise Value", "LTM Rev", "LTM EBITDA", "Gross Margin", "Op. Margin",
    "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
])

# Peers in rows 6..13
for idx, (tk, name, price, mcap, debt, cash, rev, ebitda, gm, om, rg, fwd_pe, tr_pe) in enumerate(PEERS):
    r = 6 + idx
    put_label(ws_comp, r, 1, name)
    ws_comp.cell(row=r, column=2, value=tk).alignment = ALIGN_C
    put_input(ws_comp, r, 3, price, FMT_PRICE, f"yfinance close Nov 27, 2026 ({tk})")
    put_input(ws_comp, r, 4, mcap, FMT_CURR, f"yfinance Market Cap Nov 27, 2026 ({tk})")
    put_input(ws_comp, r, 5, debt, FMT_CURR, f"yfinance Total Debt ({tk})")
    put_input(ws_comp, r, 6, cash, FMT_CURR, f"yfinance Cash & ST Investments ({tk})")
    put_formula(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR)
    put_input(ws_comp, r, 8, rev, FMT_CURR, f"yfinance LTM Revenue ({tk})")
    put_input(ws_comp, r, 9, ebitda, FMT_CURR, f"yfinance LTM EBITDA ({tk})")
    put_input(ws_comp, r, 10, gm, FMT_PCT, f"yfinance LTM Gross Margin ({tk})")
    put_input(ws_comp, r, 11, om, FMT_PCT, f"yfinance LTM Operating Margin ({tk})")
    put_formula(ws_comp, r, 12, f'=IFERROR(G{r}/H{r},"NM")', FMT_MULT)
    put_formula(ws_comp, r, 13, f'=IFERROR(G{r}/I{r},"NM")', FMT_MULT)
    put_input(ws_comp, r, 14, fwd_pe, FMT_MULT, f"yfinance Consensus Forward P/E Nov 27, 2026 ({tk})")

# Row 14: COSTCO TARGET (Live links to DCF & Income Statement)
put_label(ws_comp, 14, 1, "Costco Wholesale Corp. (Target)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_comp["B14"] = "COST"
ws_comp["B14"].font = F_LABEL_BOLD
ws_comp["B14"].fill = FILL_OUTPUT
ws_comp["B14"].alignment = ALIGN_C
ws_comp["B14"].border = BORDER_TOTAL
put_formula(ws_comp, 14, 3, "=DCF!C8", FMT_PRICE, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 4, "=DCF!C14", FMT_CURR, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 5, "=DCF!C15", FMT_CURR, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 6, "=DCF!C18+DCF!C19", FMT_CURR, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 7, "=D14+E14-F14", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 8, "='Income Statement'!G9", FMT_CURR, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 9, "='Income Statement'!G19", FMT_CURR, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 10, "='Income Statement'!G14/'Income Statement'!G9", FMT_PCT, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 11, "='Income Statement'!G17", FMT_PCT, bold=True, is_link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 12, '=IFERROR(G14/H14,"NM")', FMT_MULT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 13, '=IFERROR(G14/I14,"NM")', FMT_MULT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_comp, 14, 14, '=IFERROR(C14/\'Income Statement\'!H30,"NM")', FMT_MULT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

# Mandatory Peer Statistical Summary (Rows 16-21): Max, 75th, Median, 25th, Min (Peers rows 6:13, excl. Target)
style_banner(ws_comp, 16, 14, "2. PEER GROUP STATISTICAL SUMMARY (EXCLUDING COSTCO)")
STAT_ROWS = [
    (17, "Maximum",         "MAX"),
    (18, "75th Percentile", "PERCENTILE_75"),
    (19, "Median",          "MEDIAN"),
    (20, "25th Percentile", "PERCENTILE_25"),
    (21, "Minimum",         "MIN"),
]
for r, lbl, fn in STAT_ROWS:
    is_med = (fn == "MEDIAN")
    fill_r = FILL_OUTPUT if is_med else FILL_INPUT
    put_label(ws_comp, r, 1, lbl, bold=is_med, fill=fill_r)
    for c_idx, nfmt in [(4, FMT_CURR), (7, FMT_CURR), (8, FMT_CURR), (9, FMT_CURR), (10, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
        cl = get_column_letter(c_idx)
        if fn == "PERCENTILE_75":
            expr = f"=PERCENTILE({cl}6:{cl}13,0.75)"
        elif fn == "PERCENTILE_25":
            expr = f"=PERCENTILE({cl}6:{cl}13,0.25)"
        else:
            expr = f"={fn}({cl}6:{cl}13)"
        put_formula(ws_comp, r, c_idx, expr, nfmt, bold=is_med, fill=fill_r)

# Section 3: Implied Costco Valuation from Trading Comparables (Rows 23-32)
style_banner(ws_comp, 23, 14, "3. IMPLIED COSTCO VALUATION — PEER MULTIPLES vs. QUALITY-ADJUSTED FRANCHISE BENCHMARK")
style_col_headers(ws_comp, 24, [
    "Comps Valuation Basis", "Metric ($M or $)", "Low Mult.", "Base Mult.", "High Mult.",
    "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Rationale"
])

# Row 25: Raw Peer EV / LTM EBITDA (Peer Median 14.8x / 75th 17.8x / Max WMT 23.2x applied to FY27E EBITDA)
put_label(ws_comp, 25, 1, "Raw Peer EV/EBITDA (Median / 75th / Max WMT) on FY27E EBITDA")
put_formula(ws_comp, 25, 2, "='Income Statement'!H19", FMT_CURR, is_link=True)
put_formula(ws_comp, 25, 3, "=M19", FMT_MULT)
put_formula(ws_comp, 25, 4, "=M18", FMT_MULT)
put_formula(ws_comp, 25, 5, "=M17", FMT_MULT)
for j, mc in enumerate(["C", "D", "E"]):
    put_formula(ws_comp, 25, 6 + j, f"=(B25*{mc}25+SUM(DCF!$C$54:$C$59))/DCF!$C$61", FMT_PRICE)
ws_comp["I25"] = "Unadjusted retail peer band (Median 14.8x to WMT 23.2x)"

# Row 26: Quality-Adjusted Club Franchise NTM EV/EBITDA (24.0x / 26.5x / 29.0x on FY27E EBITDA)
put_label(ws_comp, 26, 1, "Quality-Adjusted NTM EV/EBITDA (Premium to WMT 23.2x)", bold=True)
put_formula(ws_comp, 26, 2, "='Income Statement'!H19", FMT_CURR, is_link=True)
put_input(ws_comp, 26, 3, 24.0, FMT_MULT, "Low quality-adjusted multiple (~3% premium to WMT 23.2x) [ASSUMPTION]")
put_input(ws_comp, 26, 4, 26.5, FMT_MULT, "Base quality-adjusted multiple (~14% premium to WMT given 28% ROIC & 92% renewal) [ASSUMPTION]")
put_input(ws_comp, 26, 5, 29.0, FMT_MULT, "High quality-adjusted multiple (~25% premium to WMT) [ASSUMPTION]")
for j, mc in enumerate(["C", "D", "E"]):
    put_formula(ws_comp, 26, 6 + j, f"=(B26*{mc}26+SUM(DCF!$C$54:$C$59))/DCF!$C$61", FMT_PRICE, bold=(j == 1), fill=FILL_OUTPUT if j == 1 else None)
ws_comp["I26"] = "14% Base premium to WMT for superior ROIC, recurring fee moat & 8%+ growth"

# Row 27: Quality-Adjusted NTM P/E (34.0x / 38.0x / 42.0x on FY27E Diluted EPS)
put_label(ws_comp, 27, 1, "Quality-Adjusted NTM P/E (vs. WMT 41.2x, 10Y COST Avg ~36x)", bold=True)
put_formula(ws_comp, 27, 2, "='Income Statement'!H30", FMT_PRICE, is_link=True)
put_input(ws_comp, 27, 3, 34.0, FMT_MULT, "Low NTM P/E (modest compression toward historical avg) [ASSUMPTION]")
put_input(ws_comp, 27, 4, 38.0, FMT_MULT, "Base NTM P/E (normalized quality compounder multiple vs. 41.2x WMT) [ASSUMPTION]")
put_input(ws_comp, 27, 5, 42.0, FMT_MULT, "High NTM P/E (slight premium to WMT) [ASSUMPTION]")
for j, mc in enumerate(["C", "D", "E"]):
    put_formula(ws_comp, 27, 6 + j, f"=B27*{mc}27", FMT_PRICE, bold=(j == 1), fill=FILL_OUTPUT if j == 1 else None)
ws_comp["I27"] = "Benchmarked against WMT (41.2x) and COST 10Y historical average (~35x-38x)"

# Row 28: Blended Trading Comps Implied Price (50% Quality EV/EBITDA + 50% Quality NTM P/E)
put_label(ws_comp, 28, 1, "Blended Quality-Adjusted Trading Comps Valuation", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_comp["B28"] = "50/50 Blend"
for j, cl in enumerate(["F", "G", "H"]):
    put_formula(ws_comp, 28, 6 + j, f"=AVERAGE({cl}26,{cl}27)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_comp["I28"] = "Feeds Valuation Summary & Football Field"

auto_fit(ws_comp, {
    "A": 44, "B": 11, "C": 12, "D": 13, "E": 12, "F": 14, "G": 15, "H": 14,
    "I": 38, "J": 12, "K": 12, "L": 13, "M": 14, "N": 13
})


# ===========================================================================
# TAB 9: VALUATION SUMMARY (Methodology Reconciliation, Rating & Football Field)
# ===========================================================================
style_title(
    ws_sum, 8,
    "COSTCO WHOLESALE CORPORATION (COST) — VALUATION SUMMARY & 12M PRICE TARGET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating: Buy (>=+15%), Hold (-10% to +15%), Sell (<=-10%)"
)

style_banner(ws_sum, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
style_col_headers(ws_sum, 5, [
    "Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)",
    "Weight (%)", "Weighted Base", "Implied vs. Current", "Key Drivers & Rationale"
])

# Row 6: DCF — Perpetuity Growth (Low = +50bp WACC / -25bp g = D84; Base = E83; High = -50bp WACC / +25bp g = F82)
put_label(ws_sum, 6, 1, "DCF — Perpetuity Growth (WACC 9.11%, g 3.25%)")
put_formula(ws_sum, 6, 2, "=DCF!D84", FMT_PRICE, is_link=True)
put_formula(ws_sum, 6, 3, "=DCF!C62", FMT_PRICE, is_link=True)
put_formula(ws_sum, 6, 4, "=DCF!F82", FMT_PRICE, is_link=True)
put_input(ws_sum, 6, 5, 0.20, FMT_PCT, "20% weight: anchors fundamental rate-sensitive cash-flow reality in 4.94% UST regime [ASSUMPTION]")
put_formula(ws_sum, 6, 6, "=C6*E6", FMT_PRICE)
put_formula(ws_sum, 6, 7, "=C6/DCF!$C$8-1", FMT_PCT)
ws_sum["H6"] = "Strict g <= 3.5% nominal GDP cap; highlights 1.9% FCF yield vs 4.94% 10Y UST"

# Row 7: DCF — Exit EV/EBITDA Multiple (Low = +50bp WACC / 24x = D94; Base = C74; High = -50bp WACC / 28x = F92)
put_label(ws_sum, 7, 1, "DCF — Exit EV/EBITDA Multiple (24x / 26x / 28x FY31E)")
put_formula(ws_sum, 7, 2, "=DCF!D94", FMT_PRICE, is_link=True)
put_formula(ws_sum, 7, 3, "=DCF!C74", FMT_PRICE, is_link=True)
put_formula(ws_sum, 7, 4, "=DCF!F92", FMT_PRICE, is_link=True)
put_input(ws_sum, 7, 5, 0.40, FMT_PCT, "40% weight: captures enduring quality-compounder terminal multiple [ASSUMPTION]")
put_formula(ws_sum, 7, 6, "=C7*E7", FMT_PRICE)
put_formula(ws_sum, 7, 7, "=C7/DCF!$C$8-1", FMT_PCT)
ws_sum["H7"] = "26.0x Base exit multiple (12% premium to WMT), strict EOY (1+WACC)^5 discounting"

# Row 8: Trading Comps — Quality-Adjusted NTM EV/EBITDA (24.0x / 26.5x / 29.0x)
put_label(ws_sum, 8, 1, "Trading Comps — Quality-Adjusted NTM EV/EBITDA")
put_formula(ws_sum, 8, 2, "='Comparable Companies'!F26", FMT_PRICE, is_link=True)
put_formula(ws_sum, 8, 3, "='Comparable Companies'!G26", FMT_PRICE, is_link=True)
put_formula(ws_sum, 8, 4, "='Comparable Companies'!H26", FMT_PRICE, is_link=True)
put_input(ws_sum, 8, 5, 0.20, FMT_PCT, "20% weight: quality-adjusted peer EV/EBITDA on FY27E EBITDA [ASSUMPTION]")
put_formula(ws_sum, 8, 6, "=C8*E8", FMT_PRICE)
put_formula(ws_sum, 8, 7, "=C8/DCF!$C$8-1", FMT_PCT)
ws_sum["H8"] = "26.5x Base FY27E EBITDA (+14% premium over WMT 23.2x)"

# Row 9: Trading Comps — Quality-Adjusted NTM P/E (34x / 38x / 42x)
put_label(ws_sum, 9, 1, "Trading Comps — Quality-Adjusted NTM P/E")
put_formula(ws_sum, 9, 2, "='Comparable Companies'!F27", FMT_PRICE, is_link=True)
put_formula(ws_sum, 9, 3, "='Comparable Companies'!G27", FMT_PRICE, is_link=True)
put_formula(ws_sum, 9, 4, "='Comparable Companies'!H27", FMT_PRICE, is_link=True)
put_input(ws_sum, 9, 5, 0.20, FMT_PCT, "20% weight: normalized P/E benchmarked vs WMT 41.2x & 10Y COST avg [ASSUMPTION]")
put_formula(ws_sum, 9, 6, "=C9*E9", FMT_PRICE)
put_formula(ws_sum, 9, 7, "=C9/DCF!$C$8-1", FMT_PCT)
ws_sum["H9"] = "38.0x Base FY27E EPS (normalized from current ~46.5x)"

# Row 10: Cross-Check Only — Raw Peer EV/EBITDA (0% weight)
put_label(ws_sum, 10, 1, "Cross-Check Only: Unadjusted Retail Peer EV/EBITDA")
put_formula(ws_sum, 10, 2, "='Comparable Companies'!F25", FMT_PRICE, is_link=True)
put_formula(ws_sum, 10, 3, "='Comparable Companies'!G25", FMT_PRICE, is_link=True)
put_formula(ws_sum, 10, 4, "='Comparable Companies'!H25", FMT_PRICE, is_link=True)
put_input(ws_sum, 10, 5, 0.00, FMT_PCT, "0% weight — unadjusted retail peers lack Costco's recurring membership moat")
put_formula(ws_sum, 10, 6, "=C10*E10", FMT_PRICE)
put_formula(ws_sum, 10, 7, "=C10/DCF!$C$8-1", FMT_PCT)
ws_sum["H10"] = "Cross-check only (0% weight; peer Median 14.8x to WMT 23.2x)"

# Row 11: Cross-Check Only — 52-Week Trading Range (0% weight)
put_label(ws_sum, 11, 1, "Reference Only: 52-Week Trading Range")
put_input(ws_sum, 11, 2, 844.06, FMT_PRICE, "52-week low as of Nov 27, 2026 (yfinance / Macrotrends)")
put_formula(ws_sum, 11, 3, "=DCF!C8", FMT_PRICE, is_link=True)
put_input(ws_sum, 11, 4, 1123.67, FMT_PRICE, "52-week high as of Nov 27, 2026 (yfinance / Macrotrends)")
put_input(ws_sum, 11, 5, 0.00, FMT_PCT, "Reference bar only for Football Field chart")
put_formula(ws_sum, 11, 6, "=C11*E11", FMT_PRICE)
put_formula(ws_sum, 11, 7, "=C11/DCF!$C$8-1", FMT_PCT)
ws_sum["H11"] = "Market trading range ($844.06 – $1,123.67)"

# Row 12: BLENDED 12-MONTH PRICE TARGET
put_label(ws_sum, 12, 1, "BLENDED 12-MONTH PRICE TARGET (WEIGHTED)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 12, 3, "=SUM(F6:F11)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 12, 6, "=C12", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 12, 7, "=C12/DCF!$C$8-1", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_sum["H12"] = "Rounded 12M Target Price below"

# Section 2: Headline Rating & Decision Card (Rows 14-21)
style_banner(ws_sum, 14, 8, "2. INVESTMENT RECOMMENDATION & IMPLIED VALUATION MULTIPLES AT TARGET")
put_label(ws_sum, 15, 1, "Current Share Price (Nov 27, 2026 Close, Ex-Div)", bold=True)
put_formula(ws_sum, 15, 3, "=DCF!C8", FMT_PRICE, bold=True, is_link=True)
put_label(ws_sum, 16, 1, "12-Month Target Price (Rounded to Nearest $5)", bold=True, fill=FILL_OUTPUT)
put_formula(ws_sum, 16, 3, "=ROUND(C12/5,0)*5", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_label(ws_sum, 17, 1, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_OUTPUT)
put_formula(ws_sum, 17, 3, "=C16/C15-1", FMT_PCT, bold=True, fill=FILL_OUTPUT)
put_label(ws_sum, 18, 1, "Regular Dividend Yield (FY27E $6.04 / Current Price)")
put_formula(ws_sum, 18, 3, "='Income Statement'!H32/C15", FMT_PCT, is_link=True)
put_label(ws_sum, 19, 1, "Implied 12-Month Total Return (Price + Regular Div)", bold=True)
put_formula(ws_sum, 19, 3, "=C17+C18", FMT_PCT, bold=True)
put_label(ws_sum, 20, 1, "Standardized Rating (Buy >=+15% | Hold | Sell <=-10%)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 20, 3, '=IF(C19>=0.15,"Buy",IF(C19<=-0.10,"Sell","Hold"))', None, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
ws_sum["C20"].alignment = ALIGN_C
put_label(ws_sum, 21, 1, "Implied FY27E P/E & EV/EBITDA at Target Price")
put_formula(ws_sum, 21, 3, "=C16/'Income Statement'!H30", FMT_MULT)
put_formula(ws_sum, 21, 4, "=(C16*DCF!C61-SUM(DCF!C54:C59))/'Income Statement'!H19", FMT_MULT)
ws_sum["E21"] = "Col C = Target P/E | Col D = Target EV/EBITDA"
ws_sum["E21"].font = F_NOTE

# Section 3: Bear / Base / Bull Scenario Target Price Cross-Check (Rows 23-29)
style_banner(ws_sum, 23, 8, "3. SCENARIO PROBABILITY-WEIGHTED TARGET CROSS-CHECK (BEAR / BASE / BULL)")
style_col_headers(ws_sum, 24, ["Scenario", "Probability", "5Y Sales CAGR", "FY31E EBITDA ($M)", "Exit Mult.", "Implied 12M Target", "Weighted Contrib.", "vs. Current"])

# Live calculation of Bear/Base/Bull 12M Targets using Scenarios tab live FY31E EBITDA + Exit Multiple DCF approx + blended NTM P/E
# Exact Bear/Base/Bull DCF Exit Multiple price computed live from Scenarios rows 67-69!
# Plus explicit 5Y PV factor (Base PV Explicit scaled proportionally by scenario EBITDA ratio) so Bear/Base/Bull are 100% live formulas!
SCEN_TGT_ROWS = [
    (25, "Bear Case", 67, 0.25, "Multiple compression to 22x exit / ~4.9% sales CAGR"),
    (26, "Base Case", 68, 0.55, "26x exit / ~7.4% sales CAGR; blended DCF+Comps"),
    (27, "Bull Case", 69, 0.20, "30x exit / ~9.1% sales CAGR; sustained digital/int'l beat"),
]
for r, lbl, sr, prob, note in SCEN_TGT_ROWS:
    put_label(ws_sum, r, 1, lbl, bold=(r == 26))
    put_formula(ws_sum, r, 2, f"=Scenarios!B{sr}", FMT_PCT, is_link=True)
    put_formula(ws_sum, r, 3, f"=Scenarios!C{sr}", FMT_PCT, is_link=True)
    put_formula(ws_sum, r, 4, f"=Scenarios!F{sr}", FMT_CURR, is_link=True)
    put_formula(ws_sum, r, 5, f"=Scenarios!H{sr}", FMT_MULT, is_link=True)
    if r == 26:
        # Base Case exact link to Blended Target
        put_formula(ws_sum, r, 6, "=C12", FMT_PRICE, bold=True)
    elif r == 25:
        # Bear Case: 20% Perpetuity Low + 40% Bear Exit DCF + 40% Comps Low
        bear_exit = f"((DCF!$C$51*(D{r}/D26)+((D{r}*E{r})/((1+DCF!$C$21)^5))+SUM(DCF!$C$54:$C$59))/DCF!$C$61)"
        put_formula(ws_sum, r, 6, f"=0.20*B6+0.40*{bear_exit}+0.40*'Comparable Companies'!F28", FMT_PRICE)
    else:
        # Bull Case: 20% Perpetuity High + 40% Bull Exit DCF + 40% Comps High
        bull_exit = f"((DCF!$C$51*(D{r}/D26)+((D{r}*E{r})/((1+DCF!$C$21)^5))+SUM(DCF!$C$54:$C$59))/DCF!$C$61)"
        put_formula(ws_sum, r, 6, f"=0.20*D6+0.40*{bull_exit}+0.40*'Comparable Companies'!H28", FMT_PRICE)
    put_formula(ws_sum, r, 7, f"=B{r}*F{r}", FMT_PRICE, bold=(r == 26))
    put_formula(ws_sum, r, 8, f"=F{r}/DCF!$C$8-1", FMT_PCT)

put_label(ws_sum, 28, 1, "Probability-Weighted Expected Value", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 28, 2, "=SUM(B25:B27)", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 28, 7, "=SUM(G25:G27)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
put_formula(ws_sum, 28, 8, "=G28/DCF!$C$8-1", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

auto_fit(ws_sum, {"A": 48, "B": 13, "C": 13, "D": 14, "E": 12, "F": 15, "G": 15, "H": 48})


# ===========================================================================
# WORKBOOK-LEVEL DEFINED NAMES (Per dcf-model & validate_dcf.py conventions)
# ===========================================================================
NAMED_RANGES = {
    "Case":                "Scenarios!$B$4",
    "DCF_WACC":            "WACC!$C$30",
    "TerminalGrowth":      "DCF!$C$47",
    "TerminalGrowth_Bear": "Scenarios!$C$15",
    "TerminalGrowth_Base": "Scenarios!$C$27",
    "TerminalGrowth_Bull": "Scenarios!$C$39",
    "PV_TerminalValue":    "DCF!$C$52",
    "EnterpriseValue":     "DCF!$C$53",
}
for name, ref in NAMED_RANGES.items():
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# Page setup for clean PDF / print rendering
for ws in wb.worksheets:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT_PATH)
print(f"Successfully built {OUT_PATH}")

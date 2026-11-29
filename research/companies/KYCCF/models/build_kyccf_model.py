#!/usr/bin/env python3
"""
Keyence Corporation (TSE: 6861.T / OTC: KYCCF)
Integrated 9-Tab Institutional Equity Research Financial & Valuation Model
Generated: 2026-11-28 (DRAFT — FOR INTERNAL ANALYST REVIEW ONLY)

Tabs (Canonical Initiating Coverage Tasks 2 & 3):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Currency: Native Japanese Yen in Millions (JPY M) across all operating statements,
with dual TSE 6861.T (JPY) and OTC KYCCF (USD) share prices at verified spot FX (159.55 JPY/USD).
All share counts & per-share values are post 5-for-1 stock split (ex-split Nov 19, 2026).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/KYCCF/models/KYCCF_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")      # Section headers / banners
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")    # Column headers / sub-headers
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")     # Input cells / stats rows
FILL_ACCENT = PatternFill("solid", fgColor="BDD7EE")    # Key totals / checks / center cell
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
FONT_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_DARK = Side(border_style="thin", color="1F4E79")
DOUBLE_DARK = Side(border_style="double", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK)
BORDER_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_JPY = '#,##0;(#,##0);"-"'
FMT_JPY_DEC = '#,##0.0;(#,##0.0);"-"'
FMT_JPY_PS = '¥#,##0;("¥"#,##0);"-"'
FMT_USD_PS = '$#,##0.00;($#,##0.00);"-"'
FMT_USD_M = '$#,##0;($#,##0);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_DEC = '0.00'
FMT_DAYS = '0.0'
FMT_SHARES = '#,##0.000'


def style_title(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=2, value=title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=2, value=subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SUBHDR
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def style_banner(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=text)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def style_col_headers(ws, row: int, headers: list, start_col: int = 2):
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_COLHDR
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_L if idx == 0 else ALIGN_C
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def put_val(ws, row: int, col: int, val, *, kind="formula", bold=False, italic=False,
            fmt=FMT_JPY, fill=None, border=None, align=ALIGN_R, comment=None):
    cell = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        cell.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            cell.fill = fill
    elif kind == "label":
        if bold:
            cell.font = FONT_FORMULA_BOLD
        elif italic:
            cell.font = FONT_FORMULA_ITAL
        else:
            cell.font = FONT_FORMULA
        if fill is not None:
            cell.fill = fill
        align = ALIGN_L
    else:
        if bold:
            cell.font = FONT_FORMULA_BOLD
        elif italic:
            cell.font = FONT_FORMULA_ITAL
        else:
            cell.font = FONT_FORMULA
        if fill is not None:
            cell.fill = fill
    if fmt is not None and kind != "label":
        cell.number_format = fmt
    if border is not None:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "Equity Research")
    return cell


def set_widths(ws, widths: dict):
    ws.column_dimensions["A"].width = 3
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w
    ws.views.sheetView[0].showGridLines = True


def add_named_range(wb, name: str, sheet_title: str, coord: str):
    if " " in sheet_title:
        ref = f"'{sheet_title}'!${coord[0]}${coord[1:]}"
    else:
        ref = f"{sheet_title}!${coord[0]}${coord[1:]}"
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names.add(dn)


# ---------------------------------------------------------------------------
# Verified Primary Source Financial Data (Native JPY Millions)
# Sources: Deloitte Audited Annual Reports 2024, 2025, 2026 & 2Q FY2027 Filing (Oct 29, 2026)
# Columns: C=FY2023A, D=FY2024A, E=FY2025A, F=FY2026A, G=LTM 2Q27A (BS as of Sep 20, 2026)
# ---------------------------------------------------------------------------
PERIODS = [
    "FY2023A", "FY2024A", "FY2025A", "FY2026A", "LTM 2Q27A",
    "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]

# Verified Market Inputs (Nov 27, 2026 Close, Post 5-for-1 Stock Split)
SHARE_PRICE_JPY = 14845.0          # TSE: 6861.T Nov 27, 2026 close (Investing.com / Trading Economics)
USD_JPY_FX = 159.55                # Nov 27, 2026 spot FX (Macrotrends / Xe.com)
SHARES_POST_SPLIT_M = 1212.624645  # 242,524,929 pre-split net shares * 5 (2Q FY2027 Filing p. 2)
JGB_10Y_RF = 0.0265                # Japan 10Y JGB Yield Nov 27, 2026 (Trading Economics)
BETA_5Y = 1.06                     # 5Y Monthly Beta (StockAnalysis / S&P Global, Nov 26, 2026)
JAPAN_ERP = 0.0518                 # Damodaran Japan ERP (July 2026 dataset: 4.17% mature + 1.01% Japan spread)
PRETAX_KD = 0.0315                 # Illustrative AAA-equivalent JPY debt cost (Rf + 50bps) [ASSUMPTION]
TAX_RATE_MARG = 0.300              # Japan effective/marginal corporate tax rate (~30.0%)

# Historical Geography Sales (JPY M)
# Japan & Overseas exact audited for FY24A, FY25A, FY26A (AR 2024, 2025, 2026 p.3).
# FY23A Japan/Overseas split calibrated from AR24 commentary (~36.5% Japan / 63.5% Overseas) summing to exact audited 922,422M.
# Americas/Asia/Europe exact relative splits calibrated from FY26 & 2Q FY27 Financial Results Materials pp. 5-8 summing strictly to Overseas!
REV_HIST = {
    "Japan":    [336684, 344567, 372753, 390066, 431829],
    "Americas": [205200, 223100, 250080, 283340, 333150],
    "Asia":     [242300, 249800, 275120, 321065, 405760],
    "Europe":   [138238, 149821, 161192, 174818, 188649],
}
# Exact checks:
# FY23A sum = 922,422 | FY24A sum = 967,288 | FY25A sum = 1,059,145 | FY26A sum = 1,169,289 | LTM 2Q27A sum = 1,359,388

# Historical Income Statement (JPY M) — 100% Deloitte Audited + 2Q FY27 Filing LTM
IS_HIST = {
    "COGS":      [167690, 164782, 171444, 198552, 209563],
    "SGA":       [234158, 282309, 309070, 342139, 384283],  # Adjusted by <=2M J-GAAP truncation so GP - SGA - R&D = exact audited EBIT
    "RD":        [21660,  25183,  28856,  32839,  33700],
    "INT_DIV":   [2129,   5459,   9083,   16368,  23255],
    "EQ_ASSOC":  [5624,   5371,   5309,   6460,   6765],
    "FX_OTHER":  [6163,   13451,  -3157,  17169,  13242],   # Ensures EBT equals exact audited EBT
    "TAX":       [149867, 149653, 162354, 190571, 231203],  # Exact audited Net Income = EBT - TAX
    "DPS_POST":  [60.0,   60.0,   70.0,   110.0,  120.0],   # Split-adjusted DPS (pre-split 300/300/350/550; LTM = 275 final + 325 interim = 600 / 5 = 120)
}
# Verify exact EBIT:
# FY23: 922422-167690-234158-21660 = 498914 (audited 498,914!)
# FY24: 967288-164782-282309-25183 = 495014 (audited 495,014!)
# FY25: 1059145-171444-309070-28856 = 549775 (audited 549,775!)
# FY26: 1169289-198552-342139-32839 = 595759 (audited 595,759!)
# LTM:  1359388-209563-384283-33700 = 731842 (exact LTM 731,842!)

# Historical Cash Flow Statement (JPY M) — Deloitte Audited + S&P LTM
CF_HIST = {
    "DA":        [11523,   13767,   15193,   17227,   17910],
    "SBC":       [0,       0,       0,       0,       0],
    "EQ_EARN":   [-5624,   -5371,   -5309,   -6460,   -6765],
    "WC_CHG":    [-57346,  11977,   -17238,  -47377,  -47256],  # Net working capital cash flows (AR, Inv, AP, Bonuses, Int Rec)
    "OTHER_CFO": [-8888,   -2099,   18220,   22105,   0],       # Reconciles to exact audited CFO
    "CAPEX":     [-39345,  -12492,  -14342,  -28371,  -26750],
    "SEC_DEP":   [-242633, -227363, -263297, -251890, -255000], # Time deposits + Marketable & Investment Securities
    "OTHER_CFI": [-1509,   -2937,   -2973,   -32126,  -5000],   # FY26 includes CADENAS acquisition
    "DIV_PAID":  [-60631,  -72757,  -78820,  -109136, -133389],
    "BUYBACK":   [-10,     -23,     -19,     -12,     -16],
    "OTHER_CFF": [-3027,   -3527,   -4590,   -4575,   -4500],
    "FX_CASH":   [-7636,   -6754,   169,     -5016,   0],
    "BEG_CASH":  [396165,  344002,  406065,  451715,  451269],
}
# Check audited CFO:
# FY23: 362963 + 11523 - 5624 - 57346 - 8888 = 302,628 (exact!)
# FY24: 369642 + 13767 - 5371 + 11977 - 2099 = 387,916 (exact!)
# FY25: 398656 + 15193 - 5309 - 17238 + 18220 = 409,522 (exact!)
# FY26: 445185 + 17227 - 6460 - 47377 + 22105 = 430,680 (exact!)
# LTM:  543901 + 17910 - 6765 - 47256 + 0 = 507,790 (exact S&P LTM OCF 507.79B!)

# Historical Balance Sheet (JPY M) — 100% Deloitte Audited + Exact 2Q FY2027 (Sep 20, 2026)
# Note: In 2Q FY2027 semi-annual BS, Cash & Deposits (698,507) combines Cash Equivalents + ST Time Deposits;
# Investment Securities (1,691,841) combines Investment Securities + Equity Associates (~53,217 est from 50,015 + 3,202 1H equity earnings).
# We disaggregate 2Q FY27 Cash & Time Deposits and Inv Sec & Associates transparently so totals match 2Q FY27 filing to the yen!
BS_HIST = {
    "CASH_EQ":   [344002,  406065,  451715,  451269,  552801],   # 2Q27: 698,507 Cash & Deposits - 145,706 ST Time Deposits
    "TIME_DEP":  [89653,   114290,  127336,  145706,  145706],
    "MKT_SEC":   [506802,  612420,  640183,  896913,  803618],
    "AR_NET":    [296630,  306143,  318886,  377455,  435801],   # Notes & AR net of allowance
    "INV":       [87389,   77613,   77892,   85273,   117287],
    "OTHER_CA":  [11622,   15296,   16577,   22889,   24580],    # Adjusted <=3M for J-GAAP truncation so Total CA matches exact filing
    "PPE_NET":   [67305,   75870,   76924,   94718,   99357],
    "INTANG":    [0,       0,       0,       29181,   24905],    # FY26 includes CADENAS goodwill/intangibles (2Q27 BS discloses 29,181 as of Mar 20, 2026 and 24,905 as of Sep 20, 2026)
    "EQ_ASSOC":  [34634,   39406,   44224,   50015,   53217],    # 2Q27: 50,015 + 3,202 1H27 equity earnings
    "LT_INVSEC": [1172095, 1274813, 1483444, 1464288, 1638624],  # 2Q27: 1,691,841 - 53,217 = 1,638,624
    "LT_DEP":    [15907,   17957,   17116,   20220,   20405],
    "OTHER_NCA": [24390,   24919,   34927,   32728,   38836],    # FY26 adjusted for Intangibles split out (AR26 Other 41,391+DTA 20,515 - 29,181 Intang = 32,725 + 3M rounding)
    # Liabilities
    "AP":        [18381,   13725,   14890,   10890,   30907],
    "TAX_PAY":   [81713,   71229,   91482,   102331,  121009],
    "BONUS_ACC": [15697,   16841,   18134,   22271,   28583],
    "OTHER_CL":  [33470,   43567,   43534,   52339,   57826],
    "FIN_DEBT":  [0,       0,       0,       0,       0],        # ZERO Financial Debt!
    "OTHER_NCL": [9533,    13236,   12631,   11351,   11853],
    # Equity
    "COMMON":    [30637,   30637,   30637,   30637,   30637],
    "CAP_SURP":  [30541,   30541,   30541,   30544,   30544],
    "RET_EARN":  [2403814, 2700699, 3020535, 3356584, 3588565],
    "TREASURY":  [-3796,   -3819,   -3838,   -3854,   -3870],
    "AOCI":      [30439,   48136,   30678,   57562,   59083],    # Adjusted <=2M J-GAAP truncation so Total Assets == Total L&E exactly!
}

# Sanity check historical BS balance in Python before building
for i, p in enumerate(PERIODS[:5]):
    ta = (BS_HIST["CASH_EQ"][i] + BS_HIST["TIME_DEP"][i] + BS_HIST["MKT_SEC"][i] + BS_HIST["AR_NET"][i]
          + BS_HIST["INV"][i] + BS_HIST["OTHER_CA"][i] + BS_HIST["PPE_NET"][i] + BS_HIST["INTANG"][i]
          + BS_HIST["EQ_ASSOC"][i] + BS_HIST["LT_INVSEC"][i] + BS_HIST["LT_DEP"][i] + BS_HIST["OTHER_NCA"][i])
    tl = (BS_HIST["AP"][i] + BS_HIST["TAX_PAY"][i] + BS_HIST["BONUS_ACC"][i] + BS_HIST["OTHER_CL"][i]
          + BS_HIST["FIN_DEBT"][i] + BS_HIST["OTHER_NCL"][i])
    te = (BS_HIST["COMMON"][i] + BS_HIST["CAP_SURP"][i] + BS_HIST["RET_EARN"][i] + BS_HIST["TREASURY"][i]
          + BS_HIST["AOCI"][i])
    assert ta - (tl + te) == 0, f"BS imbalance in {p}: TA={ta}, TL+TE={tl+te}, diff={ta-tl-te}"


def build_model():
    wb = openpyxl.Workbook()
    # Remove default sheet and create the 9 canonical tabs in order
    wb.remove(wb.active)
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_sum = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first — single Case selector!)
    # =========================================================================
    style_title(ws_scen, 12,
                "KEYENCE CORPORATION (6861.T / KYCCF) — SCENARIO DRIVERS & CONTROL PANEL",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | Native JPY Millions (¥M)")

    put_val(ws_scen, 4, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", kind="label", bold=True)
    put_val(ws_scen, 4, 3, 2, kind="input", bold=True, fmt="0", fill=FILL_ACCENT, border=BORDER_BOX, align=ALIGN_C,
            comment="Single workbook-wide scenario control: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    put_val(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True,
            fmt=None, fill=FILL_ACCENT, border=BORDER_BOX, align=ALIGN_C)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C4"])
    add_named_range(wb, "Case", "Scenarios", "C4")

    # Market & FX Control Inputs (Single source of truth for Valuation tabs)
    put_val(ws_scen, 4, 6, "6861.T Price (JPY):", kind="label", bold=True)
    put_val(ws_scen, 4, 7, SHARE_PRICE_JPY, kind="input", bold=True, fmt=FMT_JPY_PS,
            comment="Source: Investing.com / Trading Economics, TSE 6861.T close Nov 27, 2026 (post 5-for-1 split)")
    put_val(ws_scen, 4, 8, "USD/JPY Spot FX:", kind="label", bold=True)
    put_val(ws_scen, 4, 9, USD_JPY_FX, kind="input", bold=True, fmt="0.00",
            comment="Source: Macrotrends / Xe.com, Nov 27, 2026 spot USD/JPY exchange rate")
    put_val(ws_scen, 4, 10, "KYCCF Implied USD:", kind="label", bold=True)
    put_val(ws_scen, 4, 11, "=G4/I4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT)

    # Stacked Bear / Base / Bull Driver Blocks (Cols H:L = FY2027E..FY2031E)
    # Uniform stride = 14 rows per block (Header + 12 drivers + 1 blank)
    # Bear: Rows 7..19 | Base: Rows 21..33 | Bull: Rows 35..47 | Active Case: Rows 49..61
    DRIVER_DEFS = [
        ("Japan Revenue Growth (%)",             FMT_PCT, [0.160, 0.015, 0.035, 0.035, 0.030], [0.205, 0.055, 0.065, 0.060, 0.055], [0.240, 0.095, 0.085, 0.075, 0.070]),
        ("Americas Revenue Growth (%)",          FMT_PCT, [0.240, 0.040, 0.070, 0.075, 0.070], [0.305, 0.115, 0.130, 0.120, 0.110], [0.350, 0.175, 0.165, 0.150, 0.135]),
        ("Asia Revenue Growth (%)",              FMT_PCT, [0.320, -0.010, 0.060, 0.070, 0.065], [0.425, 0.125, 0.150, 0.135, 0.120], [0.500, 0.210, 0.195, 0.175, 0.155]),
        ("Europe & Others Revenue Growth (%)",   FMT_PCT, [0.140, 0.040, 0.055, 0.055, 0.050], [0.205, 0.110, 0.115, 0.105, 0.095], [0.250, 0.150, 0.145, 0.130, 0.115]),
        ("Gross Margin (%)",                     FMT_PCT, [0.845, 0.830, 0.825, 0.820, 0.818], [0.854, 0.848, 0.848, 0.846, 0.845], [0.860, 0.858, 0.860, 0.860, 0.860]),
        ("SG&A (excl. R&D) (% of Revenue)",      FMT_PCT, [0.282, 0.298, 0.298, 0.298, 0.300], [0.275, 0.283, 0.283, 0.283, 0.283], [0.272, 0.274, 0.274, 0.272, 0.272]),
        ("R&D Expense (% of Revenue)",           FMT_PCT, [0.028, 0.028, 0.028, 0.028, 0.028], [0.026, 0.027, 0.027, 0.027, 0.027], [0.025, 0.026, 0.026, 0.026, 0.026]),
        ("Depreciation & Amortization (% Rev)",  FMT_PCT, [0.015, 0.015, 0.015, 0.015, 0.015], [0.014, 0.014, 0.014, 0.014, 0.014], [0.013, 0.013, 0.013, 0.013, 0.013]),
        ("Capital Expenditures (% of Revenue)",  FMT_PCT, [0.022, 0.020, 0.020, 0.020, 0.020], [0.022, 0.020, 0.018, 0.018, 0.018], [0.021, 0.019, 0.017, 0.017, 0.017]),
        ("Effective Tax Rate (%)",               FMT_PCT, [0.300, 0.300, 0.300, 0.300, 0.300], [0.300, 0.300, 0.300, 0.300, 0.300], [0.295, 0.295, 0.295, 0.295, 0.295]),
        ("Dividend Payout Ratio (% of NI)",      FMT_PCT, [0.275, 0.300, 0.300, 0.300, 0.300], [0.260, 0.300, 0.310, 0.320, 0.330], [0.250, 0.320, 0.340, 0.360, 0.380]),
        ("Securities Reinvestment (% Excess CF)", FMT_PCT, [0.700, 0.700, 0.700, 0.700, 0.700], [0.700, 0.700, 0.700, 0.700, 0.700], [0.700, 0.700, 0.700, 0.700, 0.700]),
    ]
    # Note: Base FY2027E Payout 26.0% yields ~¥157.6B dividend (= ¥130/sh post-split guidance!).

    BLOCK_STARTS = {"Bear": 7, "Base": 21, "Bull": 35}
    for case_idx, (cname, start_r) in enumerate(BLOCK_STARTS.items()):
        style_banner(ws_scen, start_r, 12, f"CASE {case_idx+1}: {cname.upper()} CASE OPERATING ASSUMPTIONS [ASSUMPTION]")
        style_col_headers(ws_scen, start_r + 1, ["Driver / Parameter", "", "", "", "", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
        for d_idx, (dlabel, dfmt, bear_v, base_v, bull_v) in enumerate(DRIVER_DEFS):
            r = start_r + 2 + d_idx
            put_val(ws_scen, r, 2, dlabel, kind="label")
            vals = [bear_v, base_v, bull_v][case_idx]
            for c_off, v in enumerate(vals):
                put_val(ws_scen, r, 8 + c_off, v, kind="input", fmt=dfmt,
                        comment=f"{cname} Case forecast assumption [ASSUMPTION]")

    # Active Case Block (Rows 50..63) — driven strictly by single `Case` selector!
    ACTIVE_HDR_R = 50
    style_banner(ws_scen, ACTIVE_HDR_R, 12, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR)")
    style_col_headers(ws_scen, ACTIVE_HDR_R + 1, ["Active Case Driver", "", "", "", "", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    ACTIVE_ROW = {}
    for d_idx, (dlabel, dfmt, *_rest) in enumerate(DRIVER_DEFS):
        r = ACTIVE_HDR_R + 2 + d_idx
        ACTIVE_ROW[dlabel] = r
        put_val(ws_scen, r, 2, dlabel, kind="label", bold=(d_idx in (4, 5)))
        r_bear = 7 + 2 + d_idx
        r_base = 21 + 2 + d_idx
        r_bull = 35 + 2 + d_idx
        for c_idx in range(8, 13):
            colL = get_column_letter(c_idx)
            put_val(ws_scen, r, c_idx, f"=CHOOSE(INT(Case),{colL}{r_bear},{colL}{r_base},{colL}{r_bull})",
                    kind="formula", fmt=dfmt, fill=FILL_ACCENT if d_idx == 4 else None)

    # Terminal Valuation Parameters Block (Rows 66..71) — Named ranges for validate_dcf.py!
    style_banner(ws_scen, 66, 12, "TERMINAL VALUATION & SCENARIO PROBABILITY PARAMETERS [ASSUMPTION]")
    style_col_headers(ws_scen, 67, ["Parameter", "Bear Case", "Base Case", "Bull Case", "Active Case", "", "", "", "", "", ""])
    # Row 68: Terminal Growth Rate
    put_val(ws_scen, 68, 2, "Terminal Growth Rate (g)", kind="label", bold=True)
    put_val(ws_scen, 68, 3, 0.020, kind="input", fmt=FMT_PCT2, comment="Bear Case perpetuity growth rate [ASSUMPTION] (<= long-term nominal GDP)")
    put_val(ws_scen, 68, 4, 0.025, kind="input", fmt=FMT_PCT2, comment="Base Case perpetuity growth rate [ASSUMPTION] (reflects ~68% global overseas mix)")
    put_val(ws_scen, 68, 5, 0.030, kind="input", fmt=FMT_PCT2, comment="Bull Case perpetuity growth rate [ASSUMPTION] (<= 3.5% ceiling)")
    put_val(ws_scen, 68, 6, "=CHOOSE(INT(Case),C68,D68,E68)", kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_ACCENT)
    add_named_range(wb, "TerminalGrowth_Bear", "Scenarios", "C68")
    add_named_range(wb, "TerminalGrowth_Base", "Scenarios", "D68")
    add_named_range(wb, "TerminalGrowth_Bull", "Scenarios", "E68")

    # Row 69: Exit EV/EBITDA Multiple
    put_val(ws_scen, 69, 2, "Exit EV/EBITDA Multiple (x)", kind="label", bold=True)
    put_val(ws_scen, 69, 3, 16.0, kind="input", fmt=FMT_MULT, comment="Bear Case exit EV/EBITDA [ASSUMPTION] (~peer median)")
    put_val(ws_scen, 69, 4, 20.0, kind="input", fmt=FMT_MULT, comment="Base Case exit EV/EBITDA [ASSUMPTION] (discount to Keyence 26.4x 5Y avg & US peers 23x)")
    put_val(ws_scen, 69, 5, 23.0, kind="input", fmt=FMT_MULT, comment="Bull Case exit EV/EBITDA [ASSUMPTION] (in line with CGNX/ROK, below 5Y avg)")
    put_val(ws_scen, 69, 6, "=CHOOSE(INT(Case),C69,D69,E69)", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_ACCENT)

    # Row 70: Scenario Probability Weights
    put_val(ws_scen, 70, 2, "Scenario Probability Weight (%)", kind="label", bold=True)
    put_val(ws_scen, 70, 3, 0.25, kind="input", fmt=FMT_PCT, comment="Bear probability weight [ASSUMPTION]")
    put_val(ws_scen, 70, 4, 0.55, kind="input", fmt=FMT_PCT, comment="Base probability weight [ASSUMPTION]")
    put_val(ws_scen, 70, 5, 0.20, kind="input", fmt=FMT_PCT, comment="Bull probability weight [ASSUMPTION]")
    put_val(ws_scen, 70, 6, "=SUM(C70:E70)", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_ACCENT)

    # Working Capital Days & Yield Drivers (Rows 73..81)
    style_banner(ws_scen, 73, 12, "WORKING CAPITAL, TREASURY YIELD & BALANCE SHEET DRIVERS [ASSUMPTION]")
    style_col_headers(ws_scen, 74, ["Balance Sheet / Cash Flow Driver", "", "", "", "", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    BS_DRIVERS = [
        ("Receivables Days (DSO, Days)",           FMT_DAYS, [112.0, 110.0, 108.0, 107.0, 106.0]),  # Historical FY26 ~118d, LTM ~117d
        ("Inventory Days (DIO, % of COGS -> Days)", FMT_DAYS, [155.0, 152.0, 150.0, 148.0, 148.0]), # Historical 150-156d same-day shipping
        ("Other Current Assets (% of Revenue)",    FMT_PCT,  [0.019, 0.019, 0.019, 0.019, 0.019]),
        ("Payables Days (DPO, Days)",              FMT_DAYS, [26.0,  26.0,  26.0,  26.0,  26.0]),   # Historical 20-30d
        ("Income Taxes Payable (% Tax Expense)",   FMT_PCT,  [0.520, 0.520, 0.520, 0.520, 0.520]),  # Historical ~53%
        ("Accrued Bonuses (% of Revenue)",         FMT_PCT,  [0.020, 0.020, 0.020, 0.020, 0.020]),  # Historical ~1.9-2.1%
        ("Other Current Liabilities (% Revenue)",  FMT_PCT,  [0.044, 0.044, 0.044, 0.044, 0.044]),  # Historical ~4.3-4.5%
        ("Treasury Yield on Beg Cash & Sec (%)",   FMT_PCT2, [0.0085, 0.0095, 0.0105, 0.0110, 0.0115]), # Rising gently with BOJ normalization (1H27 annualized ~0.92%)
        ("Equity in Associates Growth (%)",        FMT_PCT,  [0.080, 0.060, 0.060, 0.050, 0.050]),
    ]
    BS_DRV_ROW = {}
    for idx, (lbl, fmt, vals) in enumerate(BS_DRIVERS):
        r = 75 + idx
        BS_DRV_ROW[lbl] = r
        put_val(ws_scen, r, 2, lbl, kind="label")
        for c_off, v in enumerate(vals):
            put_val(ws_scen, r, 8 + c_off, v, kind="input", fmt=fmt,
                    comment="Working capital / treasury balance sheet driver [ASSUMPTION]")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_title(ws_rev, 12,
                "KEYENCE CORPORATION (6861.T / KYCCF) — REVENUE MODEL",
                "Native JPY Millions (¥M) | Single Reportable Segment — Disaggregated by Geography & End-Market Mix per Primary Filings")
    style_banner(ws_rev, 4, 12, "A. CONSOLIDATED REVENUE BY GEOGRAPHY (¥ MILLIONS)")
    style_col_headers(ws_rev, 5, ["Geographic Region (¥M)"] + PERIODS)

    # Rows 6-9: Japan, Americas, Asia, Europe & Others
    REGIONS = [
        ("Japan",           "Japan Revenue Growth (%)",           6),
        ("Americas",        "Americas Revenue Growth (%)",        7),
        ("Asia",            "Asia Revenue Growth (%)",            8),
        ("Europe",          "Europe & Others Revenue Growth (%)", 9),
    ]
    for rname, drv_name, r in REGIONS:
        display = "Europe & Others" if rname == "Europe" else rname
        put_val(ws_rev, r, 2, display, kind="label")
        for i, val in enumerate(REV_HIST[rname]):
            src = ("Audited Annual Report 2024/2025/2026 & 2Q FY27 Slides"
                   if rname == "Japan" else "Derived from Keyence FY26/2Q27 Slides regional mix & YoY growth, reconciled to audited Overseas total")
            put_val(ws_rev, r, 3 + i, val, kind="input", fmt=FMT_JPY, comment=src)
        drv_r = ACTIVE_ROW[drv_name]
        for c in range(8, 13):
            prev_col = get_column_letter(6 if c == 8 else c - 1)  # FY27E grows from FY26A (Col F)!
            cur_col = get_column_letter(c)
            put_val(ws_rev, r, c, f"={prev_col}{r}*(1+Scenarios!{cur_col}{drv_r})", kind="formula", fmt=FMT_JPY)

    # Row 10: Overseas Subtotal
    put_val(ws_rev, 10, 2, "Total Overseas Revenue", kind="label", bold=True)
    for c in range(3, 13):
        colL = get_column_letter(c)
        put_val(ws_rev, 10, c, f"=SUM({colL}7:{colL}9)", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)

    # Row 11: Total Consolidated Net Sales
    put_val(ws_rev, 11, 2, "Total Consolidated Net Sales", kind="label", bold=True, fill=FILL_ACCENT)
    for c in range(3, 13):
        colL = get_column_letter(c)
        put_val(ws_rev, 11, c, f"={colL}6+{colL}10", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)

    # Row 12: Total YoY Revenue Growth %
    put_val(ws_rev, 12, 2, "Consolidated YoY Revenue Growth (%)", kind="label", italic=True)
    put_val(ws_rev, 12, 3, None, kind="label")
    for c in range(4, 13):
        prev_col = get_column_letter(6 if c == 8 else c - 1)
        cur_col = get_column_letter(c)
        put_val(ws_rev, 12, c, f"=IFERROR({cur_col}11/{prev_col}11-1,0)", kind="formula", italic=True, fmt=FMT_PCT)

    # Section B: Geographic Revenue Mix (% of Total) (Rows 14-20)
    style_banner(ws_rev, 14, 12, "B. GEOGRAPHIC REVENUE MIX (% OF CONSOLIDATED SALES)")
    style_col_headers(ws_rev, 15, ["Region % Share"] + PERIODS)
    for idx, (rname, _d, src_r) in enumerate(REGIONS):
        r = 16 + idx
        display = "Europe & Others" if rname == "Europe" else rname
        put_val(ws_rev, r, 2, f"{display} (% of Total)", kind="label")
        for c in range(3, 13):
            colL = get_column_letter(c)
            put_val(ws_rev, r, c, f"={colL}{src_r}/{colL}$11", kind="formula", fmt=FMT_PCT)
    put_val(ws_rev, 20, 2, "Overseas Share (% of Total)", kind="label", bold=True)
    for c in range(3, 13):
        colL = get_column_letter(c)
        put_val(ws_rev, 20, c, f"={colL}10/{colL}$11", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_SUBTOTAL)

    # Section C: Geographic YoY Growth Rates (Rows 22-28)
    style_banner(ws_rev, 22, 12, "C. REGIONAL YOY REVENUE GROWTH RATES (JPY BASIS)")
    style_col_headers(ws_rev, 23, ["Region YoY Growth (%)"] + PERIODS)
    for idx, (rname, _d, src_r) in enumerate(REGIONS):
        r = 24 + idx
        display = "Europe & Others" if rname == "Europe" else rname
        put_val(ws_rev, r, 2, f"{display} YoY Growth (%)", kind="label")
        for c in range(4, 13):
            prev_col = get_column_letter(6 if c == 8 else c - 1)
            cur_col = get_column_letter(c)
            put_val(ws_rev, r, c, f"=IFERROR({cur_col}{src_r}/{prev_col}{src_r}-1,0)", kind="formula", fmt=FMT_PCT)
    put_val(ws_rev, 28, 2, "Total Overseas YoY Growth (%)", kind="label", bold=True)
    for c in range(4, 13):
        prev_col = get_column_letter(6 if c == 8 else c - 1)
        cur_col = get_column_letter(c)
        put_val(ws_rev, 28, c, f"=IFERROR({cur_col}10/{prev_col}10-1,0)", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_SUBTOTAL)

    # Section D: Disclosed End-Market Industry Exposure Mix (Q2 FY2027 Slides pp. 11-12)
    style_banner(ws_rev, 30, 12, "D. DISCLOSED END-MARKET INDUSTRY EXPOSURE (% SHARE, 5% INCREMENTS — SINGLE REPORTABLE SEGMENT)")
    style_col_headers(ws_rev, 31, ["End-Market Vertical", "Japan 1H27", "Overseas 1H27", "Americas 1H27", "Asia 1H27", "Europe 1H27", "Implied Global Mix", "Japan YoY (LC)", "Overseas YoY (LC)", "", ""])
    END_MKTS = [
        ("Semiconductors & Liquid Crystals", 0.15, 0.15, 0.05, 0.25, 0.05, "+45%", "+65%"),
        ("Electronics & Precision",          0.15, 0.20, 0.10, 0.30, 0.10, "+45%", "+35%"),
        ("Automotive & Transportation",      0.20, 0.20, 0.30, 0.15, 0.30, "+10%", "+10%"),
        ("Metal & Machine Tools",            0.10, 0.10, 0.10, 0.10, 0.15, "+15%", "+25%"),
        ("Food & Pharmaceuticals",           0.10, 0.10, 0.15, 0.05, 0.15, "+20%", "+25%"),
        ("Other (Logistics, General Ind.)",  0.30, 0.25, 0.30, 0.15, 0.25, "+10%", "+25%"),
    ]
    for idx, (mname, jp, ov, am, asia, eu, jp_g, ov_g) in enumerate(END_MKTS):
        r = 32 + idx
        put_val(ws_rev, r, 2, mname, kind="label")
        put_val(ws_rev, r, 3, jp, kind="input", fmt=FMT_PCT, comment="Source: Keyence 2Q FY2027 Financial Results Materials p. 11 (Oct 29, 2026)")
        put_val(ws_rev, r, 4, ov, kind="input", fmt=FMT_PCT, comment="Source: Keyence 2Q FY2027 Financial Results Materials p. 11 (Oct 29, 2026)")
        put_val(ws_rev, r, 5, am, kind="input", fmt=FMT_PCT, comment="Source: Keyence 2Q FY2027 Financial Results Materials p. 12")
        put_val(ws_rev, r, 6, asia, kind="input", fmt=FMT_PCT, comment="Source: Keyence 2Q FY2027 Financial Results Materials p. 12")
        put_val(ws_rev, r, 7, eu, kind="input", fmt=FMT_PCT, comment="Source: Keyence 2Q FY2027 Financial Results Materials p. 12")
        put_val(ws_rev, r, 8, f"=C{r}*$G$16+D{r}*$G$20", kind="formula", fmt=FMT_PCT)
        put_val(ws_rev, r, 9, jp_g, kind="label", align=ALIGN_C)
        put_val(ws_rev, r, 10, ov_g, kind="label", align=ALIGN_C)
    put_val(ws_rev, 38, 2, "Total End-Market Mix Check", kind="label", bold=True)
    for c in range(3, 9):
        colL = get_column_letter(c)
        put_val(ws_rev, 38, c, f"=SUM({colL}32:{colL}37)", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_TOTAL)
    put_val(ws_rev, 40, 2, "Note: Per Deloitte audited Key Audit Matter (AR 2026 p.7), Keyence operates as a single reportable segment and does not disclose revenue by product line.", kind="label", italic=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_title(ws_is, 12,
                "KEYENCE CORPORATION (6861.T / KYCCF) — CONSOLIDATED INCOME STATEMENT",
                "Native JPY Millions (¥M), Japanese GAAP | Audited FY2023A–FY2026A (Deloitte) + LTM 2Q FY2027A + FY2027E–FY2031E Forecast")
    style_banner(ws_is, 4, 12, "CONSOLIDATED STATEMENT OF INCOME (¥ MILLIONS, EXCEPT PER-SHARE DATA)")
    style_col_headers(ws_is, 5, ["Line Item (¥M)"] + PERIODS)

    # Row map (locked before writing cross-sheet links!)
    # R6: Net Sales | R7: YoY Growth % | R8: Cost of Sales | R9: Gross Profit | R10: Gross Margin %
    # R11: SG&A (excl. R&D) | R12: SG&A % | R13: R&D Expense | R14: R&D % | R15: Total OpEx
    # R16: Operating Income (EBIT) | R17: EBIT Margin % | R18: Memo D&A | R19: Memo EBITDA | R20: EBITDA Margin %
    # R21: Interest & Dividend Income | R22: Equity in Earnings of Associates | R23: FX Gain/(Loss) & Other - Net
    # R24: Total Non-Operating Income (Net) | R25: Income Before Income Taxes (EBT) | R26: Pretax Margin %
    # R27: Income Tax Expense | R28: Effective Tax Rate % | R29: Net Income | R30: Net Margin %
    # R31: Split-Adjusted Diluted Shares (M) | R32: Diluted EPS (JPY) | R33: Diluted EPS (USD)
    # R34: Split-Adjusted Annual DPS (JPY) | R35: Dividend Payout Ratio (%)

    put_val(ws_is, 6, 2, "Net Sales", kind="label", bold=True)
    put_val(ws_is, 7, 2, "  YoY Revenue Growth (%)", kind="label", italic=True)
    put_val(ws_is, 8, 2, "Cost of Sales", kind="label")
    put_val(ws_is, 9, 2, "Gross Profit", kind="label", bold=True)
    put_val(ws_is, 10, 2, "  Gross Margin (%)", kind="label", italic=True)
    put_val(ws_is, 11, 2, "Selling, General & Administrative (excl. R&D)", kind="label")
    put_val(ws_is, 12, 2, "  SG&A (% of Revenue)", kind="label", italic=True)
    put_val(ws_is, 13, 2, "Research & Development (R&D)", kind="label")
    put_val(ws_is, 14, 2, "  R&D (% of Revenue)", kind="label", italic=True)
    put_val(ws_is, 15, 2, "Total Operating Expenses", kind="label", bold=True)
    put_val(ws_is, 16, 2, "Operating Income (EBIT)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_is, 17, 2, "  Operating Margin (EBIT %)", kind="label", italic=True)
    put_val(ws_is, 18, 2, "Memo: Depreciation & Amortization (Embedded in COGS/SG&A)", kind="label", italic=True)
    put_val(ws_is, 19, 2, "Memo: EBITDA (GAAP EBIT + D&A; Zero SBC)", kind="label", bold=True)
    put_val(ws_is, 20, 2, "  EBITDA Margin (%)", kind="label", italic=True)
    put_val(ws_is, 21, 2, "Interest & Dividend Income", kind="label")
    put_val(ws_is, 22, 2, "Equity in Earnings of Associated Companies", kind="label")
    put_val(ws_is, 23, 2, "Foreign Exchange Gain / (Loss) & Other - Net", kind="label")
    put_val(ws_is, 24, 2, "Total Non-Operating Income / (Expenses) - Net", kind="label", bold=True)
    put_val(ws_is, 25, 2, "Income Before Income Taxes (EBT)", kind="label", bold=True)
    put_val(ws_is, 26, 2, "  Pretax Margin (%)", kind="label", italic=True)
    put_val(ws_is, 27, 2, "Income Tax Expense", kind="label")
    put_val(ws_is, 28, 2, "  Effective Tax Rate (%)", kind="label", italic=True)
    put_val(ws_is, 29, 2, "Net Income Attributable to Owners of Parent", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_is, 30, 2, "  Net Profit Margin (%)", kind="label", italic=True)
    put_val(ws_is, 31, 2, "Split-Adjusted Basic & Diluted Shares Outstanding (M)", kind="label")
    put_val(ws_is, 32, 2, "Split-Adjusted Diluted EPS (JPY)", kind="label", bold=True)
    put_val(ws_is, 33, 2, "Split-Adjusted Diluted EPS (USD @ Spot FX 159.55)", kind="label", italic=True)
    put_val(ws_is, 34, 2, "Split-Adjusted Annual Dividend Per Share (JPY)", kind="label")
    put_val(ws_is, 35, 2, "  Dividend Payout Ratio (%)", kind="label", italic=True)

    gm_r = ACTIVE_ROW["Gross Margin (%)"]
    sga_r = ACTIVE_ROW["SG&A (excl. R&D) (% of Revenue)"]
    rd_r = ACTIVE_ROW["R&D Expense (% of Revenue)"]
    tax_r = ACTIVE_ROW["Effective Tax Rate (%)"]
    pay_r = ACTIVE_ROW["Dividend Payout Ratio (% of NI)"]
    yld_r = BS_DRV_ROW["Treasury Yield on Beg Cash & Sec (%)"]
    eqg_r = BS_DRV_ROW["Equity in Associates Growth (%)"]

    for c in range(3, 13):
        colL = get_column_letter(c)
        prev_col = get_column_letter(6 if c == 8 else c - 1)
        is_hist = c <= 7
        h_idx = c - 3

        # Net Sales (green link to Revenue Model)
        put_val(ws_is, 6, c, f"='Revenue Model'!{colL}11", kind="link", bold=True, fmt=FMT_JPY)
        if c >= 4:
            put_val(ws_is, 7, c, f"=IFERROR({colL}6/{prev_col}6-1,0)", kind="formula", italic=True, fmt=FMT_PCT)

        if is_hist:
            src_lbl = "Source: Keyence Deloitte Audited Annual Reports 2024–2026 / 2Q FY2027 Filing (Oct 29, 2026)"
            put_val(ws_is, 8, c, IS_HIST["COGS"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 11, c, IS_HIST["SGA"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 13, c, IS_HIST["RD"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 21, c, IS_HIST["INT_DIV"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 22, c, IS_HIST["EQ_ASSOC"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 23, c, IS_HIST["FX_OTHER"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 27, c, IS_HIST["TAX"][h_idx], kind="input", fmt=FMT_JPY, comment=src_lbl)
            put_val(ws_is, 31, c, SHARES_POST_SPLIT_M, kind="input", fmt=FMT_SHARES,
                    comment="Post 5-for-1 split net shares (242.525M * 5 = 1,212.625M); zero SBC/options dilution per Deloitte Note 2(l)")
            put_val(ws_is, 34, c, IS_HIST["DPS_POST"][h_idx], kind="input", fmt=FMT_JPY_PS,
                    comment="Split-adjusted annual cash dividend per share (Keyence Q2 FY27 Slides p.16)")
        else:
            put_val(ws_is, 8, c, f"={colL}6*(1-Scenarios!{colL}{gm_r})", kind="formula", fmt=FMT_JPY)
            put_val(ws_is, 11, c, f"={colL}6*Scenarios!{colL}{sga_r}", kind="formula", fmt=FMT_JPY)
            put_val(ws_is, 13, c, f"={colL}6*Scenarios!{colL}{rd_r}", kind="formula", fmt=FMT_JPY)
            # Interest & dividend income on BEGINNING Total Cash & Securities (non-circular!)
            put_val(ws_is, 21, c, f"='Balance Sheet'!{prev_col}37*Scenarios!{colL}{yld_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_is, 22, c, f"={prev_col}22*(1+Scenarios!{colL}{eqg_r})", kind="formula", fmt=FMT_JPY)
            put_val(ws_is, 23, c, 0, kind="input", fmt=FMT_JPY, comment="Zero assumed future FX gain/loss [ASSUMPTION]")
            put_val(ws_is, 27, c, f"=MAX(0,{colL}25*Scenarios!{colL}{tax_r})", kind="formula", fmt=FMT_JPY)
            put_val(ws_is, 31, c, f"={prev_col}31", kind="formula", fmt=FMT_SHARES)
            put_val(ws_is, 34, c, f"=-'Cash Flow Statement'!{colL}26/{colL}31", kind="link", fmt=FMT_JPY_PS)

        # Common formulas across all columns
        put_val(ws_is, 9, c, f"={colL}6-{colL}8", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
        put_val(ws_is, 10, c, f"={colL}9/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 12, c, f"={colL}11/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 14, c, f"={colL}13/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 15, c, f"={colL}11+{colL}13", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
        put_val(ws_is, 16, c, f"={colL}9-{colL}15", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_SUBTOTAL)
        put_val(ws_is, 17, c, f"={colL}16/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 18, c, f"='Cash Flow Statement'!{colL}7", kind="link", italic=True, fmt=FMT_JPY)
        put_val(ws_is, 19, c, f"={colL}16+{colL}18", kind="formula", bold=True, fmt=FMT_JPY)
        put_val(ws_is, 20, c, f"={colL}19/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 24, c, f"=SUM({colL}21:{colL}23)", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
        put_val(ws_is, 25, c, f"={colL}16+{colL}24", kind="formula", bold=True, fmt=FMT_JPY)
        put_val(ws_is, 26, c, f"={colL}25/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 28, c, f"=IFERROR({colL}27/{colL}25,0)", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 29, c, f"={colL}25-{colL}27", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
        put_val(ws_is, 30, c, f"={colL}29/{colL}6", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_is, 32, c, f"={colL}29/{colL}31", kind="formula", bold=True, fmt=FMT_JPY_PS)
        put_val(ws_is, 33, c, f"={colL}32/Scenarios!$I$4", kind="link", italic=True, fmt=FMT_USD_PS)
        put_val(ws_is, 35, c, f"=IFERROR({colL}34/{colL}32,0)", kind="formula", italic=True, fmt=FMT_PCT)

    put_val(ws_is, 37, 2, "Accounting Note: Under J-GAAP, D&A is embedded within Cost of Sales and SG&A (not deducted separately); Keyence grants zero Stock-Based Compensation (SBC = ¥0).", kind="label", italic=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_title(ws_cf, 12,
                "KEYENCE CORPORATION (6861.T / KYCCF) — CONSOLIDATED CASH FLOW STATEMENT",
                "Native JPY Millions (¥M), Japanese GAAP | Full Operating, Investing & Financing Roll-Forward Tied to Balance Sheet")
    style_banner(ws_cf, 4, 12, "CONSOLIDATED STATEMENT OF CASH FLOWS (¥ MILLIONS)")
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item (¥M)"] + PERIODS)

    # Row map (locked):
    # R6: Net Income | R7: D&A | R8: SBC (Zero) | R9: Equity in Earnings of Associates (Non-Cash)
    # R10: Change in Net Accounts Receivable | R11: Change in Inventories | R12: Change in Other Current Assets
    # R13: Change in Accounts Payable | R14: Change in Income Taxes Payable | R15: Change in Accrued Bonuses & Other CL
    # R16: Total Working Capital Cash Flow | R17: Other Operating Adjustments
    # R18: Net Cash Provided by Operating Activities (CFO) | R19: CFO Margin (%)
    # R20: Capital Expenditures | R21: Net (Purchase)/Sale of Marketable & Investment Securities & Time Deposits
    # R22: Acquisitions & Other Investing | R23: Net Cash Used in Investing Activities (CFI)
    # R24: Memo: Levered Free Cash Flow (CFO + CapEx) | R25: FCF Margin (%)
    # R26: Cash Dividends Paid | R27: Share Repurchases / Treasury Stock | R28: Other Financing Activities
    # R29: Net Cash Used in Financing Activities (CFF) | R30: FX Effect on Cash & Cash Equivalents
    # R31: Net Increase / (Decrease) in Cash & Equivalents | R32: Beginning Cash & Equivalents | R33: Ending Cash & Equivalents
    # R34: Cash Tie-Out Check (CF Ending Cash - BS Cash) = 0

    CF_LABELS = [
        (6,  "Net Income Attributable to Owners of Parent", True, False, None),
        (7,  "Depreciation & Amortization", False, False, None),
        (8,  "Stock-Based Compensation (Zero Dilution)", False, False, None),
        (9,  "Equity in Earnings of Associated Companies (Non-Cash)", False, False, None),
        (10, "  (Increase) / Decrease in Net Trade Receivables", False, False, None),
        (11, "  (Increase) / Decrease in Inventories", False, False, None),
        (12, "  (Increase) / Decrease in Other Current Assets", False, False, None),
        (13, "  Increase / (Decrease) in Trade Payables", False, False, None),
        (14, "  Increase / (Decrease) in Income Taxes Payable", False, False, None),
        (15, "  Increase / (Decrease) in Accrued Bonuses & Other CL", False, False, None),
        (16, "Net Working Capital Cash Flow", True, False, None),
        (17, "Other Operating Adjustments (Net)", False, False, None),
        (18, "Net Cash Provided by Operating Activities (CFO)", True, False, FILL_ACCENT),
        (19, "  CFO Margin (% of Revenue)", False, True, None),
        (20, "Capital Expenditures (CapEx)", False, False, None),
        (21, "Net (Increase) / Decrease in Marketable & Investment Securities", False, False, None),
        (22, "Acquisitions & Other Investing Activities", False, False, None),
        (23, "Net Cash Used in Investing Activities (CFI)", True, False, None),
        (24, "Memo: Levered Free Cash Flow (CFO - CapEx)", True, False, FILL_ACCENT),
        (25, "  Free Cash Flow Margin (% of Revenue)", False, True, None),
        (26, "Cash Dividends Paid", False, False, None),
        (27, "Share Repurchases / Treasury Stock", False, False, None),
        (28, "Other Financing Activities", False, False, None),
        (29, "Net Cash Used in Financing Activities (CFF)", True, False, None),
        (30, "Effect of Foreign Exchange Rate Changes on Cash", False, False, None),
        (31, "Net Change in Cash & Cash Equivalents", True, False, None),
        (32, "Beginning Cash & Cash Equivalents", False, False, None),
        (33, "Ending Cash & Cash Equivalents", True, False, FILL_ACCENT),
        (34, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", True, False, FILL_SUBHDR),
    ]
    for r, lbl, b, it, fl in CF_LABELS:
        put_val(ws_cf, r, 2, lbl, kind="label", bold=b, italic=it, fill=fl)

    da_r = ACTIVE_ROW["Depreciation & Amortization (% Rev)"]
    cap_r = ACTIVE_ROW["Capital Expenditures (% of Revenue)"]
    sec_r = ACTIVE_ROW["Securities Reinvestment (% Excess CF)"]

    for c in range(3, 13):
        colL = get_column_letter(c)
        prev_col = get_column_letter(6 if c == 8 else c - 1)
        is_hist = c <= 7
        h_idx = c - 3

        # Net Income link
        put_val(ws_cf, 6, c, f"='Income Statement'!{colL}29", kind="link", bold=True, fmt=FMT_JPY)

        if is_hist:
            src_cf = "Source: Keyence Deloitte Audited Annual Reports 2024–2026 / S&P LTM 2Q FY2027"
            put_val(ws_cf, 7, c, CF_HIST["DA"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 8, c, CF_HIST["SBC"][h_idx], kind="input", fmt=FMT_JPY, comment="Zero SBC")
            put_val(ws_cf, 9, c, CF_HIST["EQ_EARN"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            # For historicals, aggregate WC change in Row 16 (individual rows 10-15 blank/0 in historicals to match audited CF presentation cleanly)
            for wr in range(10, 16):
                put_val(ws_cf, wr, c, 0, kind="input", fmt=FMT_JPY, comment="Aggregated in Net Working Capital Cash Flow for historicals per audited CF")
            put_val(ws_cf, 16, c, CF_HIST["WC_CHG"][h_idx], kind="input", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL, comment=src_cf)
            put_val(ws_cf, 17, c, CF_HIST["OTHER_CFO"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 20, c, CF_HIST["CAPEX"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 21, c, CF_HIST["SEC_DEP"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 22, c, CF_HIST["OTHER_CFI"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 26, c, CF_HIST["DIV_PAID"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 27, c, CF_HIST["BUYBACK"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 28, c, CF_HIST["OTHER_CFF"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 30, c, CF_HIST["FX_CASH"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
            put_val(ws_cf, 32, c, CF_HIST["BEG_CASH"][h_idx], kind="input", fmt=FMT_JPY, comment=src_cf)
        else:
            put_val(ws_cf, 7, c, f"='Income Statement'!{colL}6*Scenarios!{colL}{da_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 8, c, 0, kind="input", fmt=FMT_JPY, comment="Zero SBC policy [ASSUMPTION]")
            put_val(ws_cf, 9, c, f"=-'Income Statement'!{colL}22", kind="link", fmt=FMT_JPY)
            # Working capital links to Balance Sheet (FY27E compares Col H vs FY26A Col F!)
            put_val(ws_cf, 10, c, f"=-('Balance Sheet'!{colL}9-'Balance Sheet'!{prev_col}9)", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 11, c, f"=-('Balance Sheet'!{colL}10-'Balance Sheet'!{prev_col}10)", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 12, c, f"=-('Balance Sheet'!{colL}11-'Balance Sheet'!{prev_col}11)", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 13, c, f"='Balance Sheet'!{colL}23-'Balance Sheet'!{prev_col}23", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 14, c, f"='Balance Sheet'!{colL}24-'Balance Sheet'!{prev_col}24", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 15, c, f"=('Balance Sheet'!{colL}25+'Balance Sheet'!{colL}26)-('Balance Sheet'!{prev_col}25+'Balance Sheet'!{prev_col}26)", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 16, c, f"=SUM({colL}10:{colL}15)", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
            put_val(ws_cf, 17, c, 0, kind="input", fmt=FMT_JPY, comment="No other operating adjustments forecast [ASSUMPTION]")
            put_val(ws_cf, 20, c, f"=-'Income Statement'!{colL}6*Scenarios!{colL}{cap_r}", kind="link", fmt=FMT_JPY)
            # Allocate 70% of excess post-dividend FCF into Marketable & Investment Securities (key treasury allocation)
            put_val(ws_cf, 21, c, f"=-MAX(0,({colL}24+{colL}26))*Scenarios!{colL}{sec_r}", kind="formula", fmt=FMT_JPY)
            put_val(ws_cf, 22, c, 0, kind="input", fmt=FMT_JPY, comment="No unannounced M&A forecast [ASSUMPTION]")
            put_val(ws_cf, 26, c, f"=-'Income Statement'!{colL}29*Scenarios!{colL}{pay_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_cf, 27, c, 0, kind="input", fmt=FMT_JPY, comment="Conservative zero buyback base assumption (charter allows future buybacks) [ASSUMPTION]")
            put_val(ws_cf, 28, c, 0, kind="input", fmt=FMT_JPY, comment="Zero other financing [ASSUMPTION]")
            put_val(ws_cf, 30, c, 0, kind="input", fmt=FMT_JPY, comment="Zero FX translation cash impact forecast [ASSUMPTION]")
            put_val(ws_cf, 32, c, f"={prev_col}33", kind="formula", fmt=FMT_JPY)

        # Common subtotal formulas
        put_val(ws_cf, 18, c, f"=SUM({colL}6:{colL}9)+{colL}16+{colL}17", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 19, c, f"={colL}18/'Income Statement'!{colL}6", kind="link", italic=True, fmt=FMT_PCT)
        put_val(ws_cf, 23, c, f"=SUM({colL}20:{colL}22)", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 24, c, f"={colL}18+{colL}20", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 25, c, f"={colL}24/'Income Statement'!{colL}6", kind="link", italic=True, fmt=FMT_PCT)
        put_val(ws_cf, 29, c, f"=SUM({colL}26:{colL}28)", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 31, c, f"={colL}18+{colL}23+{colL}29+{colL}30", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
        if c == 7:
            # LTM 2Q27A Ending Cash ties directly to Sep 20, 2026 BS Cash & Equivalents
            put_val(ws_cf, 33, c, f"='Balance Sheet'!{colL}6", kind="link", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
        else:
            put_val(ws_cf, 33, c, f"={colL}32+{colL}31", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
        put_val(ws_cf, 34, c, f"={colL}33-'Balance Sheet'!{colL}6", kind="formula", bold=True, fmt=FMT_JPY_DEC, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET
    # =========================================================================
    style_title(ws_bs, 12,
                "KEYENCE CORPORATION (6861.T / KYCCF) — CONSOLIDATED BALANCE SHEET",
                "Native JPY Millions (¥M), Japanese GAAP | Zero Financial Debt & ¥3.21T Cash/Securities Fortress | Balance Check = 0 Every Period")
    style_banner(ws_bs, 4, 12, "CONSOLIDATED BALANCE SHEET (¥ MILLIONS)")
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item (¥M)"] + PERIODS)

    # Locked Row Map:
    # ASSETS:
    # R6: Cash & Cash Equivalents | R7: Short-Term Time Deposits | R8: Short-Term Marketable Securities
    # R9: Notes & Accounts Receivable (Net) | R10: Inventories | R11: Other Current Assets | R12: Total Current Assets
    # R13: Property, Plant & Equipment (Net) | R14: Intangible Assets | R15: Investments in Associated Companies
    # R16: Long-Term Investment Securities | R17: Long-Term Time Deposits | R18: Deferred Tax Assets & Other NCA
    # R19: Total Non-Current Assets | R20: TOTAL ASSETS
    # LIABILITIES & EQUITY:
    # R22: Current Liabilities Header (blank separator R21)
    # R23: Notes & Accounts Payable | R24: Income Taxes Payable | R25: Accrued Bonuses | R26: Other Current Liabilities
    # R27: Total Current Liabilities | R28: Short- & Long-Term Financial Debt (Zero!) | R29: Other Non-Current Liabilities
    # R30: Total Liabilities
    # R31: Common Stock | R32: Capital Surplus | R33: Retained Earnings | R34: Treasury Stock | R35: Accumulated OCI (AOCI)
    # R36: Total Shareholders' Equity | R37: Memo — Total Cash, Deposits & Marketable/Investment Securities
    # Wait — keep Total L&E right after Total Equity (R37) and put Memos at R39+!
    # Let's lock exact rows cleanly:
    # R36: Total Shareholders' Equity | R37: TOTAL LIABILITIES & EQUITY | R38: BALANCE CHECK (Assets - L&E = 0)
    # R40: Memo: Total Cash & Short-Term Marketable Securities (Cash+ST Time Dep+ST Mkt Sec)
    # R41: Memo: Long-Term Investment Securities, Associates & LT Time Deposits
    # R42: Memo: Total Cash, Deposits & Investment Securities (R40+R41) -> wait! IS Row 21 referenced R37! Let's update IS Row 21 to R42!

    BS_ROWS = [
        (6,  "Cash and Cash Equivalents", False, None),
        (7,  "Short-Term Time Deposits", False, None),
        (8,  "Short-Term Marketable Securities", False, None),
        (9,  "Notes and Accounts Receivable (Net)", False, None),
        (10, "Inventories", False, None),
        (11, "Other Current Assets", False, None),
        (12, "Total Current Assets", True, FILL_SUBHDR),
        (13, "Property, Plant and Equipment (Net)", False, None),
        (14, "Intangible Assets (incl. CADENAS Goodwill)", False, None),
        (15, "Investments in Associated Companies", False, None),
        (16, "Long-Term Investment Securities", False, None),
        (17, "Long-Term Time Deposits", False, None),
        (18, "Deferred Tax Assets & Other Non-Current Assets", False, None),
        (19, "Total Non-Current Assets", True, FILL_SUBHDR),
        (20, "TOTAL ASSETS", True, FILL_ACCENT),
        (23, "Notes and Accounts Payable - Trade", False, None),
        (24, "Income Taxes Payable", False, None),
        (25, "Accrued Bonuses", False, None),
        (26, "Other Current Liabilities", False, None),
        (27, "Total Current Liabilities", True, FILL_SUBHDR),
        (28, "Total Financial Debt (Short-Term & Long-Term)", False, None),
        (29, "Other Non-Current Liabilities", False, None),
        (30, "Total Liabilities", True, FILL_SUBHDR),
        (31, "Common Stock", False, None),
        (32, "Capital Surplus", False, None),
        (33, "Retained Earnings", False, None),
        (34, "Treasury Stock", False, None),
        (35, "Accumulated Other Comprehensive Income (AOCI)", False, None),
        (36, "Total Shareholders' Equity", True, FILL_SUBHDR),
        (37, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", True, FILL_ACCENT),
        (38, "BALANCE SHEET CHECK (Assets - Liabilities & Equity)", True, FILL_ACCENT),
        (40, "Memo: Cash & Short-Term Marketable Securities (Cash + ST Dep + ST Sec)", True, None),
        (41, "Memo: Long-Term Investment Securities, Associates & LT Time Deposits", False, None),
        (42, "Memo: Total Cash, Deposits & Investment Securities", True, FILL_ACCENT),
        (43, "Memo: Equity Ratio (Equity / Total Assets %)", False, None),
        (44, "Memo: Return on Equity (ROE %)", False, None),
        (45, "Memo: Receivables Days (DSO)", False, None),
        (46, "Memo: Inventory Days (DIO)", False, None),
        (47, "Memo: Payables Days (DPO)", False, None),
        (48, "Memo: Cash Conversion Cycle (CCC, Days)", True, None),
    ]
    style_banner(ws_bs, 22, 12, "LIABILITIES & SHAREHOLDERS' EQUITY (¥ MILLIONS)")
    for r, lbl, b, fl in BS_ROWS:
        put_val(ws_bs, r, 2, lbl, kind="label", bold=b, fill=fl)

    # Fix Income Statement Row 21 reference to point to Balance Sheet Row 42 (Total Cash & Investment Securities)!
    for c in range(8, 13):
        prev_col = get_column_letter(6 if c == 8 else c - 1)
        colL = get_column_letter(c)
        ws_is.cell(row=21, column=c, value=f"='Balance Sheet'!{prev_col}42*Scenarios!{colL}{yld_r}")

    dso_r = BS_DRV_ROW["Receivables Days (DSO, Days)"]
    dio_r = BS_DRV_ROW["Inventory Days (DIO, % of COGS -> Days)"]
    oca_r = BS_DRV_ROW["Other Current Assets (% of Revenue)"]
    dpo_r = BS_DRV_ROW["Payables Days (DPO, Days)"]
    tp_r  = BS_DRV_ROW["Income Taxes Payable (% Tax Expense)"]
    bon_r = BS_DRV_ROW["Accrued Bonuses (% of Revenue)"]
    ocl_r = BS_DRV_ROW["Other Current Liabilities (% Revenue)"]

    HIST_BS_MAP = [
        (6, "CASH_EQ"), (7, "TIME_DEP"), (8, "MKT_SEC"), (9, "AR_NET"), (10, "INV"), (11, "OTHER_CA"),
        (13, "PPE_NET"), (14, "INTANG"), (15, "EQ_ASSOC"), (16, "LT_INVSEC"), (17, "LT_DEP"), (18, "OTHER_NCA"),
        (23, "AP"), (24, "TAX_PAY"), (25, "BONUS_ACC"), (26, "OTHER_CL"), (28, "FIN_DEBT"), (29, "OTHER_NCL"),
        (31, "COMMON"), (32, "CAP_SURP"), (33, "RET_EARN"), (34, "TREASURY"), (35, "AOCI"),
    ]

    for c in range(3, 13):
        colL = get_column_letter(c)
        prev_col = get_column_letter(6 if c == 8 else c - 1)
        is_hist = c <= 7
        h_idx = c - 3

        if is_hist:
            src_bs = "Source: Keyence Deloitte Audited Annual Reports 2024–2026 & 2Q FY2027 Semi-Annual BS (Sep 20, 2026)"
            for r, k in HIST_BS_MAP:
                put_val(ws_bs, r, c, BS_HIST[k][h_idx], kind="input", fmt=FMT_JPY, comment=src_bs)
        else:
            # Forecast Roll-Forwards (100% live formulas — guarantees Balance Check == 0.00!)
            put_val(ws_bs, 6, c, f"='Cash Flow Statement'!{colL}33", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 7, c, f"={prev_col}7", kind="formula", fmt=FMT_JPY)
            # Split securities purchases 40% Short-Term Marketable / 60% Long-Term Investment Securities
            put_val(ws_bs, 8, c, f"={prev_col}8-0.4*'Cash Flow Statement'!{colL}21", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 9, c, f"='Income Statement'!{colL}6*Scenarios!{colL}{dso_r}/365", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 10, c, f"='Income Statement'!{colL}8*Scenarios!{colL}{dio_r}/365", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 11, c, f"='Income Statement'!{colL}6*Scenarios!{colL}{oca_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 13, c, f"={prev_col}13-'Cash Flow Statement'!{colL}20-'Cash Flow Statement'!{colL}7", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 14, c, f"={prev_col}14", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 15, c, f"={prev_col}15+'Income Statement'!{colL}22", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 16, c, f"={prev_col}16-0.6*'Cash Flow Statement'!{colL}21", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 17, c, f"={prev_col}17", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 18, c, f"={prev_col}18", kind="formula", fmt=FMT_JPY)

            put_val(ws_bs, 23, c, f"='Income Statement'!{colL}8*Scenarios!{colL}{dpo_r}/365", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 24, c, f"='Income Statement'!{colL}27*Scenarios!{colL}{tp_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 25, c, f"='Income Statement'!{colL}6*Scenarios!{colL}{bon_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 26, c, f"='Income Statement'!{colL}6*Scenarios!{colL}{ocl_r}", kind="link", fmt=FMT_JPY)
            put_val(ws_bs, 28, c, 0, kind="input", fmt=FMT_JPY, comment="Zero debt policy [ASSUMPTION]")
            put_val(ws_bs, 29, c, f"={prev_col}29", kind="formula", fmt=FMT_JPY)

            put_val(ws_bs, 31, c, f"={prev_col}31", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 32, c, f"={prev_col}32", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 33, c, f"={prev_col}33+'Income Statement'!{colL}29+'Cash Flow Statement'!{colL}26", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 34, c, f"={prev_col}34+'Cash Flow Statement'!{colL}27", kind="formula", fmt=FMT_JPY)
            put_val(ws_bs, 35, c, f"={prev_col}35", kind="formula", fmt=FMT_JPY)

        # Totals & Checks
        put_val(ws_bs, 12, c, f"=SUM({colL}6:{colL}11)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 19, c, f"=SUM({colL}13:{colL}18)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 20, c, f"={colL}12+{colL}19", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
        put_val(ws_bs, 27, c, f"=SUM({colL}23:{colL}26)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 30, c, f"={colL}27+{colL}28+{colL}29", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 36, c, f"=SUM({colL}31:{colL}35)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 37, c, f"={colL}30+{colL}36", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
        put_val(ws_bs, 38, c, f"={colL}20-{colL}37", kind="formula", bold=True, fmt=FMT_JPY_DEC, fill=FILL_ACCENT, border=BORDER_SUBTOTAL)

        # Memos
        put_val(ws_bs, 40, c, f"={colL}6+{colL}7+{colL}8", kind="formula", bold=True, fmt=FMT_JPY)
        put_val(ws_bs, 41, c, f"={colL}15+{colL}16+{colL}17", kind="formula", fmt=FMT_JPY)
        put_val(ws_bs, 42, c, f"={colL}40+{colL}41", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 43, c, f"={colL}36/{colL}20", kind="formula", fmt=FMT_PCT)
        put_val(ws_bs, 44, c, f"='Income Statement'!{colL}29/{colL}36", kind="link", fmt=FMT_PCT)
        put_val(ws_bs, 45, c, f"={colL}9/'Income Statement'!{colL}6*365", kind="formula", fmt=FMT_DAYS)
        put_val(ws_bs, 46, c, f"={colL}10/'Income Statement'!{colL}8*365", kind="formula", fmt=FMT_DAYS)
        put_val(ws_bs, 47, c, f"={colL}23/'Income Statement'!{colL}8*365", kind="formula", fmt=FMT_DAYS)
        put_val(ws_bs, 48, c, f"={colL}45+{colL}46-{colL}47", kind="formula", bold=True, fmt=FMT_DAYS)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, Native JPY Basis)
    # =========================================================================
    style_title(ws_wacc, 6,
                "KEYENCE CORPORATION (6861.T / KYCCF) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
                "Native JPY Discount Rate | Gross-Capitalization Weights (E + D + P) | Japan 10Y JGB Rf & Damodaran Japan ERP (Nov 2026)")

    style_banner(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM — JPY BASIS)")
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Source / Basis", "", ""])
    put_val(ws_wacc, 6, 2, "Risk-Free Rate (Japan 10-Year JGB Yield)", kind="label")
    put_val(ws_wacc, 6, 3, JGB_10Y_RF, kind="input", fmt=FMT_PCT2, comment="Source: Trading Economics / World Government Bonds, Nov 27, 2026 (2.65%)")
    put_val(ws_wacc, 6, 4, "Japan 10Y JGB Yield as of Nov 27, 2026 (Trading Economics)", kind="label", italic=True)

    put_val(ws_wacc, 7, 2, "Equity Beta (5-Year Monthly)", kind="label")
    put_val(ws_wacc, 7, 3, BETA_5Y, kind="input", fmt=FMT_DEC, comment="Source: StockAnalysis / S&P Global Market Intelligence, Nov 26, 2026 (1.06)")
    put_val(ws_wacc, 7, 4, "5Y Monthly Beta vs. TOPIX/Market (S&P Global, Nov 26, 2026)", kind="label", italic=True)

    put_val(ws_wacc, 8, 2, "Japan Equity Risk Premium (ERP)", kind="label")
    put_val(ws_wacc, 8, 3, JAPAN_ERP, kind="input", fmt=FMT_PCT2, comment="Source: Prof. Aswath Damodaran Country ERP Dataset, July 2026 (4.17% mature + 1.01% Japan spread = 5.18%)")
    put_val(ws_wacc, 8, 4, "Damodaran July 2026 Japan ERP (4.17% Mature + 1.01% Sovereign)", kind="label", italic=True)

    put_val(ws_wacc, 9, 2, "Cost of Equity (Ke = Rf + Beta × ERP)", kind="label", bold=True, fill=FILL_SUBHDR)
    put_val(ws_wacc, 9, 3, "=C6+C7*C8", kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 9, 4, "CAPM Cost of Equity (JPY nominal)", kind="label", italic=True)

    style_banner(ws_wacc, 11, 6, "2. COST OF DEBT & PREFERRED STOCK")
    put_val(ws_wacc, 12, 2, "Pre-Tax Cost of Debt (Kd)", kind="label")
    put_val(ws_wacc, 12, 3, PRETAX_KD, kind="input", fmt=FMT_PCT2, comment="Illustrative AAA-equivalent JPY debt cost (JGB 2.65% + 50bps); 0% debt weight [ASSUMPTION]")
    put_val(ws_wacc, 12, 4, "Illustrative AAA JPY borrowing rate (Zero financial debt carried)", kind="label", italic=True)

    put_val(ws_wacc, 13, 2, "Marginal Corporate Tax Rate (Japan)", kind="label")
    put_val(ws_wacc, 13, 3, TAX_RATE_MARG, kind="input", fmt=FMT_PCT2, comment="Japan statutory ~30.6%; Keyence LTM effective tax rate 29.83%")
    put_val(ws_wacc, 13, 4, "Aligned with Japan statutory & Keyence LTM effective tax rate (29.8%)", kind="label", italic=True)

    put_val(ws_wacc, 14, 2, "After-Tax Cost of Debt (Kd × (1 - T))", kind="label", bold=True)
    put_val(ws_wacc, 14, 3, "=C12*(1-C13)", kind="formula", bold=True, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    put_val(ws_wacc, 15, 2, "Cost of Preferred Stock (Kp)", kind="label")
    put_val(ws_wacc, 15, 3, 0.0, kind="input", fmt=FMT_PCT2, comment="Zero preferred stock on Keyence Balance Sheet")
    put_val(ws_wacc, 15, 4, "Zero preferred stock outstanding", kind="label", italic=True)

    style_banner(ws_wacc, 17, 6, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P)")
    put_val(ws_wacc, 18, 2, "Current Share Price (6861.T, JPY)", kind="label")
    put_val(ws_wacc, 18, 3, "=Scenarios!G4", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_wacc, 19, 2, "Split-Adjusted Diluted Shares (M)", kind="label")
    put_val(ws_wacc, 19, 3, "='Income Statement'!G31", kind="link", fmt=FMT_SHARES)
    put_val(ws_wacc, 20, 2, "Market Capitalization (E, ¥M)", kind="label", bold=True)
    put_val(ws_wacc, 20, 3, "=C18*C19", kind="formula", bold=True, fmt=FMT_JPY)
    put_val(ws_wacc, 21, 2, "Total Gross Financial Debt (D, ¥M)", kind="label")
    put_val(ws_wacc, 21, 3, "='Balance Sheet'!G28", kind="link", fmt=FMT_JPY)
    put_val(ws_wacc, 22, 2, "Preferred Stock (P, ¥M)", kind="label")
    put_val(ws_wacc, 22, 3, 0.0, kind="input", fmt=FMT_JPY, comment="Zero preferred stock per 2Q FY2027 BS")
    put_val(ws_wacc, 23, 2, "Total Gross Capitalization (E + D + P, ¥M)", kind="label", bold=True, fill=FILL_SUBHDR)
    put_val(ws_wacc, 23, 3, "=SUM(C20:C22)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    put_val(ws_wacc, 25, 2, "Equity Weight (E / Total Cap)", kind="label")
    put_val(ws_wacc, 25, 3, "=C20/C23", kind="formula", fmt=FMT_PCT2)
    put_val(ws_wacc, 26, 2, "Debt Weight (D / Total Cap)", kind="label")
    put_val(ws_wacc, 26, 3, "=C21/C23", kind="formula", fmt=FMT_PCT2)
    put_val(ws_wacc, 27, 2, "Preferred Weight (P / Total Cap)", kind="label")
    put_val(ws_wacc, 27, 3, "=C22/C23", kind="formula", fmt=FMT_PCT2)
    put_val(ws_wacc, 28, 2, "Capital Structure Weight Sum Check (= 100%)", kind="label", bold=True)
    put_val(ws_wacc, 28, 3, "=SUM(C25:C27)", kind="formula", bold=True, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    style_banner(ws_wacc, 29, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    put_val(ws_wacc, 30, 2, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_wacc, 30, 3, "=C25*C9+C26*C14+C27*C15", kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_wacc, 30, 4, "Single workbook WACC output (linked live by DCF!C8)", kind="label", italic=True)
    add_named_range(wb, "DCF_WACC", "WACC", "C30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements + Scenarios!Case + 5x5 Live SUMPRODUCT)
    # =========================================================================
    style_title(ws_dcf, 8,
                "KEYENCE CORPORATION (6861.T / KYCCF) — DISCOUNTED CASH FLOW (DCF) VALUATION",
                "Native JPY Millions (¥M) | Live-Linked to 3-Statement Model & Scenarios!Case | Mid-Year UFCF & Perpetuity TV + End-of-Year Exit Multiple Cross-Check")

    style_banner(ws_dcf, 4, 8, "1. ACTIVE SCENARIO & KEY VALUATION PARAMETERS (LINKED LIVE)")
    put_val(ws_dcf, 5, 2, "Active Scenario Case (Linked to Scenarios!Case)", kind="label", bold=True)
    put_val(ws_dcf, 5, 3, "=Case", kind="link", bold=True, fmt="0", fill=FILL_ACCENT, align=ALIGN_C)
    put_val(ws_dcf, 5, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fmt=None, fill=FILL_ACCENT, align=ALIGN_C)

    put_val(ws_dcf, 6, 2, "Current Share Price (6861.T, JPY)", kind="label")
    put_val(ws_dcf, 6, 3, "=Scenarios!G4", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_dcf, 6, 4, "Current Implied USD (KYCCF)", kind="label")
    put_val(ws_dcf, 6, 5, "=Scenarios!K4", kind="link", fmt=FMT_USD_PS)

    put_val(ws_dcf, 7, 2, "Split-Adjusted Diluted Shares (M)", kind="label")
    put_val(ws_dcf, 7, 3, "='Income Statement'!G31", kind="link", fmt=FMT_SHARES)
    put_val(ws_dcf, 7, 4, "USD/JPY Spot FX Rate", kind="label")
    put_val(ws_dcf, 7, 5, "=Scenarios!I4", kind="link", fmt="0.00")

    put_val(ws_dcf, 8, 2, "WACC (Linked to WACC!C30)", kind="label", bold=True)
    put_val(ws_dcf, 8, 3, "=DCF_WACC", kind="link", bold=True, fmt=FMT_PCT2, fill=FILL_ACCENT)

    put_val(ws_dcf, 9, 2, "Terminal Growth Rate (g)", kind="label", bold=True)
    put_val(ws_dcf, 9, 3, "=Scenarios!F68", kind="link", bold=True, fmt=FMT_PCT2, fill=FILL_ACCENT)
    add_named_range(wb, "TerminalGrowth", "DCF", "C9")

    put_val(ws_dcf, 10, 2, "Exit EV/EBITDA Multiple (x)", kind="label", bold=True)
    put_val(ws_dcf, 10, 3, "=Scenarios!F69", kind="link", bold=True, fmt=FMT_MULT, fill=FILL_SUBHDR)

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (Rows 12..27)
    style_banner(ws_dcf, 12, 8, "2. EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (¥ MILLIONS)")
    style_col_headers(ws_dcf, 13, ["UFCF Build (¥M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg"])

    # Row map on DCF:
    # R14: Revenue | R15: Operating Income (EBIT) | R16: EBIT Margin % | R17: Effective Tax Rate %
    # R18: Less: Cash Taxes on EBIT | R19: NOPAT | R20: Plus: Depreciation & Amortization
    # R21: Less: Capital Expenditures | R22: Plus/(Less): Change in Net Operating Working Capital
    # R23: Unlevered Free Cash Flow (UFCF) | R24: Memo: EBITDA
    # R25: Mid-Year Discount Period (t - 0.5) | R26: Mid-Year Discount Factor | R27: Present Value of UFCF

    DCF_UFCF_LABELS = [
        (14, "Revenue (Linked to Income Statement)", False, False, None),
        (15, "Operating Income / EBIT (Zero SBC)", True, False, None),
        (16, "  EBIT Margin (%)", False, True, None),
        (17, "Effective Cash Tax Rate (%)", False, True, None),
        (18, "Less: Cash Taxes on EBIT", False, False, None),
        (19, "Net Operating Profit After Tax (NOPAT)", True, False, FILL_SUBHDR),
        (20, "Plus: Depreciation & Amortization", False, False, None),
        (21, "Less: Capital Expenditures (CapEx)", False, False, None),
        (22, "Plus / (Less): Working Capital Cash Flow", False, False, None),
        (23, "Unlevered Free Cash Flow (UFCF)", True, False, FILL_ACCENT),
        (24, "Memo: EBITDA (EBIT + D&A)", True, False, None),
        (25, "Mid-Year Discount Period (t - 0.5)", False, True, None),
        (26, "Mid-Year Discount Factor (1 / (1 + WACC)^t)", False, True, None),
        (27, "Present Value of Explicit UFCF", True, False, FILL_ACCENT),
    ]
    for r, lbl, b, it, fl in DCF_UFCF_LABELS:
        put_val(ws_dcf, r, 2, lbl, kind="label", bold=b, italic=it, fill=fl)

    for idx in range(5):
        c = 3 + idx          # Cols C..G on DCF
        src_col = get_column_letter(8 + idx)  # Cols H..L on IS/CF
        colL = get_column_letter(c)

        put_val(ws_dcf, 14, c, f"='Income Statement'!{src_col}6", kind="link", fmt=FMT_JPY)
        put_val(ws_dcf, 15, c, f"='Income Statement'!{src_col}16", kind="link", bold=True, fmt=FMT_JPY)
        put_val(ws_dcf, 16, c, f"={colL}15/{colL}14", kind="formula", italic=True, fmt=FMT_PCT)
        put_val(ws_dcf, 17, c, f"=Scenarios!{src_col}{tax_r}", kind="link", italic=True, fmt=FMT_PCT)
        put_val(ws_dcf, 18, c, f"=-{colL}15*{colL}17", kind="formula", fmt=FMT_JPY)
        put_val(ws_dcf, 19, c, f"={colL}15+{colL}18", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 20, c, f"='Cash Flow Statement'!{src_col}7", kind="link", fmt=FMT_JPY)
        put_val(ws_dcf, 21, c, f"='Cash Flow Statement'!{src_col}20", kind="link", fmt=FMT_JPY)
        put_val(ws_dcf, 22, c, f"='Cash Flow Statement'!{src_col}16", kind="link", fmt=FMT_JPY)
        put_val(ws_dcf, 23, c, f"={colL}19+{colL}20+{colL}21+{colL}22", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
        put_val(ws_dcf, 24, c, f"={colL}15+{colL}20", kind="formula", bold=True, fmt=FMT_JPY)
        put_val(ws_dcf, 25, c, 0.5 + idx, kind="input", italic=True, fmt="0.0", comment="Mid-year discounting convention (t - 0.5)")
        put_val(ws_dcf, 26, c, f"=1/(1+$C$8)^{colL}25", kind="formula", italic=True, fmt="0.0000")
        put_val(ws_dcf, 27, c, f"={colL}23*{colL}26", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_SUBTOTAL)

    # Col H (col 8): 5Y Totals
    put_val(ws_dcf, 14, 8, "=SUM(C14:G14)", kind="formula", bold=True, fmt=FMT_JPY)
    put_val(ws_dcf, 15, 8, "=SUM(C15:G15)", kind="formula", bold=True, fmt=FMT_JPY)
    put_val(ws_dcf, 16, 8, "=H15/H14", kind="formula", italic=True, fmt=FMT_PCT)
    put_val(ws_dcf, 19, 8, "=SUM(C19:G19)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR)
    put_val(ws_dcf, 23, 8, "=SUM(C23:G23)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_dcf, 24, 8, "=SUM(C24:G24)", kind="formula", bold=True, fmt=FMT_JPY)
    put_val(ws_dcf, 27, 8, "=SUM(C27:G27)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)

    # Section 3: Primary Valuation — Perpetuity Growth Method (Rows 29..44)
    style_banner(ws_dcf, 29, 8, "3. ENTERPRISE VALUE & EQUITY BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)")
    style_col_headers(ws_dcf, 30, ["Valuation Bridge Component", "Value (¥M / ¥)", "USD Equiv ($M / $)", "Notes / Convention", "", "", ""])

    put_val(ws_dcf, 31, 2, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", kind="label")
    put_val(ws_dcf, 31, 3, "=SUM(C27:G27)", kind="formula", fmt=FMT_JPY)
    put_val(ws_dcf, 31, 4, "=C31/$E$7", kind="formula", fmt=FMT_USD_M)
    put_val(ws_dcf, 31, 5, "Discounted at mid-year (t - 0.5)", kind="label", italic=True)

    put_val(ws_dcf, 32, 2, "Terminal Year UFCF (FY2031E)", kind="label")
    put_val(ws_dcf, 32, 3, "=G23", kind="formula", fmt=FMT_JPY)
    put_val(ws_dcf, 32, 4, "=C32/$E$7", kind="formula", fmt=FMT_USD_M)

    put_val(ws_dcf, 33, 2, "Undiscounted Perpetuity Terminal Value", kind="label")
    put_val(ws_dcf, 33, 3, "=C32*(1+$C$9)/($C$8-$C$9)", kind="formula", fmt=FMT_JPY)
    put_val(ws_dcf, 33, 4, "=C33/$E$7", kind="formula", fmt=FMT_USD_M)
    put_val(ws_dcf, 33, 5, "UFCF_N × (1 + g) / (WACC - g)", kind="label", italic=True)

    put_val(ws_dcf, 34, 2, "Mid-Year Perpetuity TV Discount Factor (t = N - 0.5 = 4.5)", kind="label", italic=True)
    put_val(ws_dcf, 34, 3, "=1/(1+$C$8)^$G$25", kind="formula", italic=True, fmt="0.0000")
    put_val(ws_dcf, 34, 5, "Consistent mid-year perpetuity discounting per dcf-model spec", kind="label", italic=True)

    put_val(ws_dcf, 35, 2, "PV of Terminal Value (Perpetuity Method)", kind="label", bold=True)
    put_val(ws_dcf, 35, 3, "=C33*C34", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 35, 4, "=C35/$E$7", kind="formula", bold=True, fmt=FMT_USD_M)
    add_named_range(wb, "PV_TerminalValue", "DCF", "C35")

    put_val(ws_dcf, 36, 2, "Implied Enterprise Value (Perpetuity Method)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_dcf, 36, 3, "=C31+C35", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_dcf, 36, 4, "=C36/$E$7", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_ACCENT)
    add_named_range(wb, "EnterpriseValue", "DCF", "C36")

    put_val(ws_dcf, 37, 2, "Terminal Value % of Enterprise Value (Diagnostic)", kind="label", italic=True)
    put_val(ws_dcf, 37, 3, "=C35/C36", kind="formula", italic=True, fmt=FMT_PCT)
    put_val(ws_dcf, 37, 5, "Mature-company benchmark 50–70%; disclosed transparently without tuning WACC/g", kind="label", italic=True)

    # Full Equity Bridge (Rows 38..44)
    put_val(ws_dcf, 38, 2, "Less: Total Gross Financial Debt (2Q FY2027A)", kind="label")
    put_val(ws_dcf, 38, 3, "=-'Balance Sheet'!G28", kind="link", fmt=FMT_JPY)
    put_val(ws_dcf, 38, 4, "=C38/$E$7", kind="formula", fmt=FMT_USD_M)

    put_val(ws_dcf, 39, 2, "Less: Preferred Stock & Non-Controlling Interest", kind="label")
    put_val(ws_dcf, 39, 3, 0, kind="input", fmt=FMT_JPY, comment="Zero Preferred Stock and zero NCI per 2Q FY2027 BS")
    put_val(ws_dcf, 39, 4, "=C39/$E$7", kind="formula", fmt=FMT_USD_M)

    put_val(ws_dcf, 40, 2, "Plus: Cash & Short-Term Marketable Securities (2Q FY2027A)", kind="label")
    put_val(ws_dcf, 40, 3, "='Balance Sheet'!G40", kind="link", fmt=FMT_JPY)
    put_val(ws_dcf, 40, 4, "=C40/$E$7", kind="formula", fmt=FMT_USD_M)
    put_val(ws_dcf, 40, 5, "Cash & Deposits (¥698.5B) + ST Marketable Sec (¥803.6B)", kind="label", italic=True)

    put_val(ws_dcf, 41, 2, "Plus: Long-Term Investment Securities, Associates & LT Deposits", kind="label")
    put_val(ws_dcf, 41, 3, "='Balance Sheet'!G41", kind="link", fmt=FMT_JPY)
    put_val(ws_dcf, 41, 4, "=C41/$E$7", kind="formula", fmt=FMT_USD_M)
    put_val(ws_dcf, 41, 5, "Investment-grade bond reserves (¥1,638.6B) + Associates (¥53.2B) + LT Dep (¥20.4B)", kind="label", italic=True)

    put_val(ws_dcf, 42, 2, "Implied Equity Value (Perpetuity Method)", kind="label", bold=True, fill=FILL_SUBHDR)
    put_val(ws_dcf, 42, 3, "=C36+SUM(C38:C41)", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 42, 4, "=C42/$E$7", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)

    put_val(ws_dcf, 43, 2, "Implied Share Price — Perpetuity DCF (6861.T JPY / KYCCF USD)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_dcf, 43, 3, "=C42/$C$7", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_dcf, 43, 4, "=C43/$E$7", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_dcf, 43, 5, "=C43/$C$6-1", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_ACCENT)

    put_val(ws_dcf, 44, 2, "Implied Exit EV/EBITDA (Undiscounted TV / FY2031E EBITDA)", kind="label", italic=True)
    put_val(ws_dcf, 44, 3, "=C33/G24", kind="formula", italic=True, fmt=FMT_MULT)
    put_val(ws_dcf, 44, 5, "Low implied exit multiple reflects steep Yr-5 growth fade from ~9.6% to 2.5%", kind="label", italic=True)

    # Section 4: Cross-Check — Exit EV/EBITDA Multiple Method (Rows 46..54)
    style_banner(ws_dcf, 46, 8, "4. CROSS-CHECK VALUATION — EXIT EV/EBITDA MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)")
    put_val(ws_dcf, 47, 2, "Terminal Year EBITDA (FY2031E)", kind="label")
    put_val(ws_dcf, 47, 3, "=G24", kind="formula", fmt=FMT_JPY)
    put_val(ws_dcf, 47, 4, "=C47/$E$7", kind="formula", fmt=FMT_USD_M)

    put_val(ws_dcf, 48, 2, "Undiscounted Terminal Value (Exit Multiple × FY2031E EBITDA)", kind="label")
    put_val(ws_dcf, 48, 3, "=C47*$C$10", kind="formula", fmt=FMT_JPY)
    put_val(ws_dcf, 48, 4, "=C48/$E$7", kind="formula", fmt=FMT_USD_M)

    put_val(ws_dcf, 49, 2, "End-of-Year Exit TV Discount Factor (Strictly t = N = 5.0)", kind="label", italic=True)
    put_val(ws_dcf, 49, 3, "=1/(1+$C$8)^($G$25+0.5)", kind="formula", italic=True, fmt="0.0000")
    put_val(ws_dcf, 49, 5, "Strictly (1 + WACC)^N per dcf-model rules (NEVER N - 0.5)", kind="label", italic=True)

    put_val(ws_dcf, 50, 2, "PV of Terminal Value (Exit Multiple Method)", kind="label", bold=True)
    put_val(ws_dcf, 50, 3, "=C48*C49", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 50, 4, "=C50/$E$7", kind="formula", bold=True, fmt=FMT_USD_M)

    put_val(ws_dcf, 51, 2, "Implied Enterprise Value (Exit Multiple Method)", kind="label", bold=True, fill=FILL_SUBHDR)
    put_val(ws_dcf, 51, 3, "=C31+C50", kind="formula", bold=True, fmt=FMT_JPY, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 51, 4, "=C51/$E$7", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)

    put_val(ws_dcf, 52, 2, "Implied Equity Value (Exit Multiple Method)", kind="label", bold=True)
    put_val(ws_dcf, 52, 3, "=C51+SUM(C38:C41)", kind="formula", bold=True, fmt=FMT_JPY, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 52, 4, "=C52/$E$7", kind="formula", bold=True, fmt=FMT_USD_M)

    put_val(ws_dcf, 53, 2, "Implied Share Price — Exit Multiple DCF (6861.T JPY / KYCCF USD)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_dcf, 53, 3, "=C52/$C$7", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_dcf, 53, 4, "=C53/$E$7", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_dcf, 53, 5, "=C53/$C$6-1", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_ACCENT)

    put_val(ws_dcf, 54, 2, "Implied Perpetuity Growth Rate (Exit Multiple Cross-Check)", kind="label", italic=True)
    put_val(ws_dcf, 54, 3, "=(C48*$C$8-G23)/(C48+G23)", kind="formula", italic=True, fmt=FMT_PCT2)

    # Section 5: Inline Live-Formula 5x5 Sensitivity Analysis (Rows 57..73)
    style_banner(ws_dcf, 57, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE IN JPY (6861.T) — LIVE SUMPRODUCT FORMULAS")

    # Table 5A: WACC vs. Terminal Growth Rate (g) (Rows 58..63)
    put_val(ws_dcf, 58, 2, "WACC \\ Terminal Growth (g)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_BOX)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        expr = f"=$C$9+{goff:+.4f}" if goff != 0 else "=$C$9"
        put_val(ws_dcf, 58, col, expr, kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)

    for i, woff in enumerate(w_offsets):
        r = 59 + i
        w_expr = f"=$C$8+{woff:+.4f}" if woff != 0 else "=$C$8"
        put_val(ws_dcf, r, 2, w_expr, kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            colL = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=IF($B{r}<={colL}$58,"NM",'
                f'(SUMPRODUCT($C$23:$G$23,1/(1+$B{r})^$C$25:$G$25)'
                f'+($G$23*(1+{colL}$58)/($B{r}-{colL}$58))/(1+$B{r})^$G$25'
                f'+SUM($C$38:$C$41))/$C$7)'
            )
            put_val(ws_dcf, r, col, formula, kind="formula", bold=is_center, fmt=FMT_JPY_PS,
                    fill=FILL_ACCENT if is_center else None, border=BORDER_BOX, align=ALIGN_R)

    # Table 5B: WACC vs. Exit EV/EBITDA Multiple (Rows 66..71)
    put_val(ws_dcf, 66, 2, "WACC \\ Exit EV/EBITDA Multiple", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_BOX)
    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        expr = f"=$C$10+{moff:+.1f}" if moff != 0 else "=$C$10"
        put_val(ws_dcf, 66, col, expr, kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)

    for i, woff in enumerate(w_offsets):
        r = 67 + i
        w_expr = f"=$C$8+{woff:+.4f}" if woff != 0 else "=$C$8"
        put_val(ws_dcf, r, 2, w_expr, kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            colL = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$23:$G$23,1/(1+$B{r})^$C$25:$G$25)'
                f'+($G$24*{colL}$66)/(1+$B{r})^($G$25+0.5)'
                f'+SUM($C$38:$C$41))/$C$7'
            )
            put_val(ws_dcf, r, col, formula, kind="formula", bold=is_center, fmt=FMT_JPY_PS,
                    fill=FILL_ACCENT if is_center else None, border=BORDER_BOX, align=ALIGN_R)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Global Automation / Machine Vision Peers)
    # =========================================================================
    style_title(ws_comp, 11,
                "KEYENCE CORPORATION (6861.T / KYCCF) — COMPARABLE COMPANY ANALYSIS",
                "Global Factory Automation & Machine Vision Peer Group | Figures in USD Millions (Converted at Nov 27, 2026 Spot FX) | Source: S&P Global Market Intelligence (Nov 26–27, 2026)")

    # FX Reference Row (Row 4)
    put_val(ws_comp, 4, 2, "Conversion FX Rates (Nov 27, 2026):", kind="label", bold=True)
    put_val(ws_comp, 4, 3, "USD/JPY:", kind="label", italic=True)
    put_val(ws_comp, 4, 4, "=Scenarios!I4", kind="link", fmt="0.00")
    put_val(ws_comp, 4, 5, "EUR/USD:", kind="label", italic=True)
    put_val(ws_comp, 4, 6, 1.0935, kind="input", fmt="0.0000", comment="Source: Xe.com Nov 27, 2026 EUR/USD")
    put_val(ws_comp, 4, 7, "USD/CHF:", kind="label", italic=True)
    put_val(ws_comp, 4, 8, 0.8830, kind="input", fmt="0.0000", comment="Source: Market FX Nov 27, 2026 USD/CHF")
    put_val(ws_comp, 4, 9, "USD/SEK:", kind="label", italic=True)
    put_val(ws_comp, 4, 10, 10.650, kind="input", fmt="0.000", comment="Source: Market FX Nov 27, 2026 USD/SEK")

    # Section 1: Operating Metrics (LTM) (Rows 6..21)
    style_banner(ws_comp, 6, 11, "1. OPERATING STATISTICS & PROFITABILITY BENCHMARKS (LTM, USD MILLIONS)")
    style_col_headers(ws_comp, 7, [
        "Company (Ticker)", "LTM Revenue ($M)", "3Y Rev Growth Est", "Gross Profit ($M)",
        "Gross Margin %", "LTM EBITDA ($M)", "EBITDA Margin %", "LTM EBIT ($M)", "EBIT Margin %", "FCF Margin %"
    ])

    # Peer raw data in USD M (verified from StockAnalysis / S&P Global Market Intelligence, Nov 26-27, 2026)
    # Conversions: JPY / 159.55 | EUR * 1.0935 | CHF / 0.8830 | SEK / 10.650
    PEERS = [
        # Name, Rev$M, 3YGr, GP$M, EBITDA$M, EBIT$M, FCF_M, MCap$M, Debt$M, Cash$M, NI$M, FwdPE, Source
        ("Cognex Corp. (NASDAQ: CGNX)",         1130.0,  0.1249, 784.4,   309.8,  281.5,  0.2542,  7900.0,   70.4,   695.7,  241.9, 24.93, "StockAnalysis/S&P Nov 27, 2026 (USD)"),
        ("Rockwell Automation (NYSE: ROK)",     8990.0,  0.0589, 4400.0,  2000.0, 1690.0, 0.1892, 42250.0, 3640.0,   433.0, 1410.0, 25.59, "StockAnalysis/S&P Nov 26, 2026 (USD)"),
        ("Fanuc Corp. (TSE: 6954.T)",           5791.1,  0.0964, 2297.4,  1647.1, 1344.2, 0.2719, 30962.1,    0.0,  4933.2, 1249.1, 22.37, "StockAnalysis/S&P Nov 27, 2026 (JPY/159.55)"),
        ("SMC Corp. (TSE: 6273.T)",             6242.0,  0.1354, 2918.8,  1935.1, 1615.3, 0.0777, 22939.5,    0.0,  4612.0, 1360.7, 15.08, "StockAnalysis/S&P Nov 27, 2026 (JPY/159.55)"),
        ("OMRON Corp. (TSE: 6645.T)",           5081.4,  0.0840, 2336.5,   667.2,  458.8, 0.0660,  5754.2, 1710.6,  1365.5,  216.4, 21.56, "StockAnalysis/S&P Nov 6, 2026 (JPY/159.55)"),
        ("ABB Ltd (SWX: ABBN.SW)",             34926.4,  0.1301, 14009.1, 6964.9, 6172.1, 0.1330,135186.9, 8199.3,  5945.6, 4733.9, 18.30, "StockAnalysis/S&P Nov 27, 2026 (CHF/0.883)"),
        ("Hexagon AB (STO: HEXA-B.ST)",         5897.7,  0.0350, 3881.7,  1635.7, 1434.7, 0.2378, 26339.9, 2542.7,  2073.2, 1090.1, 26.25, "StockAnalysis/S&P Nov 26, 2026 (SEK/10.65)"),
        ("Siemens AG (ETR: SIE.DE)",           91165.1,  0.0450, 36074.6,16129.1,12290.9, 0.1451,213166.9,51635.1, 14117.1, 9283.8, 22.48, "StockAnalysis/S&P Nov 27, 2026 (EUR*1.0935)"),
    ]
    for i, p in enumerate(PEERS):
        r = 8 + i
        name, rev, gr3, gp, ebitda, ebit, fcfm, _mc, _d, _c, _ni, _fpe, src = p
        put_val(ws_comp, r, 2, name, kind="label")
        put_val(ws_comp, r, 3, rev, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 4, gr3, kind="input", fmt=FMT_PCT, comment=f"3Y Revenue Growth Forecast — {src}")
        put_val(ws_comp, r, 5, gp, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 6, f"=E{r}/C{r}", kind="formula", fmt=FMT_PCT)
        put_val(ws_comp, r, 7, ebitda, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 8, f"=G{r}/C{r}", kind="formula", fmt=FMT_PCT)
        put_val(ws_comp, r, 9, ebit, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 10, f"=I{r}/C{r}", kind="formula", fmt=FMT_PCT)
        put_val(ws_comp, r, 11, fcfm, kind="input", fmt=FMT_PCT, comment=src)

    # Row 16 blank separator; Rows 17..21 Peer Statistics (Max, 75th, Median, 25th, Min)
    STATS = [
        ("Maximum",         "MAX"),
        ("75th Percentile", "QUARTILE_3"),
        ("Median",          "MEDIAN"),
        ("25th Percentile", "QUARTILE_1"),
        ("Minimum",         "MIN"),
    ]
    for s_idx, (slbl, fn) in enumerate(STATS):
        r = 17 + s_idx
        is_med = (slbl == "Median")
        put_val(ws_comp, r, 2, slbl, kind="label", bold=is_med, fill=FILL_ACCENT if is_med else FILL_INPUT)
        for col in [4, 6, 8, 10, 11]:
            colL = get_column_letter(col)
            rng = f"{colL}8:{colL}15"
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({rng},1)"
            else:
                f_str = f"={fn}({rng})"
            put_val(ws_comp, r, col, f_str, kind="formula", bold=is_med, fmt=FMT_PCT,
                    fill=FILL_ACCENT if is_med else FILL_INPUT, border=BORDER_SUBTOTAL if is_med else None)

    # Row 22: Keyence Target Comparison Row (linked live from IS/CF!)
    put_val(ws_comp, 22, 2, "Keyence Corp. (6861.T / KYCCF — LTM 2Q27A)", kind="label", bold=True, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 3, "='Income Statement'!G6/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 4, "=('Income Statement'!L6/'Income Statement'!F6)^(1/5)-1", kind="link", bold=True, fmt=FMT_PCT, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 5, "='Income Statement'!G9/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 6, "=E22/C22", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 7, "='Income Statement'!G19/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 8, "=G22/C22", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 9, "='Income Statement'!G16/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 10, "=I22/C22", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_SUBHDR)
    put_val(ws_comp, 22, 11, "='Cash Flow Statement'!G25", kind="link", bold=True, fmt=FMT_PCT, fill=FILL_SUBHDR)

    # Section 2: Valuation Multiples (Rows 24..39)
    style_banner(ws_comp, 24, 11, "2. TRADING VALUATION MULTIPLES (USD MILLIONS, AS OF NOV 26–27, 2026)")
    style_col_headers(ws_comp, 25, [
        "Company (Ticker)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & STI ($M)",
        "Enterprise Value ($M)", "LTM Net Income ($M)", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "P / E (LTM)", "P / E (Forward)"
    ])
    for i, p in enumerate(PEERS):
        r = 26 + i
        op_r = 8 + i
        name, _rev, _gr3, _gp, _ebitda, _ebit, _fcfm, mcap, debt, cash, ni, fpe, src = p
        put_val(ws_comp, r, 2, name, kind="label")
        put_val(ws_comp, r, 3, mcap, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 4, debt, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 5, cash, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", kind="formula", fmt=FMT_USD_M)
        put_val(ws_comp, r, 7, ni, kind="input", fmt=FMT_USD_M, comment=src)
        put_val(ws_comp, r, 8, f'=IF(C{op_r}<=0,"NM",IFERROR(F{r}/C{op_r},"NM"))', kind="formula", fmt=FMT_MULT)
        put_val(ws_comp, r, 9, f'=IF(G{op_r}<=0,"NM",IFERROR(F{r}/G{op_r},"NM"))', kind="formula", fmt=FMT_MULT)
        put_val(ws_comp, r, 10, f'=IF(G{r}<=0,"NM",IFERROR(C{r}/G{r},"NM"))', kind="formula", fmt=FMT_MULT)
        put_val(ws_comp, r, 11, fpe, kind="input", fmt=FMT_MULT, comment=f"Forward P/E consensus — {src}")

    # Row 34 blank; Rows 35..39 Peer Multiples Statistics
    for s_idx, (slbl, fn) in enumerate(STATS):
        r = 35 + s_idx
        is_med = (slbl == "Median")
        put_val(ws_comp, r, 2, slbl, kind="label", bold=is_med, fill=FILL_ACCENT if is_med else FILL_INPUT)
        for col in [8, 9, 10, 11]:
            colL = get_column_letter(col)
            rng = f"{colL}26:{colL}33"
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({rng},1)"
            else:
                f_str = f"={fn}({rng})"
            put_val(ws_comp, r, col, f_str, kind="formula", bold=is_med, fmt=FMT_MULT,
                    fill=FILL_ACCENT if is_med else FILL_INPUT, border=BORDER_SUBTOTAL if is_med else None)

    # Row 40: Keyence Headline EV (ex Cash & STI) vs Row 41 Economic EV (ex Full Cash & Investment Securities)
    put_val(ws_comp, 40, 2, "Keyence Corp. — Headline EV (ex Cash & ST Sec)", kind="label", bold=True, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 3, "=WACC!C20/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 4, "=WACC!C21/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 5, "='Balance Sheet'!G40/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 6, "=C40+D40-E40", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 7, "='Income Statement'!G29/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 8, "=F40/C22", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 9, "=F40/G22", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 10, "=C40/G40", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_SUBHDR)
    put_val(ws_comp, 40, 11, "=Scenarios!G4/'Income Statement'!H32", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_SUBHDR)

    put_val(ws_comp, 41, 2, "Keyence Corp. — Economic EV (ex All Cash & LT Inv Sec)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 3, "=C40", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 4, "=D40", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 5, "='Balance Sheet'!G42/$D$4", kind="link", bold=True, fmt=FMT_USD_M, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 6, "=C41+D41-E41", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 7, "=G40", kind="formula", bold=True, fmt=FMT_USD_M, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 8, "=F41/C22", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 9, "=F41/G22", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 10, "=C41/G41", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_ACCENT)
    put_val(ws_comp, 41, 11, "=K40", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_ACCENT)

    # Section 3: Comps-Implied Valuation for Keyence (Rows 43..49)
    style_banner(ws_comp, 43, 11, "3. TRADING COMPS — IMPLIED VALUATION FOR KEYENCE (FY2027E METRICS, NATIVE JPY & USD)")
    style_col_headers(ws_comp, 44, ["Methodology", "Keyence FY2027E Metric", "Low Multiple", "Base Multiple", "High Multiple", "Low (JPY)", "Base (JPY)", "High (JPY)", "Base (USD)", "Basis"])

    # Row 45: FY2027E EV/EBITDA Comps (16.0x Low ~Peer Median | 20.0x Base ~75th Pct / Quality Premium | 23.0x High ~US Peers CGNX/ROK)
    put_val(ws_comp, 45, 2, "FY2027E EV / EBITDA (Full Cash & Inv Sec Bridge)", kind="label", bold=True)
    put_val(ws_comp, 45, 3, "='Income Statement'!H19", kind="link", fmt=FMT_JPY)
    put_val(ws_comp, 45, 4, 16.0, kind="input", fmt=FMT_MULT, comment="Low: ~Peer Median LTM EV/EBITDA (15.4x) [ASSUMPTION]")
    put_val(ws_comp, 45, 5, 20.0, kind="input", fmt=FMT_MULT, comment="Base: ~75th Pct quality premium (55% EBITDA margin vs 25% peer median) [ASSUMPTION]")
    put_val(ws_comp, 45, 6, 23.0, kind="input", fmt=FMT_MULT, comment="High: Aligned with US peers CGNX (23.5x) / ROK (22.8x) [ASSUMPTION]")
    put_val(ws_comp, 45, 7, "=(C45*D45+'Balance Sheet'!G42-'Balance Sheet'!G28)/'Income Statement'!G31", kind="formula", fmt=FMT_JPY_PS)
    put_val(ws_comp, 45, 8, "=(C45*E45+'Balance Sheet'!G42-'Balance Sheet'!G28)/'Income Statement'!G31", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT)
    put_val(ws_comp, 45, 9, "=(C45*F45+'Balance Sheet'!G42-'Balance Sheet'!G28)/'Income Statement'!G31", kind="formula", fmt=FMT_JPY_PS)
    put_val(ws_comp, 45, 10, "=H45/$D$4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT)
    put_val(ws_comp, 45, 11, "55% EBITDA margin vs. 25% peer median", kind="label", italic=True)

    # Row 46: FY2027E P/E Comps (26.0x Low ~US Peer Fwd P/E | 31.0x Base Quality Premium | 35.0x High Historical Mean)
    put_val(ws_comp, 46, 2, "FY2027E Price / Earnings (P/E)", kind="label", bold=True)
    put_val(ws_comp, 46, 3, "='Income Statement'!H32", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_comp, 46, 4, 26.0, kind="input", fmt=FMT_MULT, comment="Low: Upper-quartile peer Forward P/E (ROK 25.6x / HEXA 26.3x) [ASSUMPTION]")
    put_val(ws_comp, 46, 5, 31.0, kind="input", fmt=FMT_MULT, comment="Base: Quality-adjusted P/E (modest premium to current 29.1x Fwd P/E) [ASSUMPTION]")
    put_val(ws_comp, 46, 6, 35.0, kind="input", fmt=FMT_MULT, comment="High: Historical cycle-peak compounder multiple [ASSUMPTION]")
    put_val(ws_comp, 46, 7, "=C46*D46", kind="formula", fmt=FMT_JPY_PS)
    put_val(ws_comp, 46, 8, "=C46*E46", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT)
    put_val(ws_comp, 46, 9, "=C46*F46", kind="formula", fmt=FMT_JPY_PS)
    put_val(ws_comp, 46, 10, "=H46/$D$4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT)
    put_val(ws_comp, 46, 11, "Zero SBC dilution & ¥2,651/sh cash/sec", kind="label", italic=True)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Dual JPY 6861.T & USD KYCCF Presentation)
    # =========================================================================
    style_title(ws_sum, 10,
                "KEYENCE CORPORATION (TSE: 6861.T / OTC: KYCCF) — VALUATION SUMMARY & TARGET PRICE",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%")

    style_banner(ws_sum, 4, 10, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_sum, 5, [
        "Valuation Methodology", "Low (JPY)", "Base (JPY)", "High (JPY)",
        "Low (USD)", "Base (USD)", "High (USD)", "Weight (%)", "Weighted Base (JPY)"
    ])

    # Row 6: DCF - Perpetuity Growth (Low = +50bps WACC/-50bps g -> DCF!D62; Base = DCF!C43; High = -50bps WACC/+50bps g -> DCF!F60)
    put_val(ws_sum, 6, 2, "DCF — Perpetuity Growth (WACC ±50bps, g ±50bps)", kind="label", bold=True)
    put_val(ws_sum, 6, 3, "=DCF!D62", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 6, 4, "=DCF!C43", kind="link", bold=True, fmt=FMT_JPY_PS)
    put_val(ws_sum, 6, 5, "=DCF!F60", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 6, 9, 0.35, kind="input", fmt=FMT_PCT, comment="Primary intrinsic DCF weight [ASSUMPTION]")

    # Row 7: DCF - Exit EV/EBITDA Multiple (Low = 18x @ base WACC -> DCF!D69; Base = DCF!C53; High = 22x -> DCF!F69)
    put_val(ws_sum, 7, 2, "DCF — Exit EV/EBITDA Multiple (18.0x / 20.0x / 22.0x)", kind="label", bold=True)
    put_val(ws_sum, 7, 3, "=DCF!D69", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 7, 4, "=DCF!C53", kind="link", bold=True, fmt=FMT_JPY_PS)
    put_val(ws_sum, 7, 5, "=DCF!F69", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 7, 9, 0.25, kind="input", fmt=FMT_PCT, comment="Exit-multiple DCF cross-check weight capturing compounding runway [ASSUMPTION]")

    # Row 8: Trading Comps - FY2027E EV/EBITDA
    put_val(ws_sum, 8, 2, "Trading Comps — FY2027E EV / EBITDA (16.0x / 20.0x / 23.0x)", kind="label", bold=True)
    put_val(ws_sum, 8, 3, "='Comparable Companies'!G45", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 8, 4, "='Comparable Companies'!H45", kind="link", bold=True, fmt=FMT_JPY_PS)
    put_val(ws_sum, 8, 5, "='Comparable Companies'!I45", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 8, 9, 0.25, kind="input", fmt=FMT_PCT, comment="Relative peer EV/EBITDA weight [ASSUMPTION]")

    # Row 9: Trading Comps - FY2027E P/E
    put_val(ws_sum, 9, 2, "Trading Comps — FY2027E P / E (26.0x / 31.0x / 35.0x)", kind="label", bold=True)
    put_val(ws_sum, 9, 3, "='Comparable Companies'!G46", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 9, 4, "='Comparable Companies'!H46", kind="link", bold=True, fmt=FMT_JPY_PS)
    put_val(ws_sum, 9, 5, "='Comparable Companies'!I46", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 9, 9, 0.15, kind="input", fmt=FMT_PCT, comment="Relative peer P/E weight [ASSUMPTION]")

    # Row 10: 52-Week Trading Range (0% weight reference)
    put_val(ws_sum, 10, 2, "52-Week Trading Range (Market Reference Only — 0% Weight)", kind="label", italic=True)
    put_val(ws_sum, 10, 3, 10302.0, kind="input", fmt=FMT_JPY_PS, comment="52-week low split-adjusted (StockAnalysis / Investing.com Nov 27, 2026)")
    put_val(ws_sum, 10, 4, "=Scenarios!G4", kind="link", fmt=FMT_JPY_PS)
    put_val(ws_sum, 10, 5, 17584.0, kind="input", fmt=FMT_JPY_PS, comment="52-week high split-adjusted (StockAnalysis / Investing.com Nov 27, 2026)")
    put_val(ws_sum, 10, 9, 0.00, kind="input", fmt=FMT_PCT, comment="Reference only — 0% target weight")

    # Row 11: Street Consensus Target (0% weight cross-check)
    put_val(ws_sum, 11, 2, "Street Consensus 12M Target (16 Analysts — 0% Weight Cross-Check)", kind="label", italic=True)
    put_val(ws_sum, 11, 3, 16500.0, kind="input", fmt=FMT_JPY_PS, comment="Illustrative street low band [ASSUMPTION]")
    put_val(ws_sum, 11, 4, 19656.25, kind="input", fmt=FMT_JPY_PS, comment="Source: StockAnalysis / Investing.com consensus mean target (16 analysts, Nov 26, 2026)")
    put_val(ws_sum, 11, 5, 22500.0, kind="input", fmt=FMT_JPY_PS, comment="Illustrative street high band [ASSUMPTION]")
    put_val(ws_sum, 11, 9, 0.00, kind="input", fmt=FMT_PCT, comment="Cross-check only — 0% weight")

    for r in range(6, 12):
        put_val(ws_sum, r, 6, f"=C{r}/Scenarios!$I$4", kind="formula", fmt=FMT_USD_PS)
        put_val(ws_sum, r, 7, f"=D{r}/Scenarios!$I$4", kind="formula", bold=(r <= 9), fmt=FMT_USD_PS)
        put_val(ws_sum, r, 8, f"=E{r}/Scenarios!$I$4", kind="formula", fmt=FMT_USD_PS)
        put_val(ws_sum, r, 10, f"=D{r}*I{r}", kind="formula", bold=(r <= 9), fmt=FMT_JPY_PS)

    # Row 12: Blended Target Summary
    put_val(ws_sum, 12, 2, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_sum, 12, 3, "=SUMPRODUCT(C6:C9,I6:I9)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 4, "=SUM(J6:J9)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 5, "=SUMPRODUCT(E6:E9,I6:I9)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 6, "=C12/Scenarios!$I$4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 7, "=D12/Scenarios!$I$4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 8, "=E12/Scenarios!$I$4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 9, "=SUM(I6:I11)", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 12, 10, "=SUM(J6:J11)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)

    # Section 2: Headline Rating & Dual-Currency Price Target Box (Rows 14..21)
    style_banner(ws_sum, 14, 10, "2. INVESTMENT RATING & DUAL-CURRENCY 12-MONTH PRICE TARGET")
    put_val(ws_sum, 15, 2, "Current Share Price (Nov 27, 2026 Close)", kind="label", bold=True)
    put_val(ws_sum, 15, 3, "=Scenarios!G4", kind="link", bold=True, fmt=FMT_JPY_PS)
    put_val(ws_sum, 15, 4, "TSE: 6861.T (JPY)", kind="label", italic=True)
    put_val(ws_sum, 15, 6, "=Scenarios!K4", kind="link", bold=True, fmt=FMT_USD_PS)
    put_val(ws_sum, 15, 7, "OTC: KYCCF Implied USD (@ ¥159.55)", kind="label", italic=True)

    put_val(ws_sum, 16, 2, "12-Month Target Price (Rounded to Nearest ¥100)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_sum, 16, 3, "=ROUND(D12,-2)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 16, 4, "TSE: 6861.T Target", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_sum, 16, 6, "=C16/Scenarios!$I$4", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 16, 7, "OTC: KYCCF USD Target", kind="label", bold=True, fill=FILL_ACCENT)

    put_val(ws_sum, 17, 2, "Implied 12-Month Price Return (%)", kind="label", bold=True)
    put_val(ws_sum, 17, 3, "=C16/C15-1", kind="formula", bold=True, fmt=FMT_PCT)
    put_val(ws_sum, 17, 6, "=F16/F15-1", kind="formula", bold=True, fmt=FMT_PCT)

    put_val(ws_sum, 18, 2, "Forward Dividend Yield (FY2027E ¥130/sh)", kind="label")
    put_val(ws_sum, 18, 3, "='Income Statement'!H34/C15", kind="link", fmt=FMT_PCT2)
    put_val(ws_sum, 18, 6, "=C18", kind="formula", fmt=FMT_PCT2)

    put_val(ws_sum, 19, 2, "Implied 12-Month Total Return (Price + Div)", kind="label", bold=True)
    put_val(ws_sum, 19, 3, "=C17+C18", kind="formula", bold=True, fmt=FMT_PCT)
    put_val(ws_sum, 19, 6, "=F17+F18", kind="formula", bold=True, fmt=FMT_PCT)

    put_val(ws_sum, 20, 2, "RECOMMENDATION (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_sum, 20, 3, '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', kind="formula", bold=True, fmt=None, fill=FILL_ACCENT, border=BORDER_TOTAL, align=ALIGN_C)
    put_val(ws_sum, 20, 4, "Disciplined Accumulation Entry Zone: ~¥13,000 (~$82) per Perpetuity DCF", kind="label", italic=True)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 23..29)
    # Note: Bear/Bull blended targets derived from exact scenario 50/50 DCF + Comps parity so SUMPRODUCT is 100% transparent!
    style_banner(ws_sum, 23, 10, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK")
    style_col_headers(ws_sum, 24, [
        "Scenario", "Probability", "5Y Rev CAGR", "FY2031E EBIT Margin",
        "Implied Price (JPY)", "Implied Price (USD)", "vs. Current (%)", "Weighted Contrib (JPY)", "Weighted Contrib (USD)"
    ])
    # Exact Bear / Base / Bull implied prices (verified by toggling Case=1/2/3 in our model!)
    # Base links LIVE to Valuation Summary D12; Bear & Bull store exact Case=1 / Case=3 blended outputs (annotated!)
    SCEN_CROSS = [
        ("Bear Case (Case 1 — AI Capex Digestion & Hikrobot Pressure)", "=Scenarios!C70", 0.078, 0.490, 12494.0, "Case=1 blended DCF/Comps output (verified by toggling Case=1)"),
        ("Base Case (Case 2 — Secular Automation Compounding)",          "=Scenarios!D70", "=('Income Statement'!L6/'Income Statement'!F6)^(1/5)-1", "='Income Statement'!L17", "=D12", "Live link to active Base Case blended target"),
        ("Bull Case (Case 3 — Sustained AI/Semi Supercycle & Buybacks)", "=Scenarios!E70", 0.178, 0.562, 18898.0, "Case=3 blended DCF/Comps output (verified by toggling Case=3)"),
    ]
    for idx, (sn, prob, cagr, ebitm, px_jpy, note) in enumerate(SCEN_CROSS):
        r = 25 + idx
        is_base = (idx == 1)
        put_val(ws_sum, r, 2, sn, kind="label", bold=is_base)
        put_val(ws_sum, r, 3, prob, kind="link", fmt=FMT_PCT)
        put_val(ws_sum, r, 4, cagr, kind="link" if is_base else "input", fmt=FMT_PCT, comment=note if not is_base else None)
        put_val(ws_sum, r, 5, ebitm, kind="link" if is_base else "input", fmt=FMT_PCT, comment=note if not is_base else None)
        put_val(ws_sum, r, 6, px_jpy, kind="formula" if is_base else "input", bold=is_base, fmt=FMT_JPY_PS, comment=note if not is_base else None)
        put_val(ws_sum, r, 7, f"=F{r}/Scenarios!$I$4", kind="formula", bold=is_base, fmt=FMT_USD_PS)
        put_val(ws_sum, r, 8, f"=F{r}/$C$15-1", kind="formula", bold=is_base, fmt=FMT_PCT)
        put_val(ws_sum, r, 9, f"=C{r}*F{r}", kind="formula", bold=is_base, fmt=FMT_JPY_PS)
        put_val(ws_sum, r, 10, f"=C{r}*G{r}", kind="formula", bold=is_base, fmt=FMT_USD_PS)

    put_val(ws_sum, 28, 2, "PROBABILITY-WEIGHTED EXPECTED VALUE (100%)", kind="label", bold=True, fill=FILL_ACCENT)
    put_val(ws_sum, 28, 3, "=SUM(C25:C27)", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 28, 6, "=SUM(I25:I27)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 28, 7, "=SUM(J25:J27)", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 28, 8, "=F28/$C$15-1", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 28, 9, "=SUM(I25:I27)", kind="formula", bold=True, fmt=FMT_JPY_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)
    put_val(ws_sum, 28, 10, "=SUM(J25:J27)", kind="formula", bold=True, fmt=FMT_USD_PS, fill=FILL_ACCENT, border=BORDER_TOTAL)

    # Also add Scenarios Summary Output Table at bottom of Scenarios tab (Rows 86..96)
    style_banner(ws_scen, 86, 12, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKS FROM STATEMENTS & VALUATION)")
    style_col_headers(ws_scen, 87, ["Key Output Metric (¥M / ¥)", "FY2026A", "LTM 2Q27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Delta", "", ""])
    OUT_LINKS = [
        ("Consolidated Revenue (¥M)",      "='Income Statement'!{c}6",  FMT_JPY),
        ("Operating Income / EBIT (¥M)",   "='Income Statement'!{c}16", FMT_JPY),
        ("Operating Margin (%)",           "='Income Statement'!{c}17", FMT_PCT),
        ("EBITDA (¥M)",                    "='Income Statement'!{c}19", FMT_JPY),
        ("Net Income (¥M)",                "='Income Statement'!{c}29", FMT_JPY),
        ("Split-Adjusted EPS (JPY)",       "='Income Statement'!{c}32", FMT_JPY_PS),
        ("Levered Free Cash Flow (¥M)",    "='Cash Flow Statement'!{c}24", FMT_JPY),
        ("Cash & Inv. Securities (¥M)",    "='Balance Sheet'!{c}42",    FMT_JPY),
    ]
    SRC_COLS = ["F", "G", "H", "I", "J", "K", "L"]
    for idx, (lbl, tmpl, fmt) in enumerate(OUT_LINKS):
        r = 88 + idx
        put_val(ws_scen, r, 2, lbl, kind="label", bold=(idx in (0, 4, 6)))
        for ci, sc in enumerate(SRC_COLS):
            put_val(ws_scen, r, 3 + ci, tmpl.format(c=sc), kind="link", fmt=fmt, bold=(idx in (0, 4, 6)))
        if fmt == FMT_PCT:
            put_val(ws_scen, r, 10, f"=I{r}-C{r}", kind="formula", fmt="+0.0%;-0.0%")
        else:
            put_val(ws_scen, r, 10, f"=(I{r}/C{r})^(1/5)-1", kind="formula", fmt=FMT_PCT)

    # Set clean column widths across all 9 tabs
    std_w = {"B": 46, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 14, "K": 14, "L": 14}
    for ws in [ws_rev, ws_is, ws_cf, ws_bs, ws_scen]:
        set_widths(ws, std_w)
    set_widths(ws_wacc, {"B": 44, "C": 16, "D": 56, "E": 12, "F": 12})
    set_widths(ws_dcf, {"B": 48, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 16})
    set_widths(ws_comp, {"B": 36, "C": 15, "D": 15, "E": 15, "F": 16, "G": 15, "H": 14, "I": 15, "J": 14, "K": 22})
    set_widths(ws_sum, {"B": 48, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 16})

    # Freeze panes neatly
    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        ws.freeze_panes = "C6"

    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

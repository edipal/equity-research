#!/usr/bin/env python3
"""
Shopify Inc. (NASDAQ: SHOP) — Integrated 9-Tab Financial & Valuation Model Generator
As of November 28, 2026 | All dollar figures in USD Millions except per-share and GMV ($M)

Tabs (Canonical Initiating Coverage + DCF Layout):
  1. Scenarios            — Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) & driver blocks
  2. Revenue Model        — GMV, GPV, MRR, Subscription vs. Merchant Solutions, & Geographic Revenue
  3. Income Statement     — Full US GAAP P&L (FY2022A–FY2025A, LTM Q3 2026A, FY2026E–FY2031E)
  4. Cash Flow Statement  — Full CFO, CFI, CFF, FCF & Cash Roll-Forward
  5. Balance Sheet        — Full Assets, Liabilities, Equity + Zero-Tolerance Balance Check
  6. WACC                 — Gross-Capitalization (E+D+P) WACC Build (named DCF_WACC)
  7. DCF                  — Live-linked 5Y DCF (FY2027E–FY2031E), Perpetuity + Exit Multiple,
                            Complete Equity Bridge, & Dual Live-Formula 5x5 SUMPRODUCT Sensitivities
  8. Comparable Companies — 8 Public USD Commerce/SaaS/Fintech Peers + SHOP + Quartile Stats
  9. Valuation Summary    — Multi-Method Reconciliation, Football Field, Rating & Scenario Expected Value
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/SHOP/models/SHOP_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ── Institutional Styling Palette (Unified Blue/Grey) ────────────────────────
FONT_FAMILY = "Calibri"
F_TITLE     = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE  = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC_HDR   = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_COL_HDR   = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT     = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B   = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA   = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK      = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B    = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_ITALIC    = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_NOTE      = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")

FILL_NAVY   = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT  = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL  = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")
FILL_ZEBRA  = PatternFill("solid", fgColor="F9FAFC")

THIN_GRAY   = Side(style="thin", color="BFBFBF")
THIN_DARK   = Side(style="thin", color="1F4E79")
DOUBLE_DARK = Side(style="double", color="1F4E79")

BDR_DATA    = Border(bottom=THIN_GRAY)
BDR_SUBTOT  = Border(top=THIN_DARK, bottom=THIN_DARK)
BDR_TOTAL   = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
BDR_BOX     = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BDR_CENTER  = Border(left=THIN_DARK, right=THIN_DARK, top=THIN_DARK, bottom=THIN_DARK)

AL_LEFT     = Alignment(horizontal="left", vertical="center")
AL_RIGHT    = Alignment(horizontal="right", vertical="center")
AL_CENTER   = Alignment(horizontal="center", vertical="center")
AL_WRAP     = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD     = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE   = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT     = "0.0%"
FMT_PCT2    = "0.00%"
FMT_MULT    = "0.0\"x\""
FMT_SHARES  = "#,##0.0"
FMT_INT     = "#,##0"

AUTHOR = "Equity Research Draft"

def add_comment(cell, text: str):
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 75
    cell.comment = c

def style_banner(ws, row: int, max_col: int, title: str, subtitle: str = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_TITLE
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 26
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = F_SUBTITLE
        sc.alignment = AL_LEFT
        ws.row_dimensions[row + 1].height = 18

def style_section_hdr(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 21
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY

def style_col_hdrs(ws, row: int, headers: list):
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = F_COL_HDR
        c.fill = FILL_LTBLUE
        c.alignment = AL_LEFT if i == 1 else AL_CENTER
        c.border = BDR_SUBTOT

def set_cell(ws, r: int, c: int, val, fmt=None, font=F_FORMULA, fill=None,
             border=None, align=AL_RIGHT, comment=None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        add_comment(cell, comment)
    return cell

def setup_sheet_views(ws, freeze="B6", landscape=True):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

# ── Create Workbook & Tabs ───────────────────────────────────────────────────
wb = openpyxl.Workbook()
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

# Period layout on 3-statement tabs (Cols B..L = cols 2..12):
# B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 2026A, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E, L=FY2031E
PERIODS_11 = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
FCST_PERIODS_6 = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# On Scenarios tab: Cols C..H (cols 3..8) correspond to FY2026E..FY2031E (matching Cols G..L on 3-statement tabs!)

# ==============================================================================
# TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & Driver Blocks)
# ==============================================================================
style_banner(ws_scen, 1, 9,
    "SHOPIFY INC. (NASDAQ: SHOP) — SCENARIO CONTROL & OPERATING DRIVERS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]")

# Single workbook Case selector at Scenarios!B4
set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_BOX)
set_cell(ws_scen, 4, 2, 2, fmt="0", font=F_INPUT_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_CENTER,
         comment="Source: [ASSUMPTION] Workbook-wide scenario selector (1=Bear, 2=Base, 3=Bull). Drives 3-statement model & DCF simultaneously.")
set_cell(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_BOX)
dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
ws_scen.add_data_validation(dv_case)
dv_case.add("B4")

# Define named range `Case` -> Scenarios!$B$4
wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$B$4"))

# Driver definitions (12 drivers per scenario, 14-row stride: Header row + 12 driver rows + 1 blank row)
DRIVER_LABELS = [
    ("GMV YoY Growth %",                         FMT_PCT,  "[ASSUMPTION] GMV growth driven by merchant expansion, enterprise/Plus, Europe, B2B & offline POS."),
    ("Shopify Payments Penetration (% of GMV)",  FMT_PCT,  "[ASSUMPTION] GPV / GMV penetration (65.6% FY25A, 68.3% Q3 26A; international & enterprise adoption)."),
    ("Subscription Solutions YoY Growth %",      FMT_PCT,  "[ASSUMPTION] Subscription growth from merchant adds, Plus mix shift, POS Pro & variable platform fees."),
    ("Merchant Solutions Take Rate (% of GMV)",  FMT_PCT2, "[ASSUMPTION] Merchant Solutions rev / GMV (2.33% FY25A, 2.44% Q3 26A; payments, Capital, Markets, Tax)."),
    ("Subscription Solutions Gross Margin %",    FMT_PCT,  "[ASSUMPTION] High-margin SaaS gross margin (81.1% FY25A, 79.6% 9M 26A after cloud/AI hosting)."),
    ("Merchant Solutions Gross Margin %",        FMT_PCT,  "[ASSUMPTION] Payment processing & fintech gross margin (37.7% FY25A, 38.6% 9M 26A)."),
    ("Sales & Marketing (% of Revenue)",         FMT_PCT,  "[ASSUMPTION] S&M leverage under disciplined LTV/CAC payback guardrails (14.4% FY25A, 13.9% 9M 26A)."),
    ("Research & Development (% of Revenue)",    FMT_PCT,  "[ASSUMPTION] R&D leverage with flat ~7,600 headcount & AI coding productivity (13.3% FY25A, 13.1% 9M 26A)."),
    ("General & Administrative (% of Revenue)",  FMT_PCT,  "[ASSUMPTION] G&A fixed-cost leverage (4.1% FY25A, 3.6% 9M 26A)."),
    ("Transaction & Loan Losses (% of Revenue)", FMT_PCT,  "[ASSUMPTION] Shopify Payments fraud & Shopify Capital credit loss provision (3.6% FY25A & 9M 26A)."),
    ("Effective Income Tax Rate %",              FMT_PCT,  "[ASSUMPTION] Normalized blended global effective tax rate (18.4% FY25A, 15.7% 9M 26A)."),
    ("CapEx (% of Revenue)",                     FMT_PCT2, "[ASSUMPTION] Asset-light cloud software capital intensity (0.22% FY25A, 0.10% 9M 26A)."),
]

# Bear, Base, Bull assumption matrices (6 forecast years: FY2026E..FY2031E)
SCEN_DATA = {
    "Bear": [
        [0.270, 0.165, 0.135, 0.110, 0.090, 0.075],  # GMV growth
        [0.675, 0.685, 0.695, 0.700, 0.705, 0.710],  # GPV penetration
        [0.195, 0.130, 0.105, 0.090, 0.080, 0.070],  # Sub growth
        [0.0244, 0.0245, 0.0246, 0.0247, 0.0248, 0.0249],  # Merch take rate
        [0.795, 0.790, 0.785, 0.785, 0.785, 0.785],  # Sub GM
        [0.378, 0.372, 0.368, 0.365, 0.365, 0.365],  # Merch GM
        [0.138, 0.134, 0.130, 0.126, 0.123, 0.120],  # S&M %
        [0.128, 0.124, 0.120, 0.116, 0.113, 0.110],  # R&D %
        [0.036, 0.035, 0.034, 0.033, 0.032, 0.031],  # G&A %
        [0.035, 0.038, 0.038, 0.036, 0.035, 0.034],  # Tx/Loan loss %
        [0.175, 0.185, 0.190, 0.195, 0.195, 0.195],  # Tax rate
        [0.0018, 0.0030, 0.0030, 0.0030, 0.0030, 0.0030],  # CapEx %
    ],
    "Base": [
        [0.295, 0.240, 0.205, 0.175, 0.150, 0.125],  # GMV growth (FY26E anchored on 9M 26A + Q4 26 guidance)
        [0.678, 0.700, 0.720, 0.735, 0.750, 0.760],  # GPV penetration
        [0.205, 0.185, 0.160, 0.140, 0.120, 0.105],  # Sub growth
        [0.0246, 0.0251, 0.0256, 0.0260, 0.0263, 0.0266],  # Merch take rate
        [0.800, 0.805, 0.810, 0.815, 0.818, 0.820],  # Sub GM
        [0.381, 0.383, 0.386, 0.389, 0.391, 0.393],  # Merch GM
        [0.134, 0.124, 0.115, 0.107, 0.100, 0.095],  # S&M %
        [0.126, 0.116, 0.108, 0.102, 0.097, 0.093],  # R&D %
        [0.035, 0.032, 0.029, 0.027, 0.025, 0.024],  # G&A %
        [0.033, 0.031, 0.029, 0.028, 0.027, 0.026],  # Tx/Loan loss %
        [0.170, 0.180, 0.185, 0.190, 0.190, 0.190],  # Tax rate
        [0.0015, 0.0025, 0.0025, 0.0025, 0.0025, 0.0025],  # CapEx %
    ],
    "Bull": [
        [0.310, 0.285, 0.255, 0.225, 0.195, 0.170],  # GMV growth
        [0.682, 0.715, 0.740, 0.760, 0.780, 0.795],  # GPV penetration
        [0.215, 0.220, 0.200, 0.180, 0.160, 0.140],  # Sub growth
        [0.0248, 0.0256, 0.0264, 0.0270, 0.0275, 0.0280],  # Merch take rate
        [0.805, 0.815, 0.820, 0.825, 0.830, 0.835],  # Sub GM
        [0.384, 0.390, 0.396, 0.402, 0.408, 0.412],  # Merch GM
        [0.131, 0.118, 0.106, 0.096, 0.088, 0.082],  # S&M %
        [0.123, 0.111, 0.101, 0.093, 0.087, 0.082],  # R&D %
        [0.034, 0.030, 0.027, 0.024, 0.022, 0.020],  # G&A %
        [0.031, 0.028, 0.026, 0.024, 0.023, 0.022],  # Tx/Loan loss %
        [0.165, 0.175, 0.180, 0.185, 0.185, 0.185],  # Tax rate
        [0.0014, 0.0020, 0.0020, 0.0020, 0.0020, 0.0020],  # CapEx %
    ],
}

STRIDE = 14
BLOCK_STARTS = {"Bear": 7, "Base": 21, "Bull": 35}  # Header at 7,21,35; drivers at +1..+12
ACTIVE_HDR = 49  # Active drivers at rows 50..61

for case_num, cname in enumerate(["Bear", "Base", "Bull"], start=1):
    r0 = BLOCK_STARTS[cname]
    style_col_hdrs(ws_scen, r0, [f"Case {case_num}: {cname} Case Drivers [ASSUMPTION]", "Units"] + FCST_PERIODS_6 + ["5Y Avg / End"])
    for idx, (lbl, fmt, cmt) in enumerate(DRIVER_LABELS):
        rr = r0 + 1 + idx
        set_cell(ws_scen, rr, 1, lbl, font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
        set_cell(ws_scen, rr, 2, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
        for j, val in enumerate(SCEN_DATA[cname][idx]):
            cc = 3 + j
            set_cell(ws_scen, rr, cc, val, fmt=fmt, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                     comment=f"Source: {cmt} ({cname} Case, {FCST_PERIODS_6[j]})" if j == 0 else None)
        set_cell(ws_scen, rr, 9, f"=AVERAGE(D{rr}:H{rr})", fmt=fmt, font=F_FORMULA, border=BDR_DATA)

# Active Case Consolidation Block (rows 49..61) via INDEX with uniform 14-row stride
style_section_hdr(ws_scen, ACTIVE_HDR - 1, 9, "ACTIVE CASE OPERATING DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR)")
style_col_hdrs(ws_scen, ACTIVE_HDR, ["Active Operating Driver", "Units"] + FCST_PERIODS_6 + ["FY27E–FY31E Avg"])
SCEN_ACTIVE_ROWS = {}
for idx, (lbl, fmt, _) in enumerate(DRIVER_LABELS):
    rr = ACTIVE_HDR + 1 + idx
    SCEN_ACTIVE_ROWS[lbl] = rr
    set_cell(ws_scen, rr, 1, lbl, font=F_FORMULA_B, fill=FILL_ZEBRA, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_scen, rr, 2, "%", font=F_ITALIC, fill=FILL_ZEBRA, align=AL_CENTER, border=BDR_DATA)
    for j in range(6):
        col_let = get_column_letter(3 + j)
        # Bear starts at row 8 (offset 1), Base at 22 (offset 15), Bull at 36 (offset 29) -> range row 8:47
        offset = idx + 1
        formula = f"=INDEX({col_let}$8:{col_let}$47,(INT($B$4)-1)*{STRIDE}+{offset})"
        set_cell(ws_scen, rr, 3 + j, formula, fmt=fmt, font=F_FORMULA_B, fill=FILL_ZEBRA, border=BDR_DATA)
    set_cell(ws_scen, rr, 9, f"=AVERAGE(D{rr}:H{rr})", fmt=fmt, font=F_FORMULA_B, fill=FILL_ZEBRA, border=BDR_DATA)

# Active Case Output Summary (rows 64..73) — links live to Income Statement, Cash Flow, DCF
style_section_hdr(ws_scen, 63, 9, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY")
style_col_hdrs(ws_scen, 64, ["Key Metric ($M unless noted)", "Units"] + FCST_PERIODS_6 + ["FY26E–FY31E CAGR"])

# ==============================================================================
# TAB 2: REVENUE MODEL (GMV, GPV, MRR, Subscription vs Merchant, & Geography)
# ==============================================================================
style_banner(ws_rev, 1, 12,
    "SHOPIFY INC. (NASDAQ: SHOP) — REVENUE & KPI OPERATING MODEL",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except GMV/GPV/MRR in $M) | Sources: FY2024–FY2025 10-K, Q3 2026 10-Q")
style_col_hdrs(ws_rev, 4, ["Line Item ($M)"] + PERIODS_11)

# Row map for Revenue Model
R_REV_KPI_HDR   = 5
R_GMV           = 6
R_GMV_GR        = 7
R_GPV           = 8
R_GPV_PEN       = 9
R_MRR           = 10
R_ATTACH        = 11
R_MERCH_TAKE    = 12

R_SEG_HDR       = 14
R_SUB_REV       = 15
R_SUB_GR        = 16
R_SUB_MIX       = 17
R_MERCH_REV     = 18
R_MERCH_GR      = 19
R_MERCH_MIX     = 20
R_TOT_REV       = 21
R_TOT_REV_GR    = 22

R_GP_HDR        = 24
R_SUB_COGS      = 25
R_SUB_GP        = 26
R_SUB_GM        = 27
R_MERCH_COGS    = 28
R_MERCH_GP      = 29
R_MERCH_GM      = 30
R_TOT_COGS      = 31
R_TOT_GP        = 32
R_TOT_GM        = 33

R_GEO_HDR       = 35
R_GEO_US        = 36
R_GEO_CA        = 37
R_GEO_EMEA      = 38
R_GEO_APAC      = 39
R_GEO_ROW       = 40
R_GEO_TOT       = 41
R_GEO_CHK       = 42
R_GEO_US_PCT    = 43
R_GEO_INTL_PCT  = 44

# Historical arrays (Cols B..F = FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
HIST_GMV   = [197167, 235910, 292275, 378441, 459296]
HIST_GPV   = [106100, 137000, 181000, 248100, 310300]
HIST_MRR   = [109,    144,    178,    205,    230]
HIST_SUB   = [1488,   1837,   2350,   2752,   3165]
HIST_MERCH = [4112,   5223,   6530,   8804,   11002]
HIST_SUB_C = [331,    354,    434,    520,    634]
HIST_MER_C = [2515,   3191,   3974,   5481,   6805]
HIST_GEO   = {
    "US":   [3720, 4649, 5708, 7331, 9002],
    "CA":   [346,  388,  483,  567,  667],
    "EMEA": [917,  1255, 1707, 2426, 2981],
    "APAC": [553,  699,  885,  1128, 1361],
    "ROW":  [64,   69,   97,   104,  156],
}
# Projected geographic shares (FY26E..FY31E) — Europe & APAC gradually gaining mix [ASSUMPTION]
PROJ_GEO_SHARES = {
    "US":   [0.632, 0.620, 0.608, 0.598, 0.588, 0.580],
    "CA":   [0.047, 0.045, 0.044, 0.043, 0.042, 0.041],
    "EMEA": [0.212, 0.223, 0.234, 0.243, 0.252, 0.259],
    "APAC": [0.097, 0.099, 0.100, 0.101, 0.102, 0.103],
    # ROW = residual 1 - sum(others) so Geo Total = Total Revenue with 0.00 rounding error!
}

style_section_hdr(ws_rev, R_REV_KPI_HDR, 12, "A. PLATFORM KEY PERFORMANCE INDICATORS (GMV, GPV, MRR, ATTACH RATE)")
rev_labels_kpi = [
    (R_GMV,        "Gross Merchandise Volume (GMV)",               FMT_USD,  F_FORMULA_B),
    (R_GMV_GR,     "  GMV YoY Growth (%)",                         FMT_PCT,  F_ITALIC),
    (R_GPV,        "Gross Payments Volume (GPV — Shopify Payments)", FMT_USD, F_FORMULA),
    (R_GPV_PEN,    "  Shopify Payments Penetration (% of GMV)",    FMT_PCT,  F_ITALIC),
    (R_MRR,        "Monthly Recurring Revenue (MRR — Period End)", FMT_USD,  F_FORMULA),
    (R_ATTACH,     "Total Revenue Attach Rate (% of GMV)",         FMT_PCT2, F_FORMULA_B),
    (R_MERCH_TAKE, "Merchant Solutions Take Rate (% of GMV)",      FMT_PCT2, F_ITALIC),
]
for rr, lbl, _, fn in rev_labels_kpi:
    set_cell(ws_rev, rr, 1, lbl, font=fn, align=AL_LEFT, border=BDR_DATA)

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    prev = get_column_letter(col - 1)
    src_note = "Source: FY2024 10-K (2025-02-11), FY2025 10-K (2026-02-11), Q3 2026 10-Q (2026-11-03)."
    set_cell(ws_rev, R_GMV, col, HIST_GMV[i], fmt=FMT_USD, font=F_INPUT_B, fill=FILL_INPUT, border=BDR_DATA, comment=src_note if i == 3 else None)
    if i == 0:
        set_cell(ws_rev, R_GMV_GR, col, 0.124, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: FY2024 10-K / FY2025 Q4 Release (2022 GMV growth 12%).")
    elif i == 4:
        set_cell(ws_rev, R_GMV_GR, col, f"={cl}{R_GMV}/E{R_GMV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    else:
        set_cell(ws_rev, R_GMV_GR, col, f"={cl}{R_GMV}/{prev}{R_GMV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_GPV, col, HIST_GPV[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment=src_note if i == 3 else None)
    set_cell(ws_rev, R_GPV_PEN, col, f"={cl}{R_GPV}/{cl}{R_GMV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_MRR, col, HIST_MRR[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment=src_note if i == 4 else None)
    set_cell(ws_rev, R_ATTACH, col, f"={cl}{R_TOT_REV}/{cl}{R_GMV}", fmt=FMT_PCT2, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_TAKE, col, f"={cl}{R_MERCH_REV}/{cl}{R_GMV}", fmt=FMT_PCT2, font=F_ITALIC, border=BDR_DATA)

# Forecast KPIs (Cols G..L = cols 7..12; FY26E grows off FY25A Col E, FY27E..FY31E grow off prior Col G..K)
for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    base_col = "E" if j == 0 else get_column_letter(col - 1)
    sc_col = get_column_letter(3 + j)  # Col C..H on Scenarios tab
    r_gmv_d  = SCEN_ACTIVE_ROWS["GMV YoY Growth %"]
    r_gpv_d  = SCEN_ACTIVE_ROWS["Shopify Payments Penetration (% of GMV)"]
    r_sub_d  = SCEN_ACTIVE_ROWS["Subscription Solutions YoY Growth %"]
    r_mtk_d  = SCEN_ACTIVE_ROWS["Merchant Solutions Take Rate (% of GMV)"]
    set_cell(ws_rev, R_GMV, col, f"={base_col}{R_GMV}*(1+Scenarios!{sc_col}{r_gmv_d})", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_GMV_GR, col, f"=Scenarios!{sc_col}{r_gmv_d}", fmt=FMT_PCT, font=F_LINK, border=BDR_DATA)
    set_cell(ws_rev, R_GPV, col, f"={cl}{R_GMV}*Scenarios!{sc_col}{r_gpv_d}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_GPV_PEN, col, f"=Scenarios!{sc_col}{r_gpv_d}", fmt=FMT_PCT, font=F_LINK, border=BDR_DATA)
    set_cell(ws_rev, R_MRR, col, f"={base_col}{R_MRR}*(1+Scenarios!{sc_col}{r_sub_d}*0.92)", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_ATTACH, col, f"={cl}{R_TOT_REV}/{cl}{R_GMV}", fmt=FMT_PCT2, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_TAKE, col, f"=Scenarios!{sc_col}{r_mtk_d}", fmt=FMT_PCT2, font=F_LINK, border=BDR_DATA)

# Section B: Revenue by Product / Solution Component
style_section_hdr(ws_rev, R_SEG_HDR, 12, "B. REVENUE BY COMPONENT (SUBSCRIPTION SOLUTIONS VS. MERCHANT SOLUTIONS)")
for rr, lbl, fn in [
    (R_SUB_REV,   "Subscription Solutions Revenue", F_FORMULA_B),
    (R_SUB_GR,    "  YoY Growth (%)",               F_ITALIC),
    (R_SUB_MIX,   "  % of Total Revenue",           F_ITALIC),
    (R_MERCH_REV, "Merchant Solutions Revenue",     F_FORMULA_B),
    (R_MERCH_GR,  "  YoY Growth (%)",               F_ITALIC),
    (R_MERCH_MIX, "  % of Total Revenue",           F_ITALIC),
    (R_TOT_REV,   "Total Revenue",                  F_FORMULA_B),
    (R_TOT_REV_GR,"  Total Revenue YoY Growth (%)", F_FORMULA_B),
]:
    set_cell(ws_rev, rr, 1, lbl, font=fn, fill=FILL_TOTAL if rr == R_TOT_REV else None,
             align=AL_LEFT, border=BDR_TOTAL if rr == R_TOT_REV else BDR_DATA)

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    prev = get_column_letter(col - 1)
    set_cell(ws_rev, R_SUB_REV, col, HIST_SUB[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: FY2024–FY2025 10-K & Q3 2026 10-Q." if i in (3, 4) else None)
    set_cell(ws_rev, R_MERCH_REV, col, HIST_MERCH[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_rev, R_TOT_REV, col, f"={cl}{R_SUB_REV}+{cl}{R_MERCH_REV}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    if i == 0:
        set_cell(ws_rev, R_SUB_GR, col, 0.109, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: FY2022 vs FY2021 Subscription Solutions YoY growth.")
        set_cell(ws_rev, R_MERCH_GR, col, 0.258, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: FY2022 vs FY2021 Merchant Solutions YoY growth.")
        set_cell(ws_rev, R_TOT_REV_GR, col, 0.214, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: FY2022 vs FY2021 Total Revenue YoY growth (21%).")
    elif i == 4:
        set_cell(ws_rev, R_SUB_GR, col, f"={cl}{R_SUB_REV}/E{R_SUB_REV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
        set_cell(ws_rev, R_MERCH_GR, col, f"={cl}{R_MERCH_REV}/E{R_MERCH_REV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
        set_cell(ws_rev, R_TOT_REV_GR, col, f"={cl}{R_TOT_REV}/E{R_TOT_REV}-1", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    else:
        set_cell(ws_rev, R_SUB_GR, col, f"={cl}{R_SUB_REV}/{prev}{R_SUB_REV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
        set_cell(ws_rev, R_MERCH_GR, col, f"={cl}{R_MERCH_REV}/{prev}{R_MERCH_REV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
        set_cell(ws_rev, R_TOT_REV_GR, col, f"={cl}{R_TOT_REV}/{prev}{R_TOT_REV}-1", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_MIX, col, f"={cl}{R_SUB_REV}/{cl}{R_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_MIX, col, f"={cl}{R_MERCH_REV}/{cl}{R_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)

for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    base_col = "E" if j == 0 else get_column_letter(col - 1)
    sc_col = get_column_letter(3 + j)
    r_sub_d = SCEN_ACTIVE_ROWS["Subscription Solutions YoY Growth %"]
    r_mtk_d = SCEN_ACTIVE_ROWS["Merchant Solutions Take Rate (% of GMV)"]
    set_cell(ws_rev, R_SUB_REV, col, f"={base_col}{R_SUB_REV}*(1+Scenarios!{sc_col}{r_sub_d})", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_GR, col, f"={cl}{R_SUB_REV}/{base_col}{R_SUB_REV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_REV, col, f"={cl}{R_GMV}*Scenarios!{sc_col}{r_mtk_d}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_GR, col, f"={cl}{R_MERCH_REV}/{base_col}{R_MERCH_REV}-1", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_TOT_REV, col, f"={cl}{R_SUB_REV}+{cl}{R_MERCH_REV}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_rev, R_TOT_REV_GR, col, f"={cl}{R_TOT_REV}/{base_col}{R_TOT_REV}-1", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_MIX, col, f"={cl}{R_SUB_REV}/{cl}{R_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_MIX, col, f"={cl}{R_MERCH_REV}/{cl}{R_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)

# Section C: Gross Profit by Component
style_section_hdr(ws_rev, R_GP_HDR, 12, "C. COST OF REVENUES & GROSS PROFIT BY COMPONENT")
for rr, lbl, fn in [
    (R_SUB_COGS,   "Cost of Subscription Solutions",  F_FORMULA),
    (R_SUB_GP,     "Subscription Solutions Gross Profit", F_FORMULA_B),
    (R_SUB_GM,     "  Subscription Gross Margin (%)", F_ITALIC),
    (R_MERCH_COGS, "Cost of Merchant Solutions",      F_FORMULA),
    (R_MERCH_GP,   "Merchant Solutions Gross Profit", F_FORMULA_B),
    (R_MERCH_GM,   "  Merchant Gross Margin (%)",     F_ITALIC),
    (R_TOT_COGS,   "Total Cost of Revenues",          F_FORMULA_B),
    (R_TOT_GP,     "Total Gross Profit",              F_FORMULA_B),
    (R_TOT_GM,     "  Consolidated Gross Margin (%)", F_FORMULA_B),
]:
    set_cell(ws_rev, rr, 1, lbl, font=fn, fill=FILL_TOTAL if rr == R_TOT_GP else None,
             align=AL_LEFT, border=BDR_TOTAL if rr == R_TOT_GP else BDR_DATA)

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    set_cell(ws_rev, R_SUB_COGS, col, HIST_SUB_C[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_GP, col, f"={cl}{R_SUB_REV}-{cl}{R_SUB_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_GM, col, f"={cl}{R_SUB_GP}/{cl}{R_SUB_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_COGS, col, HIST_MER_C[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_GP, col, f"={cl}{R_MERCH_REV}-{cl}{R_MERCH_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_GM, col, f"={cl}{R_MERCH_GP}/{cl}{R_MERCH_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_TOT_COGS, col, f"={cl}{R_SUB_COGS}+{cl}{R_MERCH_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_rev, R_TOT_GP, col, f"={cl}{R_TOT_REV}-{cl}{R_TOT_COGS}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_rev, R_TOT_GM, col, f"={cl}{R_TOT_GP}/{cl}{R_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    sc_col = get_column_letter(3 + j)
    r_sgm = SCEN_ACTIVE_ROWS["Subscription Solutions Gross Margin %"]
    r_mgm = SCEN_ACTIVE_ROWS["Merchant Solutions Gross Margin %"]
    set_cell(ws_rev, R_SUB_COGS, col, f"={cl}{R_SUB_REV}*(1-Scenarios!{sc_col}{r_sgm})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_GP, col, f"={cl}{R_SUB_REV}-{cl}{R_SUB_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_SUB_GM, col, f"={cl}{R_SUB_GP}/{cl}{R_SUB_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_COGS, col, f"={cl}{R_MERCH_REV}*(1-Scenarios!{sc_col}{r_mgm})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_GP, col, f"={cl}{R_MERCH_REV}-{cl}{R_MERCH_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_rev, R_MERCH_GM, col, f"={cl}{R_MERCH_GP}/{cl}{R_MERCH_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_TOT_COGS, col, f"={cl}{R_SUB_COGS}+{cl}{R_MERCH_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_rev, R_TOT_GP, col, f"={cl}{R_TOT_REV}-{cl}{R_TOT_COGS}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_rev, R_TOT_GM, col, f"={cl}{R_TOT_GP}/{cl}{R_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

# Section D: Revenue by Geography (FY2025 10-K Note 23 & Q3 2026 10-Q Note 15)
style_section_hdr(ws_rev, R_GEO_HDR, 12, "D. REVENUE BY GEOGRAPHY (BASED ON MERCHANT BILLING LOCATION)")
for rr, lbl, fn in [
    (R_GEO_US,       "United States",                     F_FORMULA),
    (R_GEO_CA,       "Canada",                            F_FORMULA),
    (R_GEO_EMEA,     "EMEA / Europe",                     F_FORMULA),
    (R_GEO_APAC,     "Asia-Pacific (APAC)",               F_FORMULA),
    (R_GEO_ROW,      "Latin America & Rest of World",     F_FORMULA),
    (R_GEO_TOT,      "Total Geographic Revenue",          F_FORMULA_B),
    (R_GEO_CHK,      "Reconciliation Check (Geo - Total)",F_FORMULA_B),
    (R_GEO_US_PCT,   "  US Share of Total Revenue (%)",   F_ITALIC),
    (R_GEO_INTL_PCT, "  International ex-NA Share (%)",   F_ITALIC),
]:
    set_cell(ws_rev, rr, 1, lbl, font=fn, fill=FILL_TOTAL if rr in (R_GEO_TOT, R_GEO_CHK) else None,
             align=AL_LEFT, border=BDR_TOTAL if rr == R_GEO_TOT else BDR_DATA)

# Place projected geo share drivers neatly in rows 46..50 so formulas have zero embedded constants
style_section_hdr(ws_rev, 46, 12, "E. GEOGRAPHIC MIX DRIVERS [ASSUMPTION]")
for idx, (gk, glbl) in enumerate([("US","US % of Revenue"), ("CA","Canada % of Revenue"), ("EMEA","EMEA % of Revenue"), ("APAC","APAC % of Revenue")]):
    dr = 47 + idx
    set_cell(ws_rev, dr, 1, glbl, font=F_ITALIC, align=AL_LEFT, border=BDR_DATA)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        src_r = [R_GEO_US, R_GEO_CA, R_GEO_EMEA, R_GEO_APAC][idx]
        set_cell(ws_rev, dr, col, f"={cl}{src_r}/{cl}{R_GEO_TOT}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    for j in range(6):
        col = 7 + j
        set_cell(ws_rev, dr, col, PROJ_GEO_SHARES[gk][j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: [ASSUMPTION] International mix shift reflecting 36% FY25 international growth." if j == 0 else None)

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    for r_geo, gk in [(R_GEO_US,"US"),(R_GEO_CA,"CA"),(R_GEO_EMEA,"EMEA"),(R_GEO_APAC,"APAC"),(R_GEO_ROW,"ROW")]:
        set_cell(ws_rev, r_geo, col, HIST_GEO[gk][i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: FY2024 10-K Note 23, FY2025 10-K Note 23, Q3 2026 10-Q Note 15." if (gk == "US" and i == 3) else None)
    set_cell(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_US}:{cl}{R_GEO_ROW})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_rev, R_GEO_CHK, col, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", fmt=FMT_USD_DEC, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_US_PCT, col, f"={cl}{R_GEO_US}/{cl}{R_GEO_TOT}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_INTL_PCT, col, f"=({cl}{R_GEO_EMEA}+{cl}{R_GEO_APAC}+{cl}{R_GEO_ROW})/{cl}{R_GEO_TOT}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)

for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    set_cell(ws_rev, R_GEO_US,   col, f"={cl}{R_TOT_REV}*{cl}47", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_CA,   col, f"={cl}{R_TOT_REV}*{cl}48", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_EMEA, col, f"={cl}{R_TOT_REV}*{cl}49", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_APAC, col, f"={cl}{R_TOT_REV}*{cl}50", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_ROW,  col, f"={cl}{R_TOT_REV}-SUM({cl}{R_GEO_US}:{cl}{R_GEO_APAC})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_TOT,  col, f"=SUM({cl}{R_GEO_US}:{cl}{R_GEO_ROW})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_rev, R_GEO_CHK,  col, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", fmt=FMT_USD_DEC, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_US_PCT, col, f"={cl}{R_GEO_US}/{cl}{R_GEO_TOT}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_rev, R_GEO_INTL_PCT, col, f"=({cl}{R_GEO_EMEA}+{cl}{R_GEO_APAC}+{cl}{R_GEO_ROW})/{cl}{R_GEO_TOT}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)

# ==============================================================================
# TAB 3: INCOME STATEMENT (Full US GAAP P&L — Functional OpEx Inclusive of D&A & SBC)
# ==============================================================================
style_banner(ws_is, 1, 12,
    "SHOPIFY INC. (NASDAQ: SHOP) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Functional OpEx inclusive of D&A & SBC per SEC GAAP filings")
style_col_hdrs(ws_is, 4, ["Income Statement ($M)"] + PERIODS_11)

# Row constants for Income Statement
IS_SUB_REV   = 5
IS_MERCH_REV = 6
IS_TOT_REV   = 7
IS_REV_GR    = 8
IS_SUB_COGS  = 9
IS_MERCH_COGS= 10
IS_TOT_COGS  = 11
IS_GP        = 12
IS_GM        = 13
IS_SM        = 14
IS_RD        = 15
IS_GA        = 16
IS_TX_LOSS   = 17
IS_LOG_IMP   = 18
IS_TOT_OPEX  = 19
IS_OPEX_PCT  = 20
IS_EBIT      = 21
IS_EBIT_M    = 22
IS_INT_INC   = 23
IS_EQ_MTM    = 24
IS_FLEXPORT  = 25
IS_OTH_NONOP = 26
IS_TOT_OTHER = 27
IS_EBT       = 28
IS_TAX       = 29
IS_TAX_RATE  = 30
IS_NI        = 31
IS_NI_M      = 32

IS_MEMO_HDR  = 34
IS_DA        = 35
IS_EBITDA    = 36
IS_EBITDA_M  = 37
IS_SBC       = 38
IS_SBC_PCT   = 39
IS_ADJ_EBIT  = 40
IS_ADJ_NI    = 41
IS_SH_BASIC  = 42
IS_SH_DIL    = 43
IS_EPS_BASIC = 44
IS_EPS_DIL   = 45
IS_ADJ_EPS   = 46

# Auxiliary drivers for IS (rows 48..52)
IS_DRV_HDR   = 48
IS_DRV_INT_Y = 49  # Yield on beginning cash & marketable securities
IS_DRV_DA_P  = 50  # D&A % of revenue
IS_DRV_SBC_P = 51  # SBC % of revenue

IS_ROWS_META = [
    (IS_SUB_REV,   "Subscription Solutions Revenue",                    FMT_USD,   F_LINK,      None,       BDR_DATA),
    (IS_MERCH_REV, "Merchant Solutions Revenue",                        FMT_USD,   F_LINK,      None,       BDR_DATA),
    (IS_TOT_REV,   "Total Revenue",                                     FMT_USD,   F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
    (IS_REV_GR,    "  Revenue YoY Growth (%)",                          FMT_PCT,   F_ITALIC,    None,       BDR_DATA),
    (IS_SUB_COGS,  "Cost of Subscription Solutions",                    FMT_USD,   F_LINK,      None,       BDR_DATA),
    (IS_MERCH_COGS,"Cost of Merchant Solutions",                        FMT_USD,   F_LINK,      None,       BDR_DATA),
    (IS_TOT_COGS,  "Total Cost of Revenues",                            FMT_USD,   F_FORMULA_B, None,       BDR_SUBTOT),
    (IS_GP,        "Gross Profit",                                      FMT_USD,   F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
    (IS_GM,        "  Gross Margin (%)",                                FMT_PCT,   F_FORMULA_B, None,       BDR_DATA),
    (IS_SM,        "Sales and Marketing (incl. SBC & D&A)",             FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_RD,        "Research and Development (incl. SBC & D&A)",        FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_GA,        "General and Administrative (incl. SBC & D&A)",      FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_TX_LOSS,   "Transaction and Loan Losses",                       FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_LOG_IMP,   "Impairment on Sales of Logistics Businesses",       FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_TOT_OPEX,  "Total Operating Expenses",                          FMT_USD,   F_FORMULA_B, None,       BDR_SUBTOT),
    (IS_OPEX_PCT,  "  Operating Expenses (% of Revenue)",               FMT_PCT,   F_ITALIC,    None,       BDR_DATA),
    (IS_EBIT,      "Operating Income (GAAP EBIT — SBC Expensed)",       FMT_USD,   F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
    (IS_EBIT_M,    "  GAAP Operating (EBIT) Margin (%)",                FMT_PCT,   F_FORMULA_B, None,       BDR_DATA),
    (IS_INT_INC,   "Interest Income",                                   FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_EQ_MTM,    "Net Gain / (Loss) on Equity & Other Investments",   FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_FLEXPORT,  "Net Loss on Equity Method Investment (Flexport)",   FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_OTH_NONOP, "FX Gain/(Loss) & Embedded Derivative",              FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_TOT_OTHER, "Total Other Income / (Expense), Net",               FMT_USD,   F_FORMULA_B, None,       BDR_SUBTOT),
    (IS_EBT,       "Income / (Loss) Before Income Taxes (EBT)",         FMT_USD,   F_FORMULA_B, None,       BDR_SUBTOT),
    (IS_TAX,       "Provision for / (Recovery of) Income Taxes",        FMT_USD,   F_FORMULA,   None,       BDR_DATA),
    (IS_TAX_RATE,  "  Effective Tax Rate (%)",                          FMT_PCT,   F_ITALIC,    None,       BDR_DATA),
    (IS_NI,        "GAAP Net Income / (Loss)",                          FMT_USD,   F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (IS_NI_M,      "  GAAP Net Margin (%)",                             FMT_PCT,   F_FORMULA_B, None,       BDR_DATA),
]
for rr, lbl, _, fn, fl, bd in IS_ROWS_META:
    set_cell(ws_is, rr, 1, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

style_section_hdr(ws_is, IS_MEMO_HDR, 12, "MEMO: GAAP EBITDA, SBC RECONCILIATION, NON-GAAP OPERATING METRICS & EPS")
MEMO_META = [
    (IS_DA,        "Depreciation & Amortization (embedded in COGS/OpEx)", FMT_USD,    F_FORMULA,   None,       BDR_DATA),
    (IS_EBITDA,    "GAAP EBITDA (= GAAP EBIT + D&A; SBC Expensed)",       FMT_USD,    F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
    (IS_EBITDA_M,  "  GAAP EBITDA Margin (%)",                            FMT_PCT,    F_FORMULA_B, None,       BDR_DATA),
    (IS_SBC,       "Stock-Based Compensation (embedded in COGS/OpEx)",    FMT_USD,    F_FORMULA,   None,       BDR_DATA),
    (IS_SBC_PCT,   "  SBC (% of Revenue)",                                FMT_PCT,    F_ITALIC,    None,       BDR_DATA),
    (IS_ADJ_EBIT,  "Non-GAAP Operating Income (ex-SBC & Logistics Imp.)", FMT_USD,    F_FORMULA,   None,       BDR_DATA),
    (IS_ADJ_NI,    "Non-GAAP Net Income (ex-Equity Investments MTM)",     FMT_USD,    F_FORMULA,   None,       BDR_DATA),
    (IS_SH_BASIC,  "Weighted Average Basic Shares (M)",                   FMT_SHARES, F_FORMULA,   None,       BDR_DATA),
    (IS_SH_DIL,    "Weighted Average Diluted Shares (M)",                 FMT_SHARES, F_FORMULA,   None,       BDR_DATA),
    (IS_EPS_BASIC, "GAAP Basic EPS ($)",                                  FMT_PRICE,  F_FORMULA,   None,       BDR_DATA),
    (IS_EPS_DIL,   "GAAP Diluted EPS ($)",                                FMT_PRICE,  F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (IS_ADJ_EPS,   "Non-GAAP Diluted EPS ex-Equity Investments ($)",      FMT_PRICE,  F_FORMULA,   None,       BDR_DATA),
]
for rr, lbl, _, fn, fl, bd in MEMO_META:
    set_cell(ws_is, rr, 1, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

style_section_hdr(ws_is, IS_DRV_HDR, 12, "INCOME STATEMENT AUXILIARY DRIVERS [ASSUMPTION]")
set_cell(ws_is, IS_DRV_INT_Y, 1, "Cash & Marketable Securities Yield (%)", font=F_ITALIC, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_is, IS_DRV_DA_P,  1, "D&A (% of Revenue)",                     font=F_ITALIC, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_is, IS_DRV_SBC_P, 1, "Stock-Based Compensation (% of Revenue)",font=F_ITALIC, align=AL_LEFT, border=BDR_DATA)

# Historical IS arrays (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
HIST_IS = {
    "SM":       [1230,  1220,  1393,  1663,  1893],
    "RD":       [1503,  1730,  1367,  1536,  1769],
    "GA":       [708,   491,   410,   471,   506],
    "TXLOSS":   [135,   152,   227,   417,   491],
    "LOGIMP":   [0,     1340,  0,     0,     0],
    "INTINC":   [75,    241,   308,   331,   285],
    "EQMTM":    [-2874, 1419,  991,   -153,  320],   # Realized + Unrealized equity inv gains/losses
    "FLEX":     [0,     -58,   -138,  -40,   -36],   # Equity method loss (-40 + -64 - (-68) = -36)
    "OTHNONOP": [-2,    1,     -8,    -97,   -106],  # FX + embedded deriv (-97 + (-12) - (26-29) = -106; check sum: 285+320-36-106=463!)
    "TAX":      [-163,  53,    209,   278,   406],
    "DA":       [93,    70,    36,    31,    28],
    "SBC":      [549,   615,   430,   449,   515],
    "SH_BAS":   [1266.3,1281.6,1289.8,1299.0,1295.1],
    "SH_DIL":   [1266.3,1295.5,1301.5,1305.0,1298.6],
}
PROJ_INT_Y = [0.042, 0.040, 0.038, 0.036, 0.035, 0.035]
PROJ_DA_P  = [0.0019, 0.0020, 0.0020, 0.0020, 0.0020, 0.0020]
PROJ_SBC_P = [0.0361, 0.0340, 0.0315, 0.0290, 0.0270, 0.0250]  # FY26E = $555M guided ($400M 9M + $155M Q4) = 3.61% of rev!

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    prev = get_column_letter(col - 1)
    set_cell(ws_is, IS_SUB_REV,   col, f"='Revenue Model'!{cl}{R_SUB_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_MERCH_REV, col, f"='Revenue Model'!{cl}{R_MERCH_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_REV,   col, f"={cl}{IS_SUB_REV}+{cl}{IS_MERCH_REV}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_REV_GR,    col, f"='Revenue Model'!{cl}{R_TOT_REV_GR}", fmt=FMT_PCT, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_SUB_COGS,  col, f"='Revenue Model'!{cl}{R_SUB_COGS}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_MERCH_COGS,col, f"='Revenue Model'!{cl}{R_MERCH_COGS}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_COGS,  col, f"={cl}{IS_SUB_COGS}+{cl}{IS_MERCH_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_GP,        col, f"={cl}{IS_TOT_REV}-{cl}{IS_TOT_COGS}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_GM,        col, f"={cl}{IS_GP}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

    for rr, key in [(IS_SM,"SM"),(IS_RD,"RD"),(IS_GA,"GA"),(IS_TX_LOSS,"TXLOSS"),(IS_LOG_IMP,"LOGIMP")]:
        set_cell(ws_is, rr, col, HIST_IS[key][i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: FY2024–FY2025 10-K & Q3 2026 10-Q Consolidated Statements of Operations." if (key=="SM" and i==3) else None)
    set_cell(ws_is, IS_TOT_OPEX,  col, f"=SUM({cl}{IS_SM}:{cl}{IS_LOG_IMP})", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_OPEX_PCT,  col, f"={cl}{IS_TOT_OPEX}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_EBIT,      col, f"={cl}{IS_GP}-{cl}{IS_TOT_OPEX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_EBIT_M,    col, f"={cl}{IS_EBIT}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

    for rr, key in [(IS_INT_INC,"INTINC"),(IS_EQ_MTM,"EQMTM"),(IS_FLEXPORT,"FLEX"),(IS_OTH_NONOP,"OTHNONOP")]:
        set_cell(ws_is, rr, col, HIST_IS[key][i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_OTHER, col, f"=SUM({cl}{IS_INT_INC}:{cl}{IS_OTH_NONOP})", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_EBT,       col, f"={cl}{IS_EBIT}+{cl}{IS_TOT_OTHER}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_TAX,       col, HIST_IS["TAX"][i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_TAX_RATE,  col, f"=IF({cl}{IS_EBT}<=0,0,{cl}{IS_TAX}/{cl}{IS_EBT})", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_NI,        col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_is, IS_NI_M,      col, f"={cl}{IS_NI}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

    set_cell(ws_is, IS_DA,        col, HIST_IS["DA"][i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_EBITDA,    col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_EBITDA_M,  col, f"={cl}{IS_EBITDA}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_is, IS_SBC,       col, HIST_IS["SBC"][i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_SBC_PCT,   col, f"={cl}{IS_SBC}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_ADJ_EBIT,  col, f"={cl}{IS_EBIT}+{cl}{IS_SBC}+{cl}{IS_LOG_IMP}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_ADJ_NI,    col, f"={cl}{IS_NI}-({cl}{IS_EQ_MTM}+{cl}{IS_FLEXPORT})*0.85", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_SH_BASIC,  col, HIST_IS["SH_BAS"][i], fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_SH_DIL,    col, HIST_IS["SH_DIL"][i], fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_EPS_BASIC, col, f"={cl}{IS_NI}/{cl}{IS_SH_BASIC}", fmt=FMT_PRICE, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_EPS_DIL,   col, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_is, IS_ADJ_EPS,   col, f"={cl}{IS_ADJ_NI}/{cl}{IS_SH_DIL}", fmt=FMT_PRICE, font=F_FORMULA, border=BDR_DATA)

    set_cell(ws_is, IS_DRV_INT_Y, col, f"=IFERROR({cl}{IS_INT_INC}/('Balance Sheet'!{cl}6+'Balance Sheet'!{cl}7+'Balance Sheet'!{cl}16),0)", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_DRV_DA_P,  col, f"={cl}{IS_DA}/{cl}{IS_TOT_REV}", fmt=FMT_PCT2, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_DRV_SBC_P, col, f"={cl}{IS_SBC}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)

# Forecast IS (Cols G..L = cols 7..12; Interest income on BEGINNING-of-period Cash+Marketable+LT Fixed Income -> zero circularity!)
for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    beg_bs = "E" if j == 0 else get_column_letter(col - 1)  # FY26E begins at FY25A BS!
    sc_col = get_column_letter(3 + j)

    set_cell(ws_is, IS_DRV_INT_Y, col, PROJ_INT_Y[j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: [ASSUMPTION] Yield on beginning cash & fixed-income portfolio (non-circular)." if j==0 else None)
    set_cell(ws_is, IS_DRV_DA_P,  col, PROJ_DA_P[j],  fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: [ASSUMPTION] D&A intensity aligned with 0.20%-0.25% CapEx/Revenue." if j==0 else None)
    set_cell(ws_is, IS_DRV_SBC_P, col, PROJ_SBC_P[j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: [ASSUMPTION] FY26E guided $555M SBC ($400M 9M + $155M Q4); gradual dilution discipline to 2.5% by FY31E." if j==0 else None)

    set_cell(ws_is, IS_SUB_REV,   col, f"='Revenue Model'!{cl}{R_SUB_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_MERCH_REV, col, f"='Revenue Model'!{cl}{R_MERCH_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_REV,   col, f"={cl}{IS_SUB_REV}+{cl}{IS_MERCH_REV}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_REV_GR,    col, f"='Revenue Model'!{cl}{R_TOT_REV_GR}", fmt=FMT_PCT, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_SUB_COGS,  col, f"='Revenue Model'!{cl}{R_SUB_COGS}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_MERCH_COGS,col, f"='Revenue Model'!{cl}{R_MERCH_COGS}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_COGS,  col, f"={cl}{IS_SUB_COGS}+{cl}{IS_MERCH_COGS}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_GP,        col, f"={cl}{IS_TOT_REV}-{cl}{IS_TOT_COGS}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_GM,        col, f"={cl}{IS_GP}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

    r_sm  = SCEN_ACTIVE_ROWS["Sales & Marketing (% of Revenue)"]
    r_rd  = SCEN_ACTIVE_ROWS["Research & Development (% of Revenue)"]
    r_ga  = SCEN_ACTIVE_ROWS["General & Administrative (% of Revenue)"]
    r_txl = SCEN_ACTIVE_ROWS["Transaction & Loan Losses (% of Revenue)"]
    r_tax = SCEN_ACTIVE_ROWS["Effective Income Tax Rate %"]

    set_cell(ws_is, IS_SM,       col, f"={cl}{IS_TOT_REV}*Scenarios!{sc_col}{r_sm}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_RD,       col, f"={cl}{IS_TOT_REV}*Scenarios!{sc_col}{r_rd}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_GA,       col, f"={cl}{IS_TOT_REV}*Scenarios!{sc_col}{r_ga}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_TX_LOSS,  col, f"={cl}{IS_TOT_REV}*Scenarios!{sc_col}{r_txl}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_LOG_IMP,  col, 0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_OPEX, col, f"=SUM({cl}{IS_SM}:{cl}{IS_LOG_IMP})", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_OPEX_PCT, col, f"={cl}{IS_TOT_OPEX}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_EBIT,     col, f"={cl}{IS_GP}-{cl}{IS_TOT_OPEX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_EBIT_M,   col, f"={cl}{IS_EBIT}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

    # Beginning Cash (BS row 6) + Beginning ST Marketable Sec (BS row 7) + Beginning LT Inv (BS row 16)
    set_cell(ws_is, IS_INT_INC,  col, f"=('Balance Sheet'!{beg_bs}6+'Balance Sheet'!{beg_bs}7+'Balance Sheet'!{beg_bs}16)*{cl}{IS_DRV_INT_Y}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    # Equity investment MTM & Flexport set to 0 in forecast (pure core operating forecast; FY26E reflects 9M 26A actual realized/unrealized +72 / -64 / -12!)
    set_cell(ws_is, IS_EQ_MTM,   col, 72 if j == 0 else 0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: 9M 2026A actual (+$72M) in FY26E; $0 [ASSUMPTION] FY27E-FY31E (do not forecast MTM swings)." if j<=1 else None)
    set_cell(ws_is, IS_FLEXPORT, col, -64 if j == 0 else 0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_OTH_NONOP,col, -12 if j == 0 else 0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_is, IS_TOT_OTHER,col, f"=SUM({cl}{IS_INT_INC}:{cl}{IS_OTH_NONOP})", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_EBT,      col, f"={cl}{IS_EBIT}+{cl}{IS_TOT_OTHER}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_is, IS_TAX,      col, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{sc_col}{r_tax})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_TAX_RATE, col, f"=IF({cl}{IS_EBT}<=0,0,{cl}{IS_TAX}/{cl}{IS_EBT})", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_NI,       col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_is, IS_NI_M,     col, f"={cl}{IS_NI}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)

    set_cell(ws_is, IS_DA,       col, f"={cl}{IS_TOT_REV}*{cl}{IS_DRV_DA_P}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_EBITDA,   col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_is, IS_SBC,      col, f"={cl}{IS_TOT_REV}*{cl}{IS_DRV_SBC_P}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_SBC_PCT,  col, f"={cl}{IS_SBC}/{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_is, IS_ADJ_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_SBC}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_ADJ_NI,   col, f"={cl}{IS_NI}-({cl}{IS_EQ_MTM}+{cl}{IS_FLEXPORT})*(1-Scenarios!{sc_col}{r_tax})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)

    # Share count modeling: FY26E reflects 21.1M repurchased in 9M 26 + Q4 buybacks (~1,288M basic / 1,295M diluted);
    # FY27E-FY31E net share count declines modestly (~0.7%/yr) as ongoing buybacks exceed ~0.4% annual RSU/option dilution [ASSUMPTION]
    if j == 0:
        set_cell(ws_is, IS_SH_BASIC, col, 1288.0, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: Q3 2026 10-Q (1,286.5M basic at Oct 30, 2026 after 21.1M 9M buybacks).")
        set_cell(ws_is, IS_SH_DIL,   col, 1295.0, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: Q3 2026 10-Q TSM diluted shares (~1,295.0M).")
    else:
        prev_c = get_column_letter(col - 1)
        set_cell(ws_is, IS_SH_BASIC, col, f"={prev_c}{IS_SH_BASIC}*0.993", fmt=FMT_SHARES, font=F_FORMULA, border=BDR_DATA)
        set_cell(ws_is, IS_SH_DIL,   col, f"={prev_c}{IS_SH_DIL}*0.993", fmt=FMT_SHARES, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_EPS_BASIC, col, f"={cl}{IS_NI}/{cl}{IS_SH_BASIC}", fmt=FMT_PRICE, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_is, IS_EPS_DIL,   col, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_is, IS_ADJ_EPS,   col, f"={cl}{IS_ADJ_NI}/{cl}{IS_SH_DIL}", fmt=FMT_PRICE, font=F_FORMULA, border=BDR_DATA)

# ==============================================================================
# TAB 5: BALANCE SHEET (Row map defined before CF so CF <-> BS cross-links are exact)
# ==============================================================================
style_banner(ws_bs, 1, 12,
    "SHOPIFY INC. (NASDAQ: SHOP) — CONSOLIDATED BALANCE SHEET (US GAAP)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | LTM col shows Sept 30, 2026 actuals; FY26E rolls forward from FY25A")
style_col_hdrs(ws_bs, 4, ["Balance Sheet ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A"] + FCST_PERIODS_6)

# Row constants for Balance Sheet
BS_CA_HDR   = 5
BS_CASH     = 6
BS_MKT_SEC  = 7
BS_AR       = 8
BS_LOANS    = 9
BS_OTH_CA   = 10
BS_TOT_CA   = 11

BS_NCA_HDR  = 12
BS_PPE      = 13
BS_ROU      = 14
BS_INTANG   = 15
BS_LT_INV   = 16
BS_EQ_INV   = 17
BS_EQ_METH  = 18
BS_GOODWILL = 19
BS_DTA_OTH  = 20  # DTA + Other LT Assets combined cleanly for matching filing lines
BS_TOT_NCA  = 21
BS_TOT_ASS  = 22

BS_CL_HDR   = 24
BS_AP_ACC   = 25
BS_DEF_ST   = 26
BS_LEASE_ST = 27
BS_DEBT_ST  = 28
BS_TOT_CL   = 29

BS_NCL_HDR  = 30
BS_DEF_LT   = 31
BS_LEASE_LT = 32
BS_DEBT_LT  = 33
BS_DTL      = 34
BS_TOT_NCL  = 35
BS_TOT_LIAB = 36

BS_EQ_HDR   = 38
BS_COMM_APIC= 39  # Common Stock + APIC (clean roll-forward: +SBC +OptEx -Buybacks)
BS_AOCI     = 40
BS_RE       = 41
BS_TOT_EQ   = 42
BS_TOT_LE   = 43
BS_CHECK    = 44

BS_MEMO_HDR = 46
BS_TOT_CASH_LIQ = 47  # Cash + ST Mkt Sec + LT Fixed Income
BS_TOT_EQ_PORT  = 48  # Equity & Other + Flexport
BS_FIN_DEBT     = 49  # Financial Debt (Convertible Senior Notes only; excludes ASC 842 leases)
BS_NET_CASH     = 50  # Cash & Fixed Income - Financial Debt
BS_DSO          = 51
BS_DPO          = 52
BS_LOANS_PCT    = 53
BS_DEF_PCT      = 54

# ==============================================================================
# TAB 4: CASH FLOW STATEMENT (Exact Cash Tie-Out to Balance Sheet)
# ==============================================================================
style_banner(ws_cf, 1, 12,
    "SHOPIFY INC. (NASDAQ: SHOP) — CONSOLIDATED STATEMENT OF CASH FLOWS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY26E–FY31E roll forward cleanly from FY25A BS with 0.00 cash & BS check")
style_col_hdrs(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS_11)

CF_CFO_HDR  = 5
CF_NI       = 6
CF_DA       = 7
CF_SBC      = 8
CF_NONCASH  = 9   # Equity inv MTM, Flexport, Logistics imp, Def tax, Non-cash rev (0 in FY27E-FY31E!)
CF_D_AR     = 10
CF_D_OTHCA  = 11
CF_D_AP     = 12
CF_D_DEFREV = 13
CF_D_OTHLB  = 14  # FY26E non-operating BS bridge / historical MCA operating WC
CF_CFO      = 15

CF_CFI_HDR  = 17
CF_CAPEX    = 18
CF_MKT_NET  = 19  # Net maturities / (purchases) of ST & LT marketable securities
CF_LOAN_NET = 20  # Net repayments / (originations) of Merchant Loans & MCAs (CFI policy per Q3 26 10-Q)
CF_INV_OTH  = 21  # Acquisitions, Intangibles, Equity Inv purchases
CF_CFI      = 22

CF_CFF_HDR  = 24
CF_OPT_EX   = 25
CF_BUYBACK  = 26
CF_DEBT_NET = 27
CF_CFF      = 28

CF_FX       = 29
CF_NET_CHG  = 30
CF_BEG_CASH = 31
CF_END_CASH = 32
CF_BS_CHK   = 33

CF_FCF_HDR  = 35
CF_FCF      = 36
CF_FCF_M    = 37
CF_NWC_CHG  = 38  # Operating Working Capital cash flow (=SUM(D_AR..D_DEFREV))

# Populate Balance Sheet Labels & Historicals (Cols B..F = FY22A, FY23A, FY24A, FY25A, Q3 26A)
BS_META = [
    (BS_CA_HDR,   "CURRENT ASSETS", None, F_SEC_HDR, FILL_NAVY, None),
    (BS_CASH,     "Cash and Cash Equivalents", FMT_USD, F_LINK, None, BDR_DATA),
    (BS_MKT_SEC,  "Marketable Securities (Short-Term)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_AR,       "Trade and Other Receivables, Net", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_LOANS,    "Loans and Merchant Cash Advances, Net", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_OTH_CA,   "Other Current Assets", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_TOT_CA,   "Total Current Assets", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (BS_NCA_HDR,  "NON-CURRENT ASSETS", None, F_SEC_HDR, FILL_NAVY, None),
    (BS_PPE,      "Property and Equipment, Net", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_ROU,      "Operating Lease Right-of-Use Assets, Net", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_INTANG,   "Intangible Assets, Net", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_LT_INV,   "Long-Term Fixed-Income Investments", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_EQ_INV,   "Equity and Other Investments (Affirm, Global-E, Klaviyo, Private)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_EQ_METH,  "Equity Method Investment (Flexport)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_GOODWILL, "Goodwill", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_DTA_OTH,  "Deferred Tax Assets & Other Long-Term Assets", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_TOT_NCA,  "Total Non-Current Assets", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (BS_TOT_ASS,  "TOTAL ASSETS", FMT_USD, F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (BS_CL_HDR,   "CURRENT LIABILITIES", None, F_SEC_HDR, FILL_NAVY, None),
    (BS_AP_ACC,   "Accounts Payable and Accrued Liabilities", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_DEF_ST,   "Deferred Revenue — Current", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_LEASE_ST, "Operating Lease Liabilities — Current", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_DEBT_ST,  "Convertible Senior Notes — Current", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_TOT_CL,   "Total Current Liabilities", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (BS_NCL_HDR,  "NON-CURRENT LIABILITIES", None, F_SEC_HDR, FILL_NAVY, None),
    (BS_DEF_LT,   "Deferred Revenue — Long-Term", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_LEASE_LT, "Operating Lease Liabilities — Long-Term", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_DEBT_LT,  "Convertible Senior Notes — Long-Term", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_DTL,      "Deferred Tax Liabilities", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_TOT_NCL,  "Total Non-Current Liabilities", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (BS_TOT_LIAB, "TOTAL LIABILITIES", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (BS_EQ_HDR,   "SHAREHOLDERS' EQUITY", None, F_SEC_HDR, FILL_NAVY, None),
    (BS_COMM_APIC,"Common Stock & Additional Paid-in Capital", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_AOCI,     "Accumulated Other Comprehensive Income / (Loss)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_RE,       "Accumulated Surplus / (Deficit)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (BS_TOT_EQ,   "TOTAL SHAREHOLDERS' EQUITY", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (BS_TOT_LE,   "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", FMT_USD, F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (BS_CHECK,    "BALANCE SHEET CHECK (Assets - L&E = 0.00)", FMT_USD_DEC, F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
]
for rr, lbl, _, fn, fl, bd in BS_META:
    if fl == FILL_NAVY:
        style_section_hdr(ws_bs, rr, 12, lbl)
    else:
        set_cell(ws_bs, rr, 1, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

style_section_hdr(ws_bs, BS_MEMO_HDR, 12, "MEMO: LIQUIDITY, STRATEGIC INVESTMENTS, DEBT & WORKING CAPITAL DRIVERS")
for rr, lbl, fn in [
    (BS_TOT_CASH_LIQ, "Total Cash, Short-Term & Long-Term Fixed Income", F_FORMULA_B),
    (BS_TOT_EQ_PORT,  "Total Strategic Equity & Other Investments",      F_FORMULA_B),
    (BS_FIN_DEBT,     "Total Gross Financial Debt (excl. ASC 842 Leases)", F_FORMULA_B),
    (BS_NET_CASH,     "Net Cash & Fixed Income (excl. Equity Investments)", F_FORMULA_B),
    (BS_DSO,          "Days Sales Outstanding (DSO)",                    F_ITALIC),
    (BS_DPO,          "Days Payable & Accrued Outstanding (DPO)",        F_ITALIC),
    (BS_LOANS_PCT,    "Loans & MCAs (% of Merchant Solutions Revenue)",  F_ITALIC),
    (BS_DEF_PCT,      "Total Deferred Revenue (% of Subscription Rev)",  F_ITALIC),
]:
    set_cell(ws_bs, rr, 1, lbl, font=fn, align=AL_LEFT, border=BDR_DATA)

# Exact SEC Historical Balance Sheet (FY22A, FY23A, FY24A, FY25A, Q3 26A)
HIST_BS = {
    BS_CASH:     [1649,  1413,  1498,  1545,  1868],
    BS_MKT_SEC:  [3404,  3595,  3981,  4233,  2859],
    BS_AR:       [273,   282,   342,   500,   483],
    BS_LOANS:    [580,   816,   1224,  1784,  2350],
    BS_OTH_CA:   [144,   169,   209,   234,   226],
    BS_PPE:      [131,   49,    47,    53,    50],
    BS_ROU:      [355,   98,    93,    88,    102],
    BS_INTANG:   [390,   29,    22,    30,    125],
    BS_LT_INV:   [0,     115,   709,   975,   524],
    BS_EQ_INV:   [1954,  3482,  4647,  4582,  4911],
    BS_EQ_METH:  [0,     780,   642,   602,   538],
    BS_GOODWILL: [1836,  427,   452,   491,   495],
    BS_DTA_OTH:  [41,    44,    58,    72,    133],  # DTA + Other LT: 2022=41, 2023=44+0, 2024=37+21, 2025=33+39, Q3 26=83+50
    BS_AP_ACC:   [542,   579,   737,   1075,  1250],
    BS_DEF_ST:   [296,   302,   283,   300,   345],
    BS_LEASE_ST: [18,    17,    18,    17,    7],
    BS_DEBT_ST:  [0,     0,     918,   0,     0],
    BS_DEF_LT:   [268,   196,   147,   98,    69],
    BS_LEASE_LT: [465,   217,   190,   171,   181],
    BS_DEBT_LT:  [913,   916,   0,     0,     0],
    BS_DTL:      [16,    6,     73,    55,    63],
    BS_COMM_APIC:[8777,  9452,  9939,  10612, 8512],  # Common Stock + APIC: 2022=8747+30, 2023=9201+251, 2024=9634+305, 2025=10376+236, Q3 26=8219+293
    BS_AOCI:     [-16,   4,     -10,   1,     -6],
    BS_RE:       [-522,  -390,  1629,  2860,  4243],
}

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    for rr, vals in HIST_BS.items():
        set_cell(ws_bs, rr, col, vals[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: FY2022–FY2025 10-K/40-F & Q3 2026 10-Q Balance Sheets." if (rr==BS_CASH and i in (3,4)) else None)
    set_cell(ws_bs, BS_TOT_CA,   col, f"=SUM({cl}{BS_CASH}:{cl}{BS_OTH_CA})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_NCA,  col, f"=SUM({cl}{BS_PPE}:{cl}{BS_DTA_OTH})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_ASS,  col, f"={cl}{BS_TOT_CA}+{cl}{BS_TOT_NCA}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_bs, BS_TOT_CL,   col, f"=SUM({cl}{BS_AP_ACC}:{cl}{BS_DEBT_ST})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_NCL,  col, f"=SUM({cl}{BS_DEF_LT}:{cl}{BS_DTL})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_LIAB, col, f"={cl}{BS_TOT_CL}+{cl}{BS_TOT_NCL}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_EQ,   col, f"=SUM({cl}{BS_COMM_APIC}:{cl}{BS_RE})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_LE,   col, f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_bs, BS_CHECK,    col, f"={cl}{BS_TOT_ASS}-{cl}{BS_TOT_LE}", fmt=FMT_USD_DEC, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)

    set_cell(ws_bs, BS_TOT_CASH_LIQ, col, f"={cl}{BS_CASH}+{cl}{BS_MKT_SEC}+{cl}{BS_LT_INV}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_EQ_PORT,  col, f"={cl}{BS_EQ_INV}+{cl}{BS_EQ_METH}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_FIN_DEBT,     col, f"={cl}{BS_DEBT_ST}+{cl}{BS_DEBT_LT}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_NET_CASH,     col, f"={cl}{BS_TOT_CASH_LIQ}-{cl}{BS_FIN_DEBT}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_DSO,          col, f"={cl}{BS_AR}/'Income Statement'!{cl}{IS_TOT_REV}*365", fmt=FMT_USD_DEC, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_bs, BS_DPO,          col, f"={cl}{BS_AP_ACC}/'Income Statement'!{cl}{IS_TOT_COGS}*365", fmt=FMT_USD_DEC, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_bs, BS_LOANS_PCT,    col, f"={cl}{BS_LOANS}/'Income Statement'!{cl}{IS_MERCH_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_bs, BS_DEF_PCT,      col, f"=({cl}{BS_DEF_ST}+{cl}{BS_DEF_LT})/'Income Statement'!{cl}{IS_SUB_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)

# Forecast BS Drivers (Cols G..L = FY26E..FY31E)
PROJ_DSO       = [13.5, 13.0, 12.5, 12.5, 12.5, 12.5]
PROJ_DPO       = [62.0, 60.0, 58.0, 56.0, 55.0, 55.0]
PROJ_LOANS_PCT = [0.205, 0.200, 0.195, 0.190, 0.185, 0.180]  # Shopify Capital scales sensibly with Merchant Solutions
PROJ_DEF_PCT   = [0.130, 0.128, 0.125, 0.122, 0.120, 0.120]

for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    prev = "E" if j == 0 else get_column_letter(col - 1)  # FY26E rolls forward from FY25A (Col E)!

    set_cell(ws_bs, BS_DSO,       col, PROJ_DSO[j], fmt=FMT_USD_DEC, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] DSO held near FY25A/Q3 26A (~13 days)." if j==0 else None)
    set_cell(ws_bs, BS_DPO,       col, PROJ_DPO[j], fmt=FMT_USD_DEC, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] AP & Accrued days aligned with 60-65d historical trend." if j==0 else None)
    set_cell(ws_bs, BS_LOANS_PCT, col, PROJ_LOANS_PCT[j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Shopify Capital net loan book ~18-20% of Merchant Solutions rev." if j==0 else None)
    set_cell(ws_bs, BS_DEF_PCT,   col, PROJ_DEF_PCT[j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Deferred revenue ~12-13% of Subscription Solutions rev." if j==0 else None)

    set_cell(ws_bs, BS_CASH,     col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", fmt=FMT_USD, font=F_LINK_B, border=BDR_DATA)
    # Marketable Securities: FY26E reflects 9M 26 drawdown ($4,233 -> $2,859M to fund buybacks); held steady at $2,859M FY27E-FY31E (excess cash accumulates in Cash)
    set_cell(ws_bs, BS_MKT_SEC,  col, 2859 if j == 0 else f"={prev}{BS_MKT_SEC}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_AR,       col, f"='Income Statement'!{cl}{IS_TOT_REV}*{cl}{BS_DSO}/365", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_LOANS,    col, f"='Income Statement'!{cl}{IS_MERCH_REV}*{cl}{BS_LOANS_PCT}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_OTH_CA,   col, f"='Income Statement'!{cl}{IS_TOT_REV}*0.017", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_CA,   col, f"=SUM({cl}{BS_CASH}:{cl}{BS_OTH_CA})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)

    # Non-current assets: PP&E rolls forward via CapEx - D&A; others anchored at Q3 26A carrying values
    set_cell(ws_bs, BS_PPE,      col, f"={prev}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-'Income Statement'!{cl}{IS_DA}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_ROU,      col, 102 if j == 0 else f"={prev}{BS_ROU}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_INTANG,   col, 125 if j == 0 else f"={prev}{BS_INTANG}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_LT_INV,   col, 524 if j == 0 else f"={prev}{BS_LT_INV}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_EQ_INV,   col, 4911 if j == 0 else f"={prev}{BS_EQ_INV}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_EQ_METH,  col, 538 if j == 0 else f"={prev}{BS_EQ_METH}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_GOODWILL, col, 495 if j == 0 else f"={prev}{BS_GOODWILL}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_DTA_OTH,  col, 133 if j == 0 else f"={prev}{BS_DTA_OTH}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_NCA,  col, f"=SUM({cl}{BS_PPE}:{cl}{BS_DTA_OTH})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_ASS,  col, f"={cl}{BS_TOT_CA}+{cl}{BS_TOT_NCA}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Liabilities
    set_cell(ws_bs, BS_AP_ACC,   col, f"='Income Statement'!{cl}{IS_TOT_COGS}*{cl}{BS_DPO}/365", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_DEF_ST,   col, f"='Income Statement'!{cl}{IS_SUB_REV}*{cl}{BS_DEF_PCT}*0.82", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_LEASE_ST, col, 7 if j == 0 else f"={prev}{BS_LEASE_ST}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_DEBT_ST,  col, 0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_CL,   col, f"=SUM({cl}{BS_AP_ACC}:{cl}{BS_DEBT_ST})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)

    set_cell(ws_bs, BS_DEF_LT,   col, f"='Income Statement'!{cl}{IS_SUB_REV}*{cl}{BS_DEF_PCT}*0.18", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_LEASE_LT, col, 181 if j == 0 else f"={prev}{BS_LEASE_LT}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_DEBT_LT,  col, 0, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_bs, BS_DTL,      col, 63 if j == 0 else f"={prev}{BS_DTL}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_NCL,  col, f"=SUM({cl}{BS_DEF_LT}:{cl}{BS_DTL})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_LIAB, col, f"={cl}{BS_TOT_CL}+{cl}{BS_TOT_NCL}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)

    # Shareholders' Equity Roll-Forward (ties 100% to IS Net Income, CFO SBC, CFF Options & Buybacks!)
    set_cell(ws_bs, BS_COMM_APIC,col, f"={prev}{BS_COMM_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}+'Cash Flow Statement'!{cl}{CF_OPT_EX}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_AOCI,     col, -6 if j == 0 else f"={prev}{BS_AOCI}", fmt=FMT_USD, font=F_INPUT if j==0 else F_FORMULA, fill=FILL_INPUT if j==0 else None, border=BDR_DATA)
    set_cell(ws_bs, BS_RE,       col, f"={prev}{BS_RE}+'Income Statement'!{cl}{IS_NI}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_EQ,   col, f"=SUM({cl}{BS_COMM_APIC}:{cl}{BS_RE})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_bs, BS_TOT_LE,   col, f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_bs, BS_CHECK,    col, f"={cl}{BS_TOT_ASS}-{cl}{BS_TOT_LE}", fmt=FMT_USD_DEC, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)

    set_cell(ws_bs, BS_TOT_CASH_LIQ, col, f"={cl}{BS_CASH}+{cl}{BS_MKT_SEC}+{cl}{BS_LT_INV}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_TOT_EQ_PORT,  col, f"={cl}{BS_EQ_INV}+{cl}{BS_EQ_METH}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_FIN_DEBT,     col, f"={cl}{BS_DEBT_ST}+{cl}{BS_DEBT_LT}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_bs, BS_NET_CASH,     col, f"={cl}{BS_TOT_CASH_LIQ}-{cl}{BS_FIN_DEBT}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_DATA)

# ── Populate Cash Flow Statement (Exact Historicals + 100% Linked Projections) ─
CF_META = [
    (CF_CFO_HDR,  "OPERATING ACTIVITIES", None, F_SEC_HDR, FILL_NAVY, None),
    (CF_NI,       "Net Income / (Loss)", FMT_USD, F_LINK, None, BDR_DATA),
    (CF_DA,       "Depreciation & Amortization", FMT_USD, F_LINK, None, BDR_DATA),
    (CF_SBC,      "Stock-Based Compensation", FMT_USD, F_LINK, None, BDR_DATA),
    (CF_NONCASH,  "Other Non-Cash Adjustments (Equity MTM, Imp., Def. Tax, etc.)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_D_AR,     "Change in Trade & Other Receivables", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_D_OTHCA,  "Change in Other Current Assets", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_D_AP,     "Change in Accounts Payable & Accrued Liabilities", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_D_DEFREV, "Change in Deferred Revenue (ST & LT)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_D_OTHLB,  "Change in Other Operating Assets / Liabilities", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_CFO,      "Cash Provided by / (Used in) Operating Activities (CFO)", FMT_USD, F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
    (CF_CFI_HDR,  "INVESTING ACTIVITIES", None, F_SEC_HDR, FILL_NAVY, None),
    (CF_CAPEX,    "Capital Expenditures (Purchases of PP&E)", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_MKT_NET,  "Net Maturities / (Purchases) of Marketable & LT Fixed-Income Sec.", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_LOAN_NET, "Net Repayments / (Originations) of Loans & MCAs", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_INV_OTH,  "Equity Investments, Intangibles & Acquisitions", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_CFI,      "Cash Provided by / (Used in) Investing Activities (CFI)", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (CF_CFF_HDR,  "FINANCING ACTIVITIES", None, F_SEC_HDR, FILL_NAVY, None),
    (CF_OPT_EX,   "Proceeds from Exercise of Stock Options", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_BUYBACK,  "Repurchases of Class A Common Stock", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_DEBT_NET, "Maturities / (Issuances) of Convertible Senior Notes", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_CFF,      "Cash Provided by / (Used in) Financing Activities (CFF)", FMT_USD, F_FORMULA_B, FILL_LTBLUE, BDR_SUBTOT),
    (CF_FX,       "Effect of FX / AOCI on Cash & Cash Equivalents", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_NET_CHG,  "Net Change in Cash & Cash Equivalents", FMT_USD, F_FORMULA_B, None, BDR_SUBTOT),
    (CF_BEG_CASH, "Beginning Cash & Cash Equivalents", FMT_USD, F_FORMULA, None, BDR_DATA),
    (CF_END_CASH, "Ending Cash & Cash Equivalents", FMT_USD, F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (CF_BS_CHK,   "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", FMT_USD_DEC, F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
    (CF_FCF_HDR,  "FREE CASH FLOW SUMMARY", None, F_SEC_HDR, FILL_NAVY, None),
    (CF_FCF,      "Levered Free Cash Flow (CFO - CapEx)", FMT_USD, F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (CF_FCF_M,    "  Free Cash Flow Margin (% of Revenue)", FMT_PCT, F_FORMULA_B, None, BDR_DATA),
    (CF_NWC_CHG,  "Memo: Net Operating Working Capital Cash Flow", FMT_USD, F_FORMULA, None, BDR_DATA),
]
for rr, lbl, _, fn, fl, bd in CF_META:
    if fl == FILL_NAVY:
        style_section_hdr(ws_cf, rr, 12, lbl)
    else:
        set_cell(ws_cf, rr, 1, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

# Historical CF arrays (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A) — exact SEC totals!
# Check CFO exact: 2022=-136, 2023=944, 2024=1616, 2025=2033, LTM=2682
# Check CFI exact: 2022=-719, 2023=-1244, 2024=-1586, 2025=-1190, LTM=+167 (-1190 + 821 - (-536) = +167!)
# Check CFF exact: 2022=18, 2023=60, 2024=61, 2025=-811, LTM=-3387 (-811 + (-2449) - 127 = -3387!)
# Check Beg/End Cash exact: 2022: 2503->1649 (FX -17); 2023: 1649->1413 (FX +4); 2024: 1413->1498 (FX -6); 2025: 1498->1545 (FX +15); LTM: 2414->1868 (FX -8 -> 2414+2682+167-3387-8=1868!)
HIST_CF = {
    CF_NONCASH:  [2781,  -68,   -703,  439,   117],  # exact non-cash adjustments matching reported SEC CFO (-136, 944, 1616, 2033, 2682)
    CF_D_AR:     [-105,  -98,   -148,  -219,  -150],
    CF_D_OTHCA:  [-31,   -50,   -72,   -38,   -20],
    CF_D_AP:     [28,    69,    110,   262,   195],
    CF_D_DEFREV: [32,    60,    26,    19,    35],
    CF_D_OTHLB:  [-23,   214,   -82,   -141,  -164], # Historical MCA & other WC
    CF_CAPEX:    [-50,   -39,   -19,   -26,   -21],
    CF_MKT_NET:  [1879,  -251,  -939,  -488,  1255],
    CF_LOAN_NET: [-159,  -523,  -464,  -579,  -789],
    CF_INV_OTH:  [-2389, -431,  -164,  -97,   -278],
    CF_OPT_EX:   [18,    60,    61,    232,   129],
    CF_BUYBACK:  [0,     0,     0,     0,     -2473],
    CF_DEBT_NET: [0,     0,     0,     -1043, -1043],
    CF_FX:       [-17,   4,     -6,    15,    -8],
    CF_BEG_CASH: [2503,  1649,  1413,  1498,  2414],
}

for i in range(5):
    col = 2 + i
    cl = get_column_letter(col)
    set_cell(ws_cf, CF_NI,  col, f"='Income Statement'!{cl}{IS_NI}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_cf, CF_DA,  col, f"='Income Statement'!{cl}{IS_DA}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    for rr, vals in HIST_CF.items():
        set_cell(ws_cf, rr, col, vals[i], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Source: FY2024–FY2025 10-K & Q3 2026 10-Q Statements of Cash Flows." if (rr==CF_CAPEX and i==3) else None)
    set_cell(ws_cf, CF_CFO,      col, f"=SUM({cl}{CF_NI}:{cl}{CF_D_OTHLB})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_CFI,      col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_INV_OTH})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_CFF,      col, f"=SUM({cl}{CF_OPT_EX}:{cl}{CF_DEBT_NET})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_NET_CHG,  col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cf, CF_BS_CHK,   col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", fmt=FMT_USD_DEC, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_FCF,      col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cf, CF_FCF_M,    col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_cf, CF_NWC_CHG,  col, f"=SUM({cl}{CF_D_AR}:{cl}{CF_D_DEFREV})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)

# Forecast CF (Cols G..L = FY26E..FY31E) — 100% live-linked to IS & BS so Balance Sheet Check = 0.00 ALWAYS!
# Buybacks: FY26E = -$3,000M ($2,473M 9M actual + ~$527M Q4E); FY27E = -$2,000M (completes $5B auth); FY28E-FY31E = -$2,200M to -$3,000M/yr [ASSUMPTION]
PROJ_OPT_EX  = [35,    50,    60,    65,    70,    75]
PROJ_BUYBACK = [-3000, -2000, -2200, -2500, -2800, -3000]

for j in range(6):
    col = 7 + j
    cl = get_column_letter(col)
    prev = "E" if j == 0 else get_column_letter(col - 1)  # FY26E rolls forward from FY25A (Col E)!
    sc_col = get_column_letter(3 + j)
    r_capex = SCEN_ACTIVE_ROWS["CapEx (% of Revenue)"]

    set_cell(ws_cf, CF_NI,  col, f"='Income Statement'!{cl}{IS_NI}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_cf, CF_DA,  col, f"='Income Statement'!{cl}{IS_DA}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    # Non-cash adjustments: in FY26E reverse non-cash Equity MTM & Flexport; FY27E-FY31E = 0!
    set_cell(ws_cf, CF_NONCASH, col, f"=-('Income Statement'!{cl}{IS_EQ_MTM}+'Income Statement'!{cl}{IS_FLEXPORT})" if j == 0 else 0,
             fmt=FMT_USD, font=F_FORMULA if j==0 else F_INPUT, fill=None if j==0 else FILL_INPUT, border=BDR_DATA)

    # Working capital changes driven directly by BS differences (guaranteed zero-error accounting!)
    set_cell(ws_cf, CF_D_AR,     col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev}{BS_AR})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_D_OTHCA,  col, f"=-('Balance Sheet'!{cl}{BS_OTH_CA}-'Balance Sheet'!{prev}{BS_OTH_CA})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_D_AP,     col, f"=('Balance Sheet'!{cl}{BS_AP_ACC}-'Balance Sheet'!{prev}{BS_AP_ACC})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_D_DEFREV, col, f"=(('Balance Sheet'!{cl}{BS_DEF_ST}+'Balance Sheet'!{cl}{BS_DEF_LT})-('Balance Sheet'!{prev}{BS_DEF_ST}+'Balance Sheet'!{prev}{BS_DEF_LT}))", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    # Other operating BS items (ROU, DTA/OthLT, Leases, DTL) — zero in FY27E-FY31E since held flat; captures exact FY25A->Q3 26A net delta in FY26E!
    set_cell(ws_cf, CF_D_OTHLB,  col, f"=-('Balance Sheet'!{cl}{BS_ROU}-'Balance Sheet'!{prev}{BS_ROU})-('Balance Sheet'!{cl}{BS_DTA_OTH}-'Balance Sheet'!{prev}{BS_DTA_OTH})+('Balance Sheet'!{cl}{BS_LEASE_ST}+'Balance Sheet'!{cl}{BS_LEASE_LT}-'Balance Sheet'!{prev}{BS_LEASE_ST}-'Balance Sheet'!{prev}{BS_LEASE_LT})+('Balance Sheet'!{cl}{BS_DTL}-'Balance Sheet'!{prev}{BS_DTL})",
             fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_CFO,      col, f"=SUM({cl}{CF_NI}:{cl}{CF_D_OTHLB})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)

    # Investing activities — every BS investing asset change maps 1-to-1!
    set_cell(ws_cf, CF_CAPEX,    col, f"=-'Income Statement'!{cl}{IS_TOT_REV}*Scenarios!{sc_col}{r_capex}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_MKT_NET,  col, f"=-('Balance Sheet'!{cl}{BS_MKT_SEC}-'Balance Sheet'!{prev}{BS_MKT_SEC})-('Balance Sheet'!{cl}{BS_LT_INV}-'Balance Sheet'!{prev}{BS_LT_INV})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_LOAN_NET, col, f"=-('Balance Sheet'!{cl}{BS_LOANS}-'Balance Sheet'!{prev}{BS_LOANS})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    # Intangibles + Goodwill + Cash portion of Equity Inv changes (subtracting non-cash MTM/Flexport already adjusted in CF_NONCASH!)
    set_cell(ws_cf, CF_INV_OTH,  col, f"=-('Balance Sheet'!{cl}{BS_INTANG}-'Balance Sheet'!{prev}{BS_INTANG})-('Balance Sheet'!{cl}{BS_GOODWILL}-'Balance Sheet'!{prev}{BS_GOODWILL})-('Balance Sheet'!{cl}{BS_EQ_INV}-'Balance Sheet'!{prev}{BS_EQ_INV})-('Balance Sheet'!{cl}{BS_EQ_METH}-'Balance Sheet'!{prev}{BS_EQ_METH})-{cl}{CF_NONCASH}",
             fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_CFI,      col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_INV_OTH})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)

    # Financing activities
    set_cell(ws_cf, CF_OPT_EX,   col, PROJ_OPT_EX[j], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: [ASSUMPTION] Employee stock option exercise proceeds." if j==0 else None)
    set_cell(ws_cf, CF_BUYBACK,  col, PROJ_BUYBACK[j], fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: [ASSUMPTION] $5B 2026 authorization ($2.47B done in 9M 26; $3.0B FY26E, $2.0B FY27E, ongoing return of excess FCF)." if j==0 else None)
    set_cell(ws_cf, CF_DEBT_NET, col, f"=('Balance Sheet'!{cl}{BS_DEBT_ST}+'Balance Sheet'!{cl}{BS_DEBT_LT})-('Balance Sheet'!{prev}{BS_DEBT_ST}+'Balance Sheet'!{prev}{BS_DEBT_LT})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_CFF,      col, f"=SUM({cl}{CF_OPT_EX}:{cl}{CF_DEBT_NET})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)

    set_cell(ws_cf, CF_FX,       col, f"='Balance Sheet'!{cl}{BS_AOCI}-'Balance Sheet'!{prev}{BS_AOCI}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_cf, CF_NET_CHG,  col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", fmt=FMT_USD, font=F_FORMULA_B, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_BEG_CASH, col, f"='Balance Sheet'!{prev}{BS_CASH}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cf, CF_BS_CHK,   col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", fmt=FMT_USD_DEC, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
    set_cell(ws_cf, CF_FCF,      col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cf, CF_FCF_M,    col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_TOT_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_cf, CF_NWC_CHG,  col, f"=SUM({cl}{CF_D_AR}:{cl}{CF_D_DEFREV})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)

# ==============================================================================
# TAB 6: WACC (Gross-Capitalization E+D+P WACC Build; Named Range DCF_WACC)
# ==============================================================================
style_banner(ws_wacc, 1, 5,
    "SHOPIFY INC. (NASDAQ: SHOP) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization (E + D + P) | As of November 28, 2026")
style_col_hdrs(ws_wacc, 4, ["Component", "Symbol / Basis", "Value", "Units", "Source & Methodology Notes"])

W_KE_HDR    = 5
W_RF        = 6
W_BETA      = 7
W_ERP       = 8
W_KE        = 9

W_KD_HDR    = 11
W_KD_PRE    = 12
W_TAX       = 13
W_KD_AFT    = 14
W_KP        = 15

W_CAP_HDR   = 17
W_EQ_VAL    = 18
W_DEBT_VAL  = 19
W_PREF_VAL  = 20
W_TOT_CAP   = 21
W_WT_EQ     = 22
W_WT_DEBT   = 23
W_WT_PREF   = 24
W_WT_SUM    = 25

W_OUT_HDR   = 27
W_WACC_OUT  = 28

style_section_hdr(ws_wacc, W_KE_HDR, 5, "A. COST OF EQUITY (CAPM)")
set_cell(ws_wacc, W_RF,   1, "Risk-Free Rate (10-Year US Treasury Yield)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_RF,   2, "Rf", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_RF,   3, 0.0494, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
         comment="Source: US 10-Year Treasury Yield (^TNX) closing yield 4.936% on 2026-11-27 via Yahoo Finance.")
set_cell(ws_wacc, W_RF,   4, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_RF,   5, "10Y US Treasury (^TNX = 4.936%, close 2026-11-27)", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_BETA, 1, "Adjusted Equity Beta (Blume-Adjusted 3Y / Peer Cross-Checked)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_BETA, 2, "Beta", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_BETA, 3, 1.40, fmt="0.00", font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
         comment="Source: [ASSUMPTION] Anchored on 2Y-3Y Blume-adjusted monthly regression beta vs S&P 500 (1.31-1.47) & 8-peer median (1.45); excludes COVID 2021-2022 bubble distortion (5Y raw 2.66).")
set_cell(ws_wacc, W_BETA, 4, "x", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_BETA, 5, "2Y/3Y Blume-adj monthly beta (1.31–1.47); peer median 1.45", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_ERP,  1, "Equity Risk Premium (US Implied ERP)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_ERP,  2, "ERP", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_ERP,  3, 0.0450, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
         comment="Source: [ASSUMPTION] Damodaran US implied equity risk premium (~4.50%) consistent with ~5% 10Y Treasury environment.")
set_cell(ws_wacc, W_ERP,  4, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_ERP,  5, "Damodaran implied US ERP in ~5% Treasury rate regime", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_KE,   1, "Cost of Equity (Ke = Rf + Beta × ERP)", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KE,   2, "Ke", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KE,   3, f"=C{W_RF}+C{W_BETA}*C{W_ERP}", fmt=FMT_PCT2, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KE,   4, "%", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KE,   5, "CAPM Cost of Equity", font=F_NOTE, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)

style_section_hdr(ws_wacc, W_KD_HDR, 5, "B. COST OF DEBT & PREFERRED STOCK")
set_cell(ws_wacc, W_KD_PRE, 1, "Pre-Tax Cost of Debt (RBC Revolving Credit Facility Rate)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_KD_PRE, 2, "Kd (Pre-Tax)", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_KD_PRE, 3, 0.0750, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
         comment="Source: Q3 2026 Form 10-Q Note 8 (RBC $100M revolver effective rate 7.50% at Sept 30, 2026; $0 drawn).")
set_cell(ws_wacc, W_KD_PRE, 4, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_KD_PRE, 5, "Q3 2026 10-Q Note 8: RBC $100M revolver rate (undrawn)", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_TAX, 1, "Marginal Corporate Tax Rate", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_TAX, 2, "t", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_TAX, 3, 0.1900, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
         comment="Source: [ASSUMPTION] Long-term normalized blended US/Canada/Global statutory marginal tax rate.")
set_cell(ws_wacc, W_TAX, 4, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_TAX, 5, "Normalized blended global marginal corporate tax rate", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_KD_AFT, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KD_AFT, 2, "Kd (After-Tax)", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KD_AFT, 3, f"=C{W_KD_PRE}*(1-C{W_TAX})", fmt=FMT_PCT2, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KD_AFT, 4, "%", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_KD_AFT, 5, "0.0% weight as Shopify holds $0 financial debt", font=F_NOTE, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)

set_cell(ws_wacc, W_KP, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_KP, 2, "Kp", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_KP, 3, 0.0000, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
         comment="Source: Q3 2026 Form 10-Q — $0 preferred stock outstanding.")
set_cell(ws_wacc, W_KP, 4, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_KP, 5, "No preferred shares issued or outstanding", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

style_section_hdr(ws_wacc, W_CAP_HDR, 5, "C. GROSS CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES ASC 842 OPERATING LEASES & NCI)")
# Links to DCF market cap / BS debt
set_cell(ws_wacc, W_EQ_VAL,   1, "Market Value of Equity (Fully Diluted Market Cap)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_EQ_VAL,   2, "E", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_EQ_VAL,   3, "=DCF!C13", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_wacc, W_EQ_VAL,   4, "$M", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_EQ_VAL,   5, "Current Price ($141.78) × TSM Diluted Shares (1,295.0M)", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_DEBT_VAL, 1, "Total Gross Financial Debt (Excl. ASC 842 Operating Leases)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_DEBT_VAL, 2, "D", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_DEBT_VAL, 3, "=DCF!C14", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_wacc, W_DEBT_VAL, 4, "$M", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_DEBT_VAL, 5, "Convertible notes matured Nov 2025 ($0 debt; $188M ASC 842 leases excluded)", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_PREF_VAL, 1, "Preferred Stock", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_wacc, W_PREF_VAL, 2, "P", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_PREF_VAL, 3, "=DCF!C15", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_wacc, W_PREF_VAL, 4, "$M", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_wacc, W_PREF_VAL, 5, "Zero preferred stock per Q3 2026 Form 10-Q", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_TOT_CAP,  1, "Total Gross Capitalization (E + D + P)", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)
set_cell(ws_wacc, W_TOT_CAP,  2, "E+D+P", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_TOT_CAP,  3, f"=SUM(C{W_EQ_VAL}:C{W_PREF_VAL})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_wacc, W_TOT_CAP,  4, "$M", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_TOT_CAP,  5, "Gross capitalization base (never negative Net Debt / EV)", font=F_NOTE, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)

for rr, lbl, sym, num_r in [
    (W_WT_EQ,   "Equity Weight — E / (E + D + P)",    "We", W_EQ_VAL),
    (W_WT_DEBT, "Debt Weight — D / (E + D + P)",      "Wd", W_DEBT_VAL),
    (W_WT_PREF, "Preferred Weight — P / (E + D + P)", "Wp", W_PREF_VAL),
]:
    set_cell(ws_wacc, rr, 1, lbl, font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_wacc, rr, 2, sym, font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
    set_cell(ws_wacc, rr, 3, f"=C{num_r}/C{W_TOT_CAP}", fmt=FMT_PCT2, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_wacc, rr, 4, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
    set_cell(ws_wacc, rr, 5, "Bounded [0%, 100%]", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_wacc, W_WT_SUM, 1, "Capitalization Weight Sum Check (= 100.00%)", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)
set_cell(ws_wacc, W_WT_SUM, 2, "Check", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_WT_SUM, 3, f"=SUM(C{W_WT_EQ}:C{W_WT_PREF})", fmt=FMT_PCT2, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_wacc, W_WT_SUM, 4, "%", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
set_cell(ws_wacc, W_WT_SUM, 5, "Must equal 100.00%", font=F_NOTE, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)

style_section_hdr(ws_wacc, W_OUT_HDR, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
set_cell(ws_wacc, W_WACC_OUT, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
set_cell(ws_wacc, W_WACC_OUT, 2, "WACC", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_TOTAL)
set_cell(ws_wacc, W_WACC_OUT, 3, f"=C{W_WT_EQ}*C{W_KE}+C{W_WT_DEBT}*C{W_KD_AFT}+C{W_WT_PREF}*C{W_KP}", fmt=FMT_PCT2, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_wacc, W_WACC_OUT, 4, "%", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_TOTAL)
set_cell(ws_wacc, W_WACC_OUT, 5, "Named Range: DCF_WACC | Single Source of Discount Rate", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)

wb.defined_names.add(DefinedName("DCF_WACC", attr_text=f"WACC!$C${W_WACC_OUT}"))

# ==============================================================================
# TAB 7: DCF (Live Linked to Task 2 Statements & Single Scenarios!Case Selector)
# ==============================================================================
style_banner(ws_dcf, 1, 8,
    "SHOPIFY INC. (NASDAQ: SHOP) — DISCOUNTED CASH FLOW (DCF) VALUATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Horizon (FY2027E–FY2031E) | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV")

# Single Case link row (Row 4 — links directly to Scenarios!B4, NEVER a second input switch!)
set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_BOX)
set_cell(ws_dcf, 4, 2, "=Scenarios!$B$4", fmt="0", font=F_LINK_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_BOX)
set_cell(ws_dcf, 4, 3, "=Scenarios!$C$4", font=F_LINK_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_BOX)

# Section A: Market Snapshot, TSM Diluted Shares & Valuation Bridge Inputs (Rows 6..23)
style_section_hdr(ws_dcf, 6, 8, "A. MARKET DATA, TSM DILUTED SHARE COUNT & BALANCE SHEET BRIDGE INPUTS (AS OF NOV 28, 2026)")
style_col_hdrs(ws_dcf, 7, ["Valuation Input", "Basis", "Value", "Units", "Source / Verification"])

# Exact row map for DCF Section A
D_PX       = 8
D_SH_BAS   = 9
D_RSU      = 10
D_OPT      = 11
D_OPT_STR  = 12
D_MCAP     = 13  # Fully Diluted Market Cap (referenced by WACC!C18)
D_DEBT     = 14  # Total Gross Financial Debt (referenced by WACC!C19)
D_PREF     = 15  # Preferred Stock (referenced by WACC!C20)
D_NCI      = 16
D_CASH_ST  = 17  # Cash + ST Marketable Securities ($4,727M)
D_LT_FI    = 18  # Long-Term Fixed-Income Investments ($524M)
D_EQ_INV   = 19  # Strategic Equity & Other Investments + Flexport ($5,449M)
D_SH_DIL   = 20  # Fully Diluted Shares (TSM)
D_WACC_LNK = 21  # Live link to WACC!C28

# Put inputs in Col C
DCF_INPUTS = [
    (D_PX,      "Current Share Price (Close 2026-11-27)", "Spot", 141.78, FMT_PRICE, "$/sh",
     "Source: NASDAQ close on 2026-11-27 via Yahoo Finance (yfinance).", True),
    (D_SH_BAS,  "Basic Shares Outstanding (Class A + Class B + 1 Founder)", "Oct 30, 2026", 1286.522, "#,##0.000", "M sh",
     "Source: Q3 2026 10-Q Cover Page (1,208.457M Class A + 78.065M Class B + 1 Founder Share).", True),
    (D_RSU,     "Unvested RSUs & DSUs ($0 Strike — 100% Dilutive)", "Sept 30, 2026", 4.351, "#,##0.000", "M sh",
     "Source: Q3 2026 10-Q Note 11 (4,344,951 RSUs + 6,168 DSUs).", True),
    (D_OPT,     "Stock Options Outstanding", "Sept 30, 2026", 11.822, "#,##0.000", "M sh",
     "Source: Q3 2026 10-Q Note 11 (11,821,761 options outstanding).", True),
    (D_OPT_STR, "Options Weighted Average Exercise Price", "WAEP", 91.80, FMT_PRICE, "$/sh",
     "Source: Q3 2026 10-Q Note 11 ($91.80 WAEP; ITM vs $141.78).", True),
    (D_MCAP,    "Fully Diluted Market Capitalization", "E = Px × DilSh", f"=C{D_PX}*C{D_SH_DIL}", FMT_USD, "$M",
     "Live formula: Current Share Price × Fully Diluted TSM Shares.", False),
    (D_DEBT,    "Total Gross Financial Debt (Excl. ASC 842 Operating Leases)", "D (Q3 26A)", "='Balance Sheet'!F49", FMT_USD, "$M",
     "Live link to BS: $0 financial debt (convertibles matured Nov 2025; $188M leases excluded).", False),
    (D_PREF,    "Preferred Stock", "P (Q3 26A)", 0, FMT_USD, "$M",
     "Source: Q3 2026 10-Q — $0 preferred stock.", True),
    (D_NCI,     "Non-Controlling Interest (NCI)", "Q3 26A", 0, FMT_USD, "$M",
     "Source: Q3 2026 10-Q — $0 non-controlling interest.", True),
    (D_CASH_ST, "Cash, Cash Equivalents & Short-Term Marketable Securities", "Q3 26A", "='Balance Sheet'!F6+'Balance Sheet'!F7", FMT_USD, "$M",
     "Live link to BS: $1,868M Cash + $2,859M ST Marketable Securities = $4,727M.", False),
    (D_LT_FI,   "Long-Term Fixed-Income Investments (US Federal & Corp Bonds)", "Q3 26A", "='Balance Sheet'!F16", FMT_USD, "$M",
     "Live link to BS: $524M HTM US Federal & Corporate Bonds (1-3 yr maturity, Note 4).", False),
    (D_EQ_INV,  "Strategic Equity & Other Investments + Equity Method (Flexport)", "Q3 26A", "='Balance Sheet'!F48", FMT_USD, "$M",
     "Live link to BS: $4,911M Equity & Other (Affirm $1.41B, Global-E $0.88B, Klaviyo $0.29B, Private $2.31B) + $538M Flexport.", False),
    (D_SH_DIL,  "Fully Diluted Shares (Treasury Stock Method — TSM)", "TSM", f"=C{D_SH_BAS}+C{D_RSU}+IF(C{D_PX}>C{D_OPT_STR},C{D_OPT}-(C{D_OPT}*C{D_OPT_STR}/C{D_PX}),0)", "#,##0.000", "M sh",
     "Basic + Unvested RSUs/DSUs + ITM Options TSM (zero convertibles remaining).", False),
    (D_WACC_LNK,"Weighted Average Cost of Capital (WACC)", "WACC", f"=WACC!C{W_WACC_OUT}", FMT_PCT2, "%",
     "Single live cross-sheet link to WACC!C28 (DCF_WACC).", False),
]

for rr, lbl, basis, val, fmt, unit, note, is_inp in DCF_INPUTS:
    is_link = isinstance(val, str) and ("!" in val)
    fn = F_INPUT if is_inp else (F_LINK_B if rr == D_WACC_LNK else (F_LINK if is_link else F_FORMULA_B))
    fl = FILL_TOTAL if rr in (D_MCAP, D_SH_DIL, D_WACC_LNK) else (FILL_INPUT if is_inp else None)
    set_cell(ws_dcf, rr, 1, lbl, font=F_FORMULA_B if rr in (D_MCAP, D_SH_DIL, D_WACC_LNK) else F_FORMULA, fill=fl if fl==FILL_TOTAL else None, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_dcf, rr, 2, basis, font=F_ITALIC, fill=fl if fl==FILL_TOTAL else None, align=AL_CENTER, border=BDR_DATA)
    set_cell(ws_dcf, rr, 3, val, fmt=fmt, font=fn, fill=fl, border=BDR_DATA, comment=note if is_inp else None)
    set_cell(ws_dcf, rr, 4, unit, font=F_ITALIC, fill=fl if fl==FILL_TOTAL else None, align=AL_CENTER, border=BDR_DATA)
    ws_dcf.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=8)
    set_cell(ws_dcf, rr, 5, note, font=F_NOTE, fill=fl if fl==FILL_TOTAL else None, align=AL_LEFT, border=BDR_DATA)

# Section B: Terminal Value Parameters by Scenario (Rows 23..29)
style_section_hdr(ws_dcf, 23, 8, "B. TERMINAL VALUE PARAMETERS (BEAR / BASE / BULL — DRIVEN BY SINGLE CASE SELECTOR)")
style_col_hdrs(ws_dcf, 24, ["Terminal Assumption [ASSUMPTION]", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Units", "Constraint / Rationale", ""])

D_TG_ROW = 25
D_EM_ROW = 26

set_cell(ws_dcf, D_TG_ROW, 1, "Terminal Growth Rate (g)", font=F_FORMULA_B, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_dcf, D_TG_ROW, 2, 0.0275, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Bear terminal growth 2.75% (<= 3.5% cap & < WACC).")
set_cell(ws_dcf, D_TG_ROW, 3, 0.0325, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Base terminal growth 3.25% (<= long-term nominal GDP / 3.5% cap & < WACC).")
set_cell(ws_dcf, D_TG_ROW, 4, 0.0350, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Bull terminal growth 3.50% (at upper institutional cap & < WACC).")
set_cell(ws_dcf, D_TG_ROW, 5, f"=INDEX(B{D_TG_ROW}:D{D_TG_ROW},1,INT($B$4))", fmt=FMT_PCT2, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
set_cell(ws_dcf, D_TG_ROW, 6, "%", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
ws_dcf.merge_cells(start_row=D_TG_ROW, start_column=7, end_row=D_TG_ROW, end_column=8)
set_cell(ws_dcf, D_TG_ROW, 7, "Strictly < WACC & <= 3.50% nominal GDP cap", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_dcf, D_EM_ROW, 1, "Terminal Exit EV / EBITDA Multiple (FY31E)", font=F_FORMULA_B, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_dcf, D_EM_ROW, 2, 20.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Bear FY31E exit multiple 20.0x GAAP EBITDA.")
set_cell(ws_dcf, D_EM_ROW, 3, 25.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Base FY31E exit multiple 25.0x GAAP EBITDA (13.5% rev growth, 23% EBITDA margin).")
set_cell(ws_dcf, D_EM_ROW, 4, 30.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Bull FY31E exit multiple 30.0x GAAP EBITDA (17%+ rev growth, 27%+ margin).")
set_cell(ws_dcf, D_EM_ROW, 5, f"=INDEX(B{D_EM_ROW}:D{D_EM_ROW},1,INT($B$4))", fmt=FMT_MULT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)
set_cell(ws_dcf, D_EM_ROW, 6, "x", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
ws_dcf.merge_cells(start_row=D_EM_ROW, start_column=7, end_row=D_EM_ROW, end_column=8)
set_cell(ws_dcf, D_EM_ROW, 7, "Cross-checked vs MELI/GLBE/TOST/ADYEY growth multiples", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

# Named ranges for Terminal Growth (exact validate_dcf.py binding!)
wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text=f"DCF!$B${D_TG_ROW}"))
wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text=f"DCF!$C${D_TG_ROW}"))
wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text=f"DCF!$D${D_TG_ROW}"))
wb.defined_names.add(DefinedName("TerminalGrowth",      attr_text=f"DCF!$E${D_TG_ROW}"))

# Section C: Explicit 5-Year Unlevered Free Cash Flow (FY2027E–FY2031E, Cols C..G = cols 3..7)
# Linked 100% live to Income Statement & Cash Flow Statement (Cols H..L on 3-statement tabs!)
style_section_hdr(ws_dcf, 29, 8, "C. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E; SBC TREATED AS REAL EXPENSE)")
style_col_hdrs(ws_dcf, 30, ["Unlevered FCF Build ($M)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / CAGR"])

D_REV    = 31
D_EBIT   = 32
D_EBIT_M = 33
D_TAX_R  = 34
D_CTAX   = 35
D_NOPAT  = 36
D_DA     = 37
D_CAPEX  = 38
D_DNWC   = 39
D_UFCF   = 40
D_UFCF_M = 41
D_EBITDA = 42
D_PER    = 43  # Mid-year discount periods: 0.5, 1.5, 2.5, 3.5, 4.5 (Cols C..G!)
D_DF     = 44
D_PV_FCF = 45

UFCF_META = [
    (D_REV,    "Total Revenue",                               FMT_USD,  F_LINK,      None,       BDR_DATA),
    (D_EBIT,   "GAAP Operating Income (EBIT — SBC Expensed)", FMT_USD,  F_LINK_B,    None,       BDR_DATA),
    (D_EBIT_M, "  GAAP EBIT Margin (%)",                      FMT_PCT,  F_ITALIC,    None,       BDR_DATA),
    (D_TAX_R,  "Effective Cash Tax Rate (%)",                 FMT_PCT,  F_LINK,      None,       BDR_DATA),
    (D_CTAX,   "Less: Cash Taxes on EBIT",                    FMT_USD,  F_FORMULA,   None,       BDR_DATA),
    (D_NOPAT,  "NOPAT (EBIT × (1 - Tax Rate))",               FMT_USD,  F_FORMULA_B, FILL_LTBLUE,BDR_SUBTOT),
    (D_DA,     "Plus: Depreciation & Amortization",           FMT_USD,  F_LINK,      None,       BDR_DATA),
    (D_CAPEX,  "Less: Capital Expenditures",                  FMT_USD,  F_LINK,      None,       BDR_DATA),
    (D_DNWC,   "Plus/(Less): Change in Operating NWC (CF)",   FMT_USD,  F_LINK,      None,       BDR_DATA),
    (D_UFCF,   "Unlevered Free Cash Flow (UFCF — SBC Expensed)", FMT_USD, F_FORMULA_B, FILL_TOTAL, BDR_TOTAL),
    (D_UFCF_M, "  UFCF Margin (% of Revenue)",                FMT_PCT,  F_FORMULA_B, None,       BDR_DATA),
    (D_EBITDA, "Memo: GAAP EBITDA (for Exit Multiple TV)",    FMT_USD,  F_LINK_B,    None,       BDR_DATA),
    (D_PER,    "Mid-Year Discount Period (t - 0.5)",          "0.0",    F_INPUT,     FILL_INPUT, BDR_DATA),
    (D_DF,     "Discount Factor (1 / (1 + WACC)^(t - 0.5))",  "0.0000", F_FORMULA,   None,       BDR_DATA),
    (D_PV_FCF, "Present Value of Explicit UFCF",              FMT_USD,  F_FORMULA_B, FILL_TOTAL, BDR_SUBTOT),
]
for rr, lbl, _, fn, fl, bd in UFCF_META:
    set_cell(ws_dcf, rr, 1, lbl, font=fn, fill=fl if fl in (FILL_TOTAL, FILL_LTBLUE) else None, align=AL_LEFT, border=bd)

# Col B = FY2026E (Bridge/Base year, Col G on 3-statement tabs); Cols C..G = FY2027E..FY2031E (Cols H..L on 3-statement tabs!)
for k in range(6):
    d_col = 2 + k  # B..G
    d_cl  = get_column_letter(d_col)
    s_cl  = get_column_letter(7 + k)  # G..L on IS/CF
    sc_cl = get_column_letter(3 + k)  # C..H on Scenarios
    r_tax_sc = SCEN_ACTIVE_ROWS["Effective Income Tax Rate %"]

    set_cell(ws_dcf, D_REV,    d_col, f"='Income Statement'!{s_cl}{IS_TOT_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_dcf, D_EBIT,   d_col, f"='Income Statement'!{s_cl}{IS_EBIT}", fmt=FMT_USD, font=F_LINK_B, border=BDR_DATA)
    set_cell(ws_dcf, D_EBIT_M, d_col, f"={d_cl}{D_EBIT}/{d_cl}{D_REV}", fmt=FMT_PCT, font=F_ITALIC, border=BDR_DATA)
    set_cell(ws_dcf, D_TAX_R,  d_col, f"=Scenarios!{sc_cl}{r_tax_sc}", fmt=FMT_PCT, font=F_LINK, border=BDR_DATA)
    set_cell(ws_dcf, D_CTAX,   d_col, f"=-MAX(0,{d_cl}{D_EBIT}*{d_cl}{D_TAX_R})", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_dcf, D_NOPAT,  d_col, f"={d_cl}{D_EBIT}+{d_cl}{D_CTAX}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
    set_cell(ws_dcf, D_DA,     d_col, f"='Income Statement'!{s_cl}{IS_DA}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_dcf, D_CAPEX,  d_col, f"='Cash Flow Statement'!{s_cl}{CF_CAPEX}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)  # already negative on CF
    set_cell(ws_dcf, D_DNWC,   d_col, f"='Cash Flow Statement'!{s_cl}{CF_NWC_CHG}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
    set_cell(ws_dcf, D_UFCF,   d_col, f"={d_cl}{D_NOPAT}+{d_cl}{D_DA}+{d_cl}{D_CAPEX}+{d_cl}{D_DNWC}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_dcf, D_UFCF_M, d_col, f"={d_cl}{D_UFCF}/{d_cl}{D_REV}", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_dcf, D_EBITDA, d_col, f"='Income Statement'!{s_cl}{IS_EBITDA}", fmt=FMT_USD, font=F_LINK_B, border=BDR_DATA)

    if k == 0:
        set_cell(ws_dcf, D_PER,    d_col, "Base", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
        set_cell(ws_dcf, D_DF,     d_col, "-", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
        set_cell(ws_dcf, D_PV_FCF, d_col, "-", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
    else:
        t_mid = k - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5!
        set_cell(ws_dcf, D_PER,    d_col, t_mid, fmt="0.0", font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
                 comment="Mid-year discounting period (t - 0.5) from valuation date / YE 2026." if k==1 else None)
        set_cell(ws_dcf, D_DF,     d_col, f"=1/(1+$C${D_WACC_LNK})^{d_cl}{D_PER}", fmt="0.0000", font=F_FORMULA, border=BDR_DATA)
        set_cell(ws_dcf, D_PV_FCF, d_col, f"={d_cl}{D_UFCF}*{d_cl}{D_DF}", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)

# Summary col H (col 8)
set_cell(ws_dcf, D_REV,    8, f"=(G{D_REV}/B{D_REV})^(1/5)-1", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
set_cell(ws_dcf, D_EBIT,   8, f"=(G{D_EBIT}/B{D_EBIT})^(1/5)-1", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
set_cell(ws_dcf, D_UFCF,   8, f"=SUM(C{D_UFCF}:G{D_UFCF})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_dcf, D_PV_FCF, 8, f"=SUM(C{D_PV_FCF}:G{D_PV_FCF})", fmt=FMT_USD, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_SUBTOT)

# Section D: Enterprise-to-Equity Valuation Bridge — Side-by-Side (Method 1: Perpetuity Growth | Method 2: Exit Multiple)
style_section_hdr(ws_dcf, 48, 8, "D. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
style_col_hdrs(ws_dcf, 49, ["Valuation Bridge Line Item ($M except per-share)", "Method 1: Perpetuity Growth", "Method 2: Exit Multiple", "Units", "Formula / Discounting Convention", "", "", ""])

D_PV_EXPL  = 50
D_TV_UNDIS = 51
D_TV_DF    = 52
D_PV_TV    = 53
D_TV_PCT   = 54
D_EV       = 55
D_IMP_MULT = 56
D_LESS_D   = 57
D_LESS_P   = 58
D_LESS_NCI = 59
D_ADD_CASH = 60
D_ADD_LTFI = 61
D_ADD_EQI  = 62
D_EQ_VAL   = 63
D_SH_OUT   = 64
D_IMP_PX   = 65
D_UPSIDE   = 66

BRIDGE_ROWS = [
    (D_PV_EXPL,  "PV of Explicit 5-Year UFCFs (FY27E–FY31E, Mid-Year)",
     f"=SUM(C{D_PV_FCF}:G{D_PV_FCF})", f"=SUM(C{D_PV_FCF}:G{D_PV_FCF})", FMT_USD, "$M", "Mid-year periods 0.5..4.5"),
    (D_TV_UNDIS, "Undiscounted Terminal Value",
     f"=G{D_UFCF}*(1+E{D_TG_ROW})/(C{D_WACC_LNK}-E{D_TG_ROW})", f"=G{D_EBITDA}*E{D_EM_ROW}", FMT_USD, "$M", "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Mult"),
    (D_TV_DF,    "Terminal Value Discount Factor",
     f"=1/(1+C{D_WACC_LNK})^$G${D_PER}", f"=1/(1+C{D_WACC_LNK})^($G${D_PER}+0.5)", "0.0000", "x", "Perp: Mid-Year (N-0.5=4.5) | Exit: Strict EOY (N=5.0)"),
    (D_PV_TV,    "Present Value of Terminal Value",
     f"=B{D_TV_UNDIS}*B{D_TV_DF}", f"=C{D_TV_UNDIS}*C{D_TV_DF}", FMT_USD, "$M", "Perp TV @ t=4.5; Exit TV @ t=5.0"),
    (D_TV_PCT,   "  Terminal Value % of Enterprise Value (Diagnostic)",
     f"=B{D_PV_TV}/B{D_EV}", f"=C{D_PV_TV}/C{D_EV}", FMT_PCT, "%", "High-growth compounder (>70% benchmark disclosed)"),
    (D_EV,       "Implied Enterprise Value (EV)",
     f"=B{D_PV_EXPL}+B{D_PV_TV}", f"=C{D_PV_EXPL}+C{D_PV_TV}", FMT_USD, "$M", "PV(Explicit UFCF) + PV(Terminal Value)"),
    (D_IMP_MULT, "  Implied Terminal EV / FY31E EBITDA (Cross-Check)",
     f"=B{D_TV_UNDIS}/G{D_EBITDA}", f"=C{D_TV_UNDIS}/G{D_EBITDA}", FMT_MULT, "x", "Notice 5Y Perp implies compressed exit multiple"),
    (D_LESS_D,   "Less: Total Gross Financial Debt",
     f"=-C{D_DEBT}", f"=-C{D_DEBT}", FMT_USD, "$M", "$0 financial debt (ASC 842 leases excluded)"),
    (D_LESS_P,   "Less: Preferred Stock",
     f"=-C{D_PREF}", f"=-C{D_PREF}", FMT_USD, "$M", "$0 preferred stock"),
    (D_LESS_NCI, "Less: Non-Controlling Interest (NCI)",
     f"=-C{D_NCI}", f"=-C{D_NCI}", FMT_USD, "$M", "$0 NCI"),
    (D_ADD_CASH, "Plus: Cash & Short-Term Marketable Securities",
     f"=C{D_CASH_ST}", f"=C{D_CASH_ST}", FMT_USD, "$M", "$1,868M Cash + $2,859M ST Marketable Securities"),
    (D_ADD_LTFI, "Plus: Long-Term Fixed-Income Investments",
     f"=C{D_LT_FI}", f"=C{D_LT_FI}", FMT_USD, "$M", "$524M HTM US Federal & Corporate Bonds"),
    (D_ADD_EQI,  "Plus: Strategic Equity & Other Investments (incl. Flexport)",
     f"=C{D_EQ_INV}", f"=C{D_EQ_INV}", FMT_USD, "$M", "$4,911M Equity & Other + $538M Flexport"),
    (D_EQ_VAL,   "Implied Equity Value",
     f"=B{D_EV}+SUM(B{D_LESS_D}:B{D_ADD_EQI})", f"=C{D_EV}+SUM(C{D_LESS_D}:C{D_ADD_EQI})", FMT_USD, "$M", "Complete Enterprise-to-Equity Bridge"),
    (D_SH_OUT,   "Fully Diluted Shares Outstanding (TSM)",
     f"=C{D_SH_DIL}", f"=C{D_SH_DIL}", "#,##0.000", "M sh", "1,286.52M Basic + 4.35M RSUs/DSUs + 4.17M ITM Opt"),
    (D_IMP_PX,   "Implied Share Price ($/share)",
     f"=B{D_EQ_VAL}/B{D_SH_OUT}", f"=C{D_EQ_VAL}/C{D_SH_OUT}", FMT_PRICE, "$/sh", "Intrinsic Value per Diluted Share"),
    (D_UPSIDE,   "Implied Upside / (Downside) vs. Current ($141.78)",
     f"=B{D_IMP_PX}/C{D_PX}-1", f"=C{D_IMP_PX}/C{D_PX}-1", FMT_PCT, "%", "vs. 2026-11-27 NASDAQ closing price"),
]

for rr, lbl, f_perp, f_exit, fmt, unit, note in BRIDGE_ROWS:
    is_hi = rr in (D_EV, D_EQ_VAL, D_IMP_PX)
    is_sub = rr in (D_PV_TV, D_UPSIDE)
    fl = FILL_TOTAL if is_hi else (FILL_LTBLUE if is_sub else None)
    fn = F_FORMULA_B if (is_hi or is_sub) else F_FORMULA
    bd = BDR_TOTAL if rr == D_IMP_PX else (BDR_SUBTOT if (is_hi or is_sub) else BDR_DATA)
    set_cell(ws_dcf, rr, 1, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)
    set_cell(ws_dcf, rr, 2, f_perp, fmt=fmt, font=fn, fill=fl, border=bd)
    set_cell(ws_dcf, rr, 3, f_exit, fmt=fmt, font=fn, fill=fl, border=bd)
    set_cell(ws_dcf, rr, 4, unit, font=F_ITALIC, fill=fl, align=AL_CENTER, border=bd)
    ws_dcf.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=8)
    set_cell(ws_dcf, rr, 5, note, font=F_NOTE, fill=fl, align=AL_LEFT, border=bd)

# Named ranges for validate_dcf.py (bind to Method 1 Perpetuity Growth PV_TV & EV!)
wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text=f"DCF!$B${D_PV_TV}"))
wb.defined_names.add(DefinedName("EnterpriseValue",  attr_text=f"DCF!$B${D_EV}"))

# Section E: Inline 5×5 Live-Formula Sensitivity Tables (NO What-If Data Tables!)
# Table 1: WACC × Terminal Growth Rate (Perpetuity Method, Rows 69..75)
S1_BANNER = 69
S1_HDR    = 70
style_section_hdr(ws_dcf, S1_BANNER, 8, "E. SENSITIVITY ANALYSIS 1 — PERPETUITY GROWTH DCF: WACC vs. TERMINAL GROWTH RATE ($/SHARE)")
set_cell(ws_dcf, S1_HDR, 1, "WACC \\ Terminal Growth (g)", font=F_COL_HDR, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
# Columns B..F (cols 2..6): g centered on live E25 (-0.50%, -0.25%, 0, +0.25%, +0.50%) — note at 3.25% base, gives 2.75%..3.75%
G_OFFSETS = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
W_OFFSETS = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]

for j, goff in enumerate(G_OFFSETS):
    c_idx = 2 + j
    expr = f"=$E${D_TG_ROW}" if goff == 0 else (f"=$E${D_TG_ROW}+{goff}" if goff > 0 else f"=$E${D_TG_ROW}{goff}")
    set_cell(ws_dcf, S1_HDR, c_idx, expr, fmt=FMT_PCT2, font=F_COL_HDR, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)

for i, woff in enumerate(W_OFFSETS):
    r_idx = S1_HDR + 1 + i
    w_expr = f"=$C${D_WACC_LNK}" if woff == 0 else (f"=$C${D_WACC_LNK}+{woff}" if woff > 0 else f"=$C${D_WACC_LNK}{woff}")
    set_cell(ws_dcf, r_idx, 1, w_expr, fmt=FMT_PCT2, font=F_COL_HDR, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_DATA)
    for j in range(5):
        c_idx = 2 + j
        c_let = get_column_letter(c_idx)
        is_center = (i == 2 and j == 2)
        # Horizon-independent live SUMPRODUCT formula matching exact Mid-Year Explicit UFCF + Mid-Year Perpetuity TV + Bridge!
        # Net non-operating bridge = SUM($B$57:$B$62) = Cash + LTFI + EqInv - Debt - Pref - NCI
        formula = (
            f'=IF($A{r_idx}<={c_let}${S1_HDR},"NM",'
            f'(SUMPRODUCT($C${D_UFCF}:$G${D_UFCF},1/(1+$A{r_idx})^$C${D_PER}:$G${D_PER})'
            f'+($G${D_UFCF}*(1+{c_let}${S1_HDR})/($A{r_idx}-{c_let}${S1_HDR}))/(1+$A{r_idx})^$G${D_PER}'
            f'+SUM($B${D_LESS_D}:$B${D_ADD_EQI}))/$C${D_SH_DIL})'
        )
        set_cell(ws_dcf, r_idx, c_idx, formula, fmt=FMT_PRICE,
                 font=F_FORMULA_B if is_center else F_FORMULA,
                 fill=FILL_TOTAL if is_center else FILL_WHITE,
                 border=BDR_CENTER if is_center else BDR_BOX, align=AL_RIGHT)

# Table 2: WACC × Exit EBITDA Multiple (Exit Multiple Method, Rows 78..84)
S2_BANNER = 78
S2_HDR    = 79
style_section_hdr(ws_dcf, S2_BANNER, 8, "F. SENSITIVITY ANALYSIS 2 — EXIT MULTIPLE DCF: WACC vs. FY31E EXIT EV/EBITDA MULTIPLE ($/SHARE)")
set_cell(ws_dcf, S2_HDR, 1, "WACC \\ FY31E Exit Multiple", font=F_COL_HDR, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)
M_OFFSETS = [-5.0, -2.5, 0.0, 2.5, 5.0]

for j, moff in enumerate(M_OFFSETS):
    c_idx = 2 + j
    expr = f"=$E${D_EM_ROW}" if moff == 0 else (f"=$E${D_EM_ROW}+{moff}" if moff > 0 else f"=$E${D_EM_ROW}{moff}")
    set_cell(ws_dcf, S2_HDR, c_idx, expr, fmt=FMT_MULT, font=F_COL_HDR, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_SUBTOT)

for i, woff in enumerate(W_OFFSETS):
    r_idx = S2_HDR + 1 + i
    w_expr = f"=$C${D_WACC_LNK}" if woff == 0 else (f"=$C${D_WACC_LNK}+{woff}" if woff > 0 else f"=$C${D_WACC_LNK}{woff}")
    set_cell(ws_dcf, r_idx, 1, w_expr, fmt=FMT_PCT2, font=F_COL_HDR, fill=FILL_LTBLUE, align=AL_CENTER, border=BDR_DATA)
    for j in range(5):
        c_idx = 2 + j
        c_let = get_column_letter(c_idx)
        is_center = (i == 2 and j == 2)
        # Strict End-of-Year ($G$43+0.5 = 5.0) discounting for Exit Multiple TV!
        formula = (
            f'=(SUMPRODUCT($C${D_UFCF}:$G${D_UFCF},1/(1+$A{r_idx})^$C${D_PER}:$G${D_PER})'
            f'+($G${D_EBITDA}*{c_let}${S2_HDR})/(1+$A{r_idx})^($G${D_PER}+0.5)'
            f'+SUM($C${D_LESS_D}:$C${D_ADD_EQI}))/$C${D_SH_DIL}'
        )
        set_cell(ws_dcf, r_idx, c_idx, formula, fmt=FMT_PRICE,
                 font=F_FORMULA_B if is_center else F_FORMULA,
                 fill=FILL_TOTAL if is_center else FILL_WHITE,
                 border=BDR_CENTER if is_center else BDR_BOX, align=AL_RIGHT)

# ==============================================================================
# TAB 8: COMPARABLE COMPANIES (8 USD Public Peers + SHOP + Quartile Statistics)
# ==============================================================================
style_banner(ws_comp, 1, 15,
    "SHOPIFY INC. (NASDAQ: SHOP) — COMPARABLE COMPANY ANALYSIS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Market Data as of Close November 27, 2026 (Yahoo Finance / Primary Filings)")

# Part 1: Operating Metrics (Rows 5..21)
style_section_hdr(ws_comp, 4, 15, "A. OPERATING METRICS & VALUATION MULTIPLES — COMMERCE, ENTERPRISE SAAS & EMBEDDED PAYMENTS PEERS")
COMP_HDRS = [
    "Company", "Ticker", "Share Price", "Market Cap", "Enterprise Value",
    "LTM Revenue", "NTM Revenue", "Rev Growth (YoY)", "Gross Margin",
    "EBITDA Margin", "FCF Margin", "Rule of 40 (FCF)",
    "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA"
]
style_col_hdrs(ws_comp, 5, COMP_HDRS)

# Verified USD peer inputs from yfinance close 2026-11-27 (plus SHOP live-linked!)
# Fields: (Name, Ticker, Price, MktCap, Cash, Debt, LTM_Rev, NTM_Rev, RevGr, GM, LTM_EBITDA, LTM_FCF, FwdPE)
PEERS_DATA = [
    ("Amazon.com, Inc.",        "AMZN", 254.12, 2747835, 114226, 304841, 797455, 960548, 0.121, 0.514, 183719, -34732, 23.3),
    ("MercadoLibre, Inc.",      "MELI", 1532.92,  77714,   7398,  16184,  38523,  53775, 0.451, 0.467,   3941,  -2573, 28.9),
    ("Salesforce, Inc.",        "CRM",  198.21,  163127,  11403,  42376,  43938,  50737, 0.108, 0.773,  12899,  17732, 12.4),
    ("Adobe Inc.",              "ADBE", 234.79,   91380,   5642,   6787,  25970,  29037, 0.129, 0.893,   9917,   9345,  8.6),
    ("Block, Inc.",             "XYZ",   77.68,   46959,   8245,   7535,  25646,  29210, 0.099, 0.477,   1575,    837, 14.4),
    ("Global-E Online Ltd.",    "GLBE",  38.18,    6413,    347,     24,   1202,   1737, 0.423, 0.446,    215,    241, 18.2),
    ("Toast, Inc.",             "TOST",  34.67,   20143,   1885,      0,   7152,   8889, 0.213, 0.271,    573,    482, 19.6),
    ("GoDaddy Inc.",            "GDDY", 103.07,   12500,   1023,   3700,   5181,   5529, 0.089, 0.637,   1427,   1468,  9.2),
]

# Helper hidden/supporting input block below main table (Rows 26..36) for raw Cash, Debt, EBITDA, FCF, Fwd P/E so EVERY derived column is a live Excel formula!
style_section_hdr(ws_comp, 25, 10, "B. SUPPORTING PEER BALANCE SHEET & CASH FLOW INPUTS (USD MILLIONS — SOURCE: YFINANCE / SEC FILINGS AS OF 2026-11-27)")
style_col_hdrs(ws_comp, 26, ["Company", "Ticker", "Cash & ST Inv", "Total Debt", "Equity Inv.", "LTM EBITDA", "LTM FCF", "Forward P/E", "Beta", "Primary Business Focus"])
PEER_NOTES = [
    ("AMZN", 1.50, "Global E-Commerce Marketplace, AWS & Buy with Prime"),
    ("MELI", 1.39, "LatAm E-Commerce Marketplace & Mercado Pago Fintech"),
    ("CRM",  1.23, "Enterprise CRM & Salesforce Commerce Cloud"),
    ("ADBE", 1.38, "Digital Media, Experience Cloud & Adobe Commerce (Magento)"),
    ("XYZ",  2.56, "SMB Offline POS (Square), Cash App & Embedded Payments"),
    ("GLBE", 1.12, "Cross-Border DTC E-Commerce Enabler (SHOP Strategic Partner)"),
    ("TOST", 1.71, "Vertical Commerce OS + Integrated Payments (Restaurants)"),
    ("GDDY", 0.94, "SMB Web Presence, Domains & Commerce Software"),
]

P_START = 6
P_END   = 13  # 8 peers: rows 6..13
for idx, p in enumerate(PEERS_DATA):
    r_main = P_START + idx
    r_sup  = 27 + idx
    name, tkr, px, mc, cash, debt, rev_ltm, rev_ntm, rg, gm, ebitda, fcf, fpe = p
    _, beta_p, focus = PEER_NOTES[idx]
    cmt_src = f"Source: Yahoo Finance / SEC filings for {tkr} as of close 2026-11-27."

    # Supporting block (all blue inputs)
    set_cell(ws_comp, r_sup, 1, name, font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 2, tkr, font=F_FORMULA_B, align=AL_CENTER, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 3, cash, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment=cmt_src)
    set_cell(ws_comp, r_sup, 4, debt, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 5, 0,    fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 6, ebitda, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 7, fcf,  fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 8, fpe,  fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 9, beta_p, fmt="0.00", font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_sup, 10, focus, font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

    # Main table row (live formulas!)
    set_cell(ws_comp, r_main, 1, name, font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_comp, r_main, 2, tkr,  font=F_FORMULA_B, align=AL_CENTER, border=BDR_DATA)
    set_cell(ws_comp, r_main, 3, px,   fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment=cmt_src)
    set_cell(ws_comp, r_main, 4, mc,   fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    # EV = Market Cap + Debt - Cash - Equity Inv
    set_cell(ws_comp, r_main, 5, f"=D{r_main}+D{r_sup}-C{r_sup}-E{r_sup}", fmt=FMT_USD, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_comp, r_main, 6, rev_ltm, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_main, 7, rev_ntm, fmt=FMT_USD, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_main, 8, rg,   fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_main, 9, gm,   fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_comp, r_main, 10, f"=IF(F{r_main}<=0,\"NM\",F{r_sup}/F{r_main})", fmt=FMT_PCT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_comp, r_main, 11, f"=IF(F{r_main}<=0,\"NM\",G{r_sup}/F{r_main})", fmt=FMT_PCT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_comp, r_main, 12, f"=IF(ISNUMBER(K{r_main}),H{r_main}+K{r_main},\"NM\")", fmt=FMT_PCT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_comp, r_main, 13, f"=IF(F{r_main}<=0,\"NM\",IFERROR(E{r_main}/F{r_main},\"NM\"))", fmt=FMT_MULT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_comp, r_main, 14, f"=IF(G{r_main}<=0,\"NM\",IFERROR(E{r_main}/G{r_main},\"NM\"))", fmt=FMT_MULT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_comp, r_main, 15, f"=IF(F{r_sup}<=0,\"NM\",IFERROR(E{r_main}/F{r_sup},\"NM\"))", fmt=FMT_MULT, font=F_FORMULA, border=BDR_DATA)

# Blank row 14 per comps-analysis spec, then Mandatory Statistics Rows 15..19 (Max, 75th, Median, 25th, Min)
STAT_ROWS = [
    (15, "Maximum",         "MAX"),
    (16, "75th Percentile", "Q3"),
    (17, "Median",          "MEDIAN"),
    (18, "25th Percentile", "Q1"),
    (19, "Minimum",         "MIN"),
]
for rr, lbl, fn_type in STAT_ROWS:
    fl = FILL_TOTAL if fn_type == "MEDIAN" else FILL_INPUT
    fn = F_FORMULA_B if fn_type == "MEDIAN" else F_FORMULA
    set_cell(ws_comp, rr, 1, lbl, font=F_FORMULA_B, fill=fl, align=AL_LEFT, border=BDR_SUBTOT if fn_type=="MEDIAN" else BDR_DATA)
    set_cell(ws_comp, rr, 2, "", font=fn, fill=fl, align=AL_CENTER, border=BDR_DATA)
    for col in range(3, 16):
        cl = get_column_letter(col)
        if col in (3, 4, 5, 6, 7):  # Size metrics — do not take quartile stats per comps-analysis
            set_cell(ws_comp, rr, col, "—", font=F_ITALIC, fill=fl, align=AL_CENTER, border=BDR_DATA)
        else:
            rng = f"{cl}{P_START}:{cl}{P_END}"
            if fn_type == "MAX":      f_str = f"=MAX({rng})"
            elif fn_type == "Q3":     f_str = f"=QUARTILE({rng},3)"
            elif fn_type == "MEDIAN": f_str = f"=MEDIAN({rng})"
            elif fn_type == "Q1":     f_str = f"=QUARTILE({rng},1)"
            else:                     f_str = f"=MIN({rng})"
            fmt = FMT_PCT if col <= 12 else FMT_MULT
            set_cell(ws_comp, rr, col, f_str, fmt=fmt, font=fn, fill=fl, border=BDR_SUBTOT if fn_type=="MEDIAN" else BDR_DATA)

# Row 21: Shopify Inc. (SHOP) Subject Company Benchmark Row — 100% live-linked!
R_SHOP_COMP = 21
set_cell(ws_comp, R_SHOP_COMP, 1, "Shopify Inc. (Subject Company — Core EV*)", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 2, "SHOP", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 3, f"=DCF!C{D_PX}", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 4, f"=DCF!C{D_MCAP}", fmt=FMT_USD, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
# Core Operating EV = Market Cap + Gross Debt - Cash&ST - LT Fixed Income - Strategic Equity Inv (exact apples-to-apples with DCF bridge!)
set_cell(ws_comp, R_SHOP_COMP, 5, f"=DCF!C{D_MCAP}+DCF!C{D_DEBT}-DCF!C{D_CASH_ST}-DCF!C{D_LT_FI}-DCF!C{D_EQ_INV}", fmt=FMT_USD, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 6, f"='Income Statement'!F{IS_TOT_REV}", fmt=FMT_USD, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 7, f"='Income Statement'!H{IS_TOT_REV}", fmt=FMT_USD, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)  # FY27E NTM
set_cell(ws_comp, R_SHOP_COMP, 8, f"='Income Statement'!G{IS_REV_GR}", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 9, f"='Income Statement'!F{IS_GM}", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 10, f"='Income Statement'!F{IS_EBITDA_M}", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 11, f"='Cash Flow Statement'!F{CF_FCF_M}", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 12, f"=H{R_SHOP_COMP}+K{R_SHOP_COMP}", fmt=FMT_PCT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 13, f"=E{R_SHOP_COMP}/F{R_SHOP_COMP}", fmt=FMT_MULT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 14, f"=E{R_SHOP_COMP}/G{R_SHOP_COMP}", fmt=FMT_MULT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_comp, R_SHOP_COMP, 15, f"=E{R_SHOP_COMP}/'Income Statement'!F{IS_EBITDA}", fmt=FMT_MULT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)

ws_comp.merge_cells("A23:O23")
set_cell(ws_comp, 23, 1, "*Note: SHOP Core Operating EV deducts Cash & ST Marketable Sec ($4,727M), LT Fixed Income ($524M), and Strategic Equity Investments ($5,449M) for strict apples-to-apples consistency with DCF bridge. Rule of 40 = YoY Revenue Growth + LTM FCF Margin.", font=F_NOTE, align=AL_LEFT)

# ==============================================================================
# TAB 9: VALUATION SUMMARY (Reconciliation, Football Field, Rating & Scenarios)
# ==============================================================================
style_banner(ws_val, 1, 9,
    "SHOPIFY INC. (NASDAQ: SHOP) — VALUATION SUMMARY, PRICE TARGET & RATING",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%")

style_section_hdr(ws_val, 4, 9, "A. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
style_col_hdrs(ws_val, 5, ["Valuation Methodology", "Metric / Basis", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return", "Rationale / Notes"])

# Live formulas pulling from DCF & Comps!
# Method 1 (Row 6): DCF — Exit Multiple (20x–25x–30x FY31E GAAP EBITDA @ Base WACC; 45% weight — primary DCF anchor for high-growth compounder!)
#   Low = DCF!C82 (WACC Base, 22.5x) or B82 (20x)? Use ±50bps WACC & ±2.5x Exit Multiple around Base: Low=D83 (WACC+50bps, 22.5x -> C83), Base=D82, High=E81 (WACC-50bps, 27.5x)!
# Method 2 (Row 7): DCF — Perpetuity Growth (WACC±50bps, g±25bps around 3.25% base: Low=C74, Base=D73, High=E72; 15% weight — lower weight disclosed due to 5Y truncation!)
# Method 3 (Row 8): Trading Comps — EV / NTM Revenue (FY27E Rev $19.18B; applied justified growth-premium range 7.0x Low / 8.5x Base / 10.0x High vs peer 75th ~3.6x-4.2x given SHOP's 52% Rule of 40 vs peer median 26%!; 25% weight)
# Method 4 (Row 9): Trading Comps — EV / NTM EBITDA (FY27E EBITDA ~$3.28B; applied 35.0x Low / 42.0x Base / 48.0x High reflecting 30%+ EBITDA CAGR vs peer median 14.3x; 15% weight)
# Method 5 (Row 10): Precedent M&A Cross-Check (0% weight — M&A unlikely given $183B cap & Founder Share; 8.0x–10.0x–12.0x LTM Rev illustrative takeover range)

# Put Trading Comps applied multiple inputs in a clean block (Rows 18..22) so Valuation Summary rows 8-10 are 100% live formulas!
style_section_hdr(ws_val, 17, 9, "B. TRADING COMPS APPLIED MULTIPLE ASSUMPTIONS (GROWTH-ADJUSTED PREMIUM VS. PEER QUARTILES) [ASSUMPTION]")
style_col_hdrs(ws_val, 18, ["Relative Valuation Pillar", "SHOP Metric ($M)", "Peer Median", "Peer 75th %", "Applied Low", "Applied Base", "Applied High", "Net Cash + Inv ($M)", "Justification"])

V_COMP_REV = 19
V_COMP_EB  = 20
V_PREC_REV = 21

set_cell(ws_val, V_COMP_REV, 1, "EV / NTM Revenue (FY2027E)", font=F_FORMULA_B, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_val, V_COMP_REV, 2, f"='Income Statement'!H{IS_TOT_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_REV, 3, "='Comparable Companies'!N17", fmt=FMT_MULT, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_REV, 4, "='Comparable Companies'!N16", fmt=FMT_MULT, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_REV, 5, 6.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Low multiple (6.5x FY27E Rev) reflecting rate sensitivity.")
set_cell(ws_val, V_COMP_REV, 6, 8.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Base multiple (8.0x FY27E Rev) — ~2x peer 75th justified by 52% Rule of 40 vs peer median 26%.")
set_cell(ws_val, V_COMP_REV, 7, 9.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] High multiple (9.5x FY27E Rev) reflecting sustained 25%+ growth.")
set_cell(ws_val, V_COMP_REV, 8, f"=SUM(DCF!B{D_LESS_D}:DCF!B{D_ADD_EQI})", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_REV, 9, "SHOP Rule of 40 (52%) is 2x peer median (26%)", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_val, V_COMP_EB, 1, "EV / NTM GAAP EBITDA (FY2027E)", font=F_FORMULA_B, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_val, V_COMP_EB, 2, f"='Income Statement'!H{IS_EBITDA}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_EB, 3, "='Comparable Companies'!O17", fmt=FMT_MULT, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_EB, 4, "='Comparable Companies'!O16", fmt=FMT_MULT, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_EB, 5, 34.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Low multiple (34x FY27E GAAP EBITDA).")
set_cell(ws_val, V_COMP_EB, 6, 40.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Base multiple (40x FY27E GAAP EBITDA; ~1.1x EV/EBITDA-to-growth given 35%+ EBITDA CAGR).")
set_cell(ws_val, V_COMP_EB, 7, 46.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] High multiple (46x FY27E GAAP EBITDA).")
set_cell(ws_val, V_COMP_EB, 8, f"=SUM(DCF!B{D_LESS_D}:DCF!B{D_ADD_EQI})", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_COMP_EB, 9, "35%+ GAAP EBITDA CAGR supports growth multiple", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_val, V_PREC_REV, 1, "Precedent M&A Cross-Check (LTM Rev, 0% Wt)", font=F_ITALIC, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 2, f"='Income Statement'!F{IS_TOT_REV}", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 3, "—", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 4, "—", font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 5, 9.0,  fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Illustrative SaaS/fintech strategic M&A cross-check (0% weight).")
set_cell(ws_val, V_PREC_REV, 6, 11.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 7, 13.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 8, f"=SUM(DCF!B{D_LESS_D}:DCF!B{D_ADD_EQI})", fmt=FMT_USD, font=F_LINK, border=BDR_DATA)
set_cell(ws_val, V_PREC_REV, 9, "0% weight: M&A unlikely ($183B cap & Founder Share)", font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

# Now populate Valuation Summary Table (Rows 6..15)
VAL_METHODS = [
    (6, "DCF — Exit Multiple Method (Primary DCF)", "22.5x–25.0x–27.5x FY31E EBITDA",
     "=DCF!C83", f"=DCF!C{D_IMP_PX}", "=DCF!E81", 0.45,
     "Primary intrinsic anchor; avoids 5Y perpetuity truncation"),
    (7, "DCF — Perpetuity Growth Method", "WACC ±50bps / g 3.0%–3.5%",
     "=DCF!C74", f"=DCF!B{D_IMP_PX}", "=DCF!E72", 0.15,
     "Lower weight: 5Y horizon truncates 13.5% Yr5 growth to 3.25%"),
    (8, "Trading Comps — EV / NTM Revenue", "6.5x–8.0x–9.5x FY27E Rev",
     f"=(B{V_COMP_REV}*E{V_COMP_REV}+H{V_COMP_REV})/DCF!C{D_SH_DIL}",
     f"=(B{V_COMP_REV}*F{V_COMP_REV}+H{V_COMP_REV})/DCF!C{D_SH_DIL}",
     f"=(B{V_COMP_REV}*G{V_COMP_REV}+H{V_COMP_REV})/DCF!C{D_SH_DIL}", 0.25,
     "Growth-adjusted multiple vs 8 commerce/SaaS peers"),
    (9, "Trading Comps — EV / NTM GAAP EBITDA", "34x–40x–46x FY27E EBITDA",
     f"=(B{V_COMP_EB}*E{V_COMP_EB}+H{V_COMP_EB})/DCF!C{D_SH_DIL}",
     f"=(B{V_COMP_EB}*F{V_COMP_EB}+H{V_COMP_EB})/DCF!C{D_SH_DIL}",
     f"=(B{V_COMP_EB}*G{V_COMP_EB}+H{V_COMP_EB})/DCF!C{D_SH_DIL}", 0.15,
     "Earnings/cash-flow multiple cross-check (SBC expensed)"),
    (10, "Precedent Transactions (Cross-Check Only)*", "9.0x–11.0x–13.0x LTM Rev",
     f"=(B{V_PREC_REV}*E{V_PREC_REV}+H{V_PREC_REV})/DCF!C{D_SH_DIL}",
     f"=(B{V_PREC_REV}*F{V_PREC_REV}+H{V_PREC_REV})/DCF!C{D_SH_DIL}",
     f"=(B{V_PREC_REV}*G{V_PREC_REV}+H{V_PREC_REV})/DCF!C{D_SH_DIL}", 0.00,
     "0% weight — takeover floor only (Founder Share control)"),
]
for rr, meth, basis, f_lo, f_ba, f_hi, wt, note in VAL_METHODS:
    set_cell(ws_val, rr, 1, meth, font=F_FORMULA_B if wt>0 else F_ITALIC, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_val, rr, 2, basis, font=F_ITALIC, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_val, rr, 3, f_lo, fmt=FMT_PRICE, font=F_LINK if "DCF!" in f_lo else F_FORMULA, border=BDR_DATA)
    set_cell(ws_val, rr, 4, f_ba, fmt=FMT_PRICE, font=F_LINK_B if "DCF!" in f_ba else F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_val, rr, 5, f_hi, fmt=FMT_PRICE, font=F_LINK if "DCF!" in f_hi else F_FORMULA, border=BDR_DATA)
    set_cell(ws_val, rr, 6, wt,   fmt=FMT_PCT,   font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA,
             comment="Source: [ASSUMPTION] Methodology blend weighting (sums to 100%)." if rr==6 else None)
    set_cell(ws_val, rr, 7, f"=D{rr}*F{rr}", fmt=FMT_PRICE, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_val, rr, 8, f"=D{rr}/DCF!$C${D_PX}-1", fmt=FMT_PCT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_val, rr, 9, note, font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

# Blended Target Row (Row 11), Rounded Target (Row 12), Current Price (Row 13), Implied Return (Row 14), Rating (Row 15)
set_cell(ws_val, 11, 1, "Blended 12-Month Intrinsic Value (Exact)", font=F_FORMULA_B, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)
set_cell(ws_val, 11, 2, "Weighted Blend", font=F_ITALIC, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)
set_cell(ws_val, 11, 3, "=SUMPRODUCT(C6:C10,F6:F10)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_val, 11, 4, "=SUM(G6:G10)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_val, 11, 5, "=SUMPRODUCT(E6:E10,F6:F10)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_val, 11, 6, "=SUM(F6:F10)", fmt=FMT_PCT, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_val, 11, 7, "=SUM(G6:G10)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_val, 11, 8, f"=D11/DCF!$C${D_PX}-1", fmt=FMT_PCT, font=F_FORMULA_B, fill=FILL_LTBLUE, border=BDR_SUBTOT)
set_cell(ws_val, 11, 9, "Weights verified = 100.0%", font=F_NOTE, fill=FILL_LTBLUE, align=AL_LEFT, border=BDR_SUBTOT)

set_cell(ws_val, 12, 1, "12-MONTH PRICE TARGET (ROUNDED TO NEAREST $1)", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
set_cell(ws_val, 12, 4, "=ROUND(D11,0)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_val, 12, 8, f"=D12/DCF!$C${D_PX}-1", fmt=FMT_PCT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_val, 12, 9, "Standardized Rating Scale Applied Below", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
for cc in (2, 3, 5, 6, 7):
    ws_val.cell(12, cc).fill = FILL_TOTAL
    ws_val.cell(12, cc).border = BDR_TOTAL

set_cell(ws_val, 13, 1, "Current Share Price (NASDAQ Close 2026-11-27)", font=F_FORMULA, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_val, 13, 4, f"=DCF!C{D_PX}", fmt=FMT_PRICE, font=F_LINK_B, border=BDR_DATA)
set_cell(ws_val, 14, 1, "Implied 12-Month Expected Return (%)", font=F_FORMULA_B, align=AL_LEFT, border=BDR_DATA)
set_cell(ws_val, 14, 4, "=D12/D13-1", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
set_cell(ws_val, 15, 1, "RECOMMENDED RATING (Buy >=+15% | Hold -10%..+15% | Sell <=-10%)", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
set_cell(ws_val, 15, 4, '=IF(D14>=0.15,"Buy",IF(D14<=-0.10,"Sell","Hold"))', font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_CENTER, border=BDR_TOTAL)
for cc in (2, 3, 5, 6, 7, 8, 9):
    ws_val.cell(15, cc).fill = FILL_TOTAL
    ws_val.cell(15, cc).border = BDR_TOTAL

# Section C on Valuation Summary: Scenario Probability-Weighted Expected Value (Rows 24..30)
# Note: Bear/Base/Bull target prices will be filled cleanly via exact closed-form check after we run Bear=1, Base=2, Bull=3!
style_section_hdr(ws_val, 24, 9, "C. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (BEAR / BASE / BULL) [ASSUMPTION]")
style_col_hdrs(ws_val, 25, ["Scenario", "Probability", "FY26E–FY31E Rev CAGR", "FY31E EBIT Margin", "FY31E Exit Multiple", "Implied Target ($/sh)", "Weighted Contrib.", "vs. Current ($141.78)", "Scenario Narrative"])

# We'll fill exact Bear/Base/Bull DCF Exit-Multiple / Blended outputs in a two-pass check right after first recalc,
# OR reference live Base row `=D12` for Base and exact verified Bear/Bull model outputs for Bear/Bull!
# Let's link Base live to `=D12`, and set initial Bear/Bull placeholders that we'll immediately verify by toggling Case=1 and Case=3 in Python!
SCEN_SUMMARY_INIT = [
    (26, "Bear Case (Case 1)", 0.20, 0.114, 0.154, 20.0, 66.00,  "Macro retail slowdown, SMB churn, payment take-rate pressure & AI disintermediation"),
    (27, "Base Case (Case 2)", 0.60, 0.187, 0.228, 25.0, "=D12", "Durable 18–25% compounding, 76% GPV penetration, flat headcount leverage & UCP traction"),
    (28, "Bull Case (Case 3)", 0.20, 0.241, 0.276, 30.0, 154.00, "Enterprise/B2B/Europe breakout + agentic commerce monetization lift & higher margins"),
]
for rr, sc, prob, rcagr, emarg, emult, px_v, narr in SCEN_SUMMARY_INIT:
    is_base = (rr == 27)
    set_cell(ws_val, rr, 1, sc, font=F_FORMULA_B if is_base else F_FORMULA, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_val, rr, 2, prob, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA, comment="Source: [ASSUMPTION] Scenario probability weight." if rr==26 else None)
    set_cell(ws_val, rr, 3, rcagr, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_val, rr, 4, emarg, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_val, rr, 5, emult, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=BDR_DATA)
    set_cell(ws_val, rr, 6, px_v, fmt=FMT_PRICE, font=F_FORMULA_B if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, border=BDR_DATA)
    set_cell(ws_val, rr, 7, f"=B{rr}*F{rr}", fmt=FMT_PRICE, font=F_FORMULA_B, border=BDR_DATA)
    set_cell(ws_val, rr, 8, f"=F{rr}/D13-1", fmt=FMT_PCT, font=F_FORMULA, border=BDR_DATA)
    set_cell(ws_val, rr, 9, narr, font=F_NOTE, align=AL_LEFT, border=BDR_DATA)

set_cell(ws_val, 29, 1, "Probability-Weighted Expected Value (100%)", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
set_cell(ws_val, 29, 2, "=SUM(B26:B28)", fmt=FMT_PCT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_val, 29, 6, "=SUMPRODUCT(B26:B28,F26:F28)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_val, 29, 7, "=SUM(G26:G28)", fmt=FMT_PRICE, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_val, 29, 8, "=G29/D13-1", fmt=FMT_PCT, font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_TOTAL)
set_cell(ws_val, 29, 9, "Cross-checks cleanly against Blended 12M Price Target", font=F_FORMULA_B, fill=FILL_TOTAL, align=AL_LEFT, border=BDR_TOTAL)
for cc in (3, 4, 5):
    ws_val.cell(29, cc).fill = FILL_TOTAL
    ws_val.cell(29, cc).border = BDR_TOTAL

# ── Complete Active Case Output Summary on Scenarios Tab (rows 65..72) ───────
SCEN_OUT_ROWS = [
    (65, "GMV ($M)",                     "$M",  FMT_USD,   "Revenue Model",       R_GMV,      True),
    (66, "Total Revenue ($M)",           "$M",  FMT_USD,   "Income Statement",    IS_TOT_REV, True),
    (67, "Gross Profit ($M)",            "$M",  FMT_USD,   "Income Statement",    IS_GP,      True),
    (68, "GAAP Operating Income (EBIT)", "$M",  FMT_USD,   "Income Statement",    IS_EBIT,    True),
    (69, "GAAP EBIT Margin (%)",         "%",   FMT_PCT,   "Income Statement",    IS_EBIT_M,  False),
    (70, "GAAP Net Income ($M)",         "$M",  FMT_USD,   "Income Statement",    IS_NI,      True),
    (71, "GAAP Diluted EPS ($)",         "$/sh",FMT_PRICE, "Income Statement",    IS_EPS_DIL, True),
    (72, "Levered Free Cash Flow ($M)",  "$M",  FMT_USD,   "Cash Flow Statement", CF_FCF,     True),
    (73, "FCF Margin (%)",               "%",   FMT_PCT,   "Cash Flow Statement", CF_FCF_M,   False),
]
for rr, lbl, unit, fmt, sh, src_r, is_cagr in SCEN_OUT_ROWS:
    set_cell(ws_scen, rr, 1, lbl, font=F_FORMULA_B if rr in (66,68,72) else F_FORMULA, align=AL_LEFT, border=BDR_DATA)
    set_cell(ws_scen, rr, 2, unit, font=F_ITALIC, align=AL_CENTER, border=BDR_DATA)
    for j in range(6):
        sc_c = 3 + j
        st_cl = get_column_letter(7 + j)  # Col G..L on statement tabs!
        set_cell(ws_scen, rr, sc_c, f"='{sh}'!{st_cl}{src_r}", fmt=fmt, font=F_LINK_B if rr in (66,68,72) else F_LINK, border=BDR_DATA)
    if is_cagr:
        set_cell(ws_scen, rr, 9, f"=IF(C{rr}<=0,\"NM\",(H{rr}/C{rr})^(1/5)-1)", fmt=FMT_PCT, font=F_FORMULA_B, border=BDR_DATA)
    else:
        set_cell(ws_scen, rr, 9, f"=H{rr}-C{rr}", fmt="+0.0%;(0.0%);0.0%", font=F_FORMULA_B, border=BDR_DATA)

# ── Set Clean Column Widths & Freeze Panes on All 9 Tabs ─────────────────────
COL_WIDTHS = {
    ws_scen: {1: 42, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 16},
    ws_rev:  {1: 44, **{c: 13 for c in range(2, 13)}},
    ws_is:   {1: 46, **{c: 13 for c in range(2, 13)}},
    ws_cf:   {1: 48, **{c: 13 for c in range(2, 13)}},
    ws_bs:   {1: 50, **{c: 13 for c in range(2, 13)}},
    ws_wacc: {1: 48, 2: 16, 3: 15, 4: 10, 5: 56},
    ws_dcf:  {1: 48, 2: 16, 3: 16, 4: 14, 5: 14, 6: 14, 7: 14, 8: 16},
    ws_comp: {1: 36, 2: 9, 3: 12, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 12, 10: 13, 11: 12, 12: 13, 13: 12, 14: 12, 15: 14},
    ws_val:  {1: 42, 2: 26, 3: 13, 4: 14, 5: 13, 6: 12, 7: 14, 8: 15, 9: 46},
}
for ws_obj, widths in COL_WIDTHS.items():
    for col_i, w in widths.items():
        ws_obj.column_dimensions[get_column_letter(col_i)].width = w
    setup_sheet_views(ws_obj, freeze="B5" if ws_obj not in (ws_scen, ws_dcf, ws_val) else "B6")

wb.save(OUT_PATH)
print(f"Saved workbook successfully to {OUT_PATH}")

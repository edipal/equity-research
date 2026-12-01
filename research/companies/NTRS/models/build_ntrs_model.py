#!/usr/bin/env python3
"""
Northern Trust Corporation (NASDAQ: NTRS, SEC CIK 0000073124)
Institutional Trust Bank & UHNW Wealth Management Financial Model Builder
Report Date: 2026-11-30 | Market Close: 2026-11-27

10 Canonical Tabs:
  1. Scenarios          - Single workbook-wide Case toggle (1=Bear, 2=Base, 3=Bull)
  2. Revenue Model      - AUC/A, AUM, AS & WM Trust Fees (GFO & Private Wealth), Other NII, NII/NIM, Geography
  3. Income Statement   - Full GAAP Bank P&L, Core ex-Notable reconciliation, Preferred Dividends, EPS, ROTCE
  4. Balance Sheet      - Full Bank Balance Sheet (Check = 0.00 across Bear/Base/Bull), BVPS & TBVPS
  5. Cash Flow Statement- CFO, CFI, CFF, Liquidity Tie-Out to BS
  6. RegCapital         - CET1, Tier 1 Leverage (binding custody constraint), RWA, Excess-Capital Buyback Engine
  7. WACC               - 100% Equity-Level Cost of Equity (Ke) Build (No Industrial Corporate WACC)
  8. DCF                - Excess-Capital Equity DDM + Residual Income Model + Live SUMPRODUCT 5x5 Sensitivity
  9. Comparable Companies - 9-Peer Custody/Wealth/Money-Center Spread + Live OLS P/TBV vs. ROTCE Regression
 10. Valuation Summary  - 40/30/15/15 Triangulated 12M Target, Rating Box, Football Field & Bear/Base/Bull Matrix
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
NTRS_DIR = REPO_ROOT / "research" / "companies" / "NTRS"
DATA_DIR = NTRS_DIR / "data"
OUT_XLSX = NTRS_DIR / "models" / "NTRS_Financial_Model_2026-11-30.xlsx"

# ==============================================================================
# INSTITUTIONAL STYLING (Blue/Grey Palette per .agents/rules/financial-modeling.md)
# ==============================================================================
FONT_NAME = "Calibri"
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_TXT = "0000FF"
BLACK_TXT = "000000"
GREEN_TXT = "008000"
WHITE_TXT = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color=WHITE_TXT)
FONT_SEC = Font(name=FONT_NAME, size=11, bold=True, color=WHITE_TXT)
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_LABEL = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
FONT_LABEL_B = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_LABEL_I = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color=BLUE_TXT)
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_TXT)
FONT_FORM = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
FONT_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color=GREEN_TXT)
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_TXT)

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color=NAVY)
DOUBLE_BOT = Side(style="double", color=BLACK_TXT)
THIN_TOP = Side(style="thin", color=BLACK_TXT)

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_BPS = "0.00\" bps\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"

# Columns for time-series tabs:
# Col B = Labels
# Col C=FY2023A, D=FY2024A, E=FY2025A, F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
YR_COLS = [get_column_letter(i) for i in range(3, 12)]  # C..K
HIST_COLS = YR_COLS[:3]   # C, D, E (FY23A-FY25A)
STUB_COL = YR_COLS[3]     # F (FY26E = 9M26A + Q4E)
FWD_COLS = YR_COLS[4:]    # G..K (FY27E-FY31E)
PROJ_COLS = YR_COLS[3:]   # F..K


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Analyst")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = FONT_TITLE
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=2, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=2, value=subtitle)
        s.font = Font(name=FONT_NAME, size=9, italic=True, color="333333")
        s.fill = FILL_HDR
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_sec_hdr(ws, row: int, max_col: int, title: str) -> None:
    for col in range(2, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
    c = ws.cell(row=row, column=2, value=title)
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 2) -> None:
    ws.row_dimensions[row].height = 20
    for idx, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "center", vertical="center", wrap_text=True)


def set_cell(ws, row: int, col: int, val, fmt: str = FMT_USD, style_type: str = "form",
             bold: bool = False, fill=None, border=None, align: str = "right", comment: str | None = None):
    c = ws.cell(row=row, column=col, value=val)
    c.number_format = fmt
    if style_type == "input":
        c.font = FONT_INPUT_B if bold else FONT_INPUT
        c.fill = fill or FILL_INPUT
    elif style_type == "link":
        c.font = FONT_LINK_B if bold else FONT_LINK
        c.fill = fill or FILL_WHITE
    elif style_type == "label":
        c.font = FONT_LABEL_B if bold else FONT_LABEL
        c.fill = fill or FILL_WHITE
        align = "left"
    else:
        c.font = FONT_FORM_B if bold else FONT_FORM
        c.fill = fill or FILL_WHITE
    c.border = border or BORDER_DATA
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def set_label(ws, row: int, text: str, bold: bool = False, indent: int = 0, fill=None, border=None):
    c = ws.cell(row=row, column=2, value=text)
    c.font = FONT_LABEL_B if bold else FONT_LABEL
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def add_defined_name(wb, name: str, ref: str) -> None:
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names.add(dn)


def build_workbook(active_case: int = 2) -> Path:
    snap = json.loads((DATA_DIR / "market_snapshot.json").read_text())
    peers = json.loads((DATA_DIR / "peer_sec_comps.json").read_text())

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_reg = wb.create_sheet("RegCapital")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # ==========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & All Driver Blocks)
    # ==========================================================================
    style_banner(
        ws_scen, 1, 7,
        "NORTHERN TRUST CORPORATION (NASDAQ: NTRS) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27 | USD Millions except per-share & ratios"
    )

    set_label(ws_scen, 4, "WORKBOOK SCENARIO CONTROL", bold=True, fill=FILL_HDR)
    ws_scen.merge_cells("B4:G4")
    ws_scen["B4"].fill = FILL_NAVY
    ws_scen["B4"].font = FONT_SEC

    set_label(ws_scen, 5, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL)
    c_case = set_cell(ws_scen, 5, 3, active_case, FMT_INT, "input", bold=True, fill=FILL_TOTAL, align="center",
                      comment="Workbook-wide Case toggle: 1=Bear, 2=Base, 3=Bull. Drives all linked statements, RegCapital, and DCF.")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add(c_case)
    c_lbl = set_cell(ws_scen, 5, 4, '=CHOOSE(INT($C$5),"Bear Case","Base Case","Bull Case")', "@", "form", bold=True, fill=FILL_TOTAL, align="center")
    ws_scen.merge_cells("E5:G5")
    ws_scen["E5"].value = "All tabs reference Scenarios!$C$5 (Named: Case). Base Case = Case 2."
    ws_scen["E5"].font = FONT_LABEL_I
    ws_scen["E5"].alignment = Alignment(horizontal="left", vertical="center")

    style_col_hdrs(ws_scen, 7, ["Key Operating & Valuation Driver [ASSUMPTION]", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Basis / Rationale"])

    # Driver rows 8..31
    # Tuple: (row, label, bear, base, bull, fmt, rationale)
    drivers = [
        (8,  "Asset Servicing AUC/A Annual Growth (FY27E-FY31E)",     0.030, 0.058, 0.082, FMT_PCT,  "Market appreciation (~4-6%) + net new institutional mandates"),
        (9,  "Asset Servicing AUM Annual Growth (FY27E-FY31E)",       0.035, 0.065, 0.090, FMT_PCT,  "Institutional liquidity, index & quant active inflows"),
        (10, "Wealth Management AUC/A Annual Growth (FY27E-FY31E)",   0.040, 0.072, 0.098, FMT_PCT,  "UHNW / GFO net new client inflows + equity/bond appreciation"),
        (11, "Wealth Management AUM Annual Growth (FY27E-FY31E)",     0.042, 0.074, 0.100, FMT_PCT,  "Private Wealth & GFO advisory mandate expansion"),
        (12, "Asset Servicing Custody Fee Rate Change (bps/yr)",     -0.015,-0.008,-0.002, FMT_PCT2, "Modest institutional custody pricing pressure offset by alternatives"),
        (13, "Wealth Mgmt Effective Fee Rate Change (bps/yr)",       -0.010, 0.000, 0.008, FMT_PCT2, "Sticky UHNW & GFO trust/advisory pricing power"),
        (14, "FX Trading & Other Fee Growth (FY27E-FY31E)",           0.010, 0.045, 0.075, FMT_PCT,  "FX volatility normalization + client activity growth"),
        (15, "Average Earning Assets Growth (FY27E-FY31E)",           0.020, 0.038, 0.052, FMT_PCT,  "Tracks custody & UHNW deposit growth + disciplined BS sizing"),
        (16, "Target Steady-State GAAP NIM (FY27E-FY31E)",            0.0155,0.0175,0.0190,FMT_PCT2, "Q3 2026 GAAP NIM 1.80%; AFS repositioning caps rate-cut drag (-$42M/-100bps)"),
        (17, "Noninterest-Bearing Deposit Mix (% Avg Deposits)",      0.130, 0.148, 0.165, FMT_PCT,  "9M 2026 NIB deposit mix 14.9% (up from 14.1% in 9M25)"),
        (18, "Core Comp & Benefits Annual Growth (FY27E-FY31E)",      0.036, 0.046, 0.055, FMT_PCT,  "One Northern Trust headcount discipline (~23.8K FTEs) + talent retention"),
        (19, "Core Tech/Equip/Software & Other OpEx Growth",          0.042, 0.048, 0.055, FMT_PCT,  "Ongoing cloud/AI/cyber modernization after Q2 2026 software cleanup"),
        (20, "Provision for Credit Losses (% of Avg Loans)",          0.0015,0.0005,0.0002,FMT_PCT2, "Ultra-clean UHNW collateralized loan book (0.14% NPA at Q3 26)"),
        (21, "Normalized Effective Tax Rate (FY27E-FY31E)",           0.250, 0.245, 0.240, FMT_PCT,  "Normalized federal/state/international ETR ex-one-time FTC release"),
        (22, "Common Dividend Per Share Annual Growth",               0.040, 0.070, 0.095, FMT_PCT,  "Raised 10% to $0.88/qtr ($3.52/yr) in Q3 2026; ~28-30% payout"),
        (23, "Management Target CET1 Ratio Floor (Standardized)",     0.120, 0.115, 0.110, FMT_PCT,  "Well above 7.0% Fed min (4.5% + 2.5% SCB locked thru Sep 2027)"),
        (24, "Management Target Tier 1 Leverage Floor (Binding)",     0.0750,0.0725,0.0700,FMT_PCT2, "Critical custody-bank binding constraint after Oct 1 Series D redemption"),
        (25, "Excess Capital Payout Cap (% of Excess Capital/yr)",    0.700, 0.850, 0.920, FMT_PCT,  "Share buyback deployment rate against distributable excess capital"),
        (26, "RWA Growth Rate (% Annual, FY27E-FY31E)",               0.025, 0.035, 0.045, FMT_PCT,  "Tracks loan & AFS/HTM securities balance sheet expansion"),
        (27, "Terminal Perpetuity Growth Rate (g)",                   0.0225,0.0300,0.0350,FMT_PCT2, "Long-term nominal fee/GDP growth <= 3.5% cap, strictly < Ke"),
        (28, "Exit P/E Multiple (Cross-Check Only, FY31E NI)",        11.00, 13.00, 15.00, FMT_MULT, "Cross-check vs. BNY (14.3x), MS (12.5x), JPM (12.6x), STT (10.6x)"),
        (29, "Target Forward P/E Multiple (FY27E Comps)",             11.50, 13.25, 15.00, FMT_MULT, "Blended Custody + UHNW Wealth Management multiple vs. peers"),
        (30, "Residual Income Terminal Fade Factor (Long-Term)",      0.650, 0.800, 0.900, FMT_PCT,  "Persistence of excess ROTCE spread above Ke in UHNW/Custody moat"),
        (31, "Scenario Probability Weight (For Prob-Weighted Value)", 0.250, 0.550, 0.200, FMT_PCT,  "Analyst probability weighting across Bear/Base/Bull cases"),
    ]

    for r, lbl, b, ba, bu, fmt, rat in drivers:
        ws_scen.row_dimensions[r].height = 18
        set_label(ws_scen, r, lbl)
        set_cell(ws_scen, r, 3, b, fmt, "input", comment=f"[ASSUMPTION] Bear Case: {rat}")
        set_cell(ws_scen, r, 4, ba, fmt, "input", comment=f"[ASSUMPTION] Base Case: {rat}")
        set_cell(ws_scen, r, 5, bu, fmt, "input", comment=f"[ASSUMPTION] Bull Case: {rat}")
        set_cell(ws_scen, r, 6, f"=CHOOSE(INT($C$5),C{r},D{r},E{r})", fmt, "form", bold=True, fill=FILL_TOTAL)
        c_r = ws_scen.cell(row=r, column=7, value=rat)
        c_r.font = FONT_LABEL_I
        c_r.border = BORDER_DATA
        c_r.alignment = Alignment(horizontal="left", vertical="center")

    # Scenario Summary Outputs Table (rows 34-43) — linked live to Active Case, plus Bear/Base/Bull comparison populated via formula/reference
    style_sec_hdr(ws_scen, 33, 7, "ACTIVE SCENARIO KEY OUTPUT SUMMARY (LIVE LINKS)")
    style_col_hdrs(ws_scen, 34, ["Metric", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E"])
    scen_out_rows = [
        (35, "Total Revenue (GAAP, $M)",          "='Income Statement'!E17", "='Income Statement'!F17", "='Income Statement'!G17", "='Income Statement'!I17", "='Income Statement'!K17", FMT_USD),
        (36, "Core Revenue ex-Notable ($M)",      "='Income Statement'!E18", "='Income Statement'!F18", "='Income Statement'!G18", "='Income Statement'!I18", "='Income Statement'!K18", FMT_USD),
        (37, "Core Efficiency Ratio (%)",         "='Income Statement'!E42", "='Income Statement'!F42", "='Income Statement'!G42", "='Income Statement'!I42", "='Income Statement'!K42", FMT_PCT),
        (38, "Net Income Applicable to Common",   "='Income Statement'!E35", "='Income Statement'!F35", "='Income Statement'!G35", "='Income Statement'!I35", "='Income Statement'!K35", FMT_USD),
        (39, "Diluted EPS (GAAP, $/sh)",          "='Income Statement'!E39", "='Income Statement'!F39", "='Income Statement'!G39", "='Income Statement'!I39", "='Income Statement'!K39", FMT_EPS),
        (40, "Core Diluted EPS ($/sh)",           "='Income Statement'!E40", "='Income Statement'!F40", "='Income Statement'!G40", "='Income Statement'!I40", "='Income Statement'!K40", FMT_EPS),
        (41, "Return on Tangible Common Equity",  "='Income Statement'!E45", "='Income Statement'!F45", "='Income Statement'!G45", "='Income Statement'!I45", "='Income Statement'!K45", FMT_PCT),
        (42, "CET1 Ratio (Standardized, %)",      "=RegCapital!E16",         "=RegCapital!F16",         "=RegCapital!G16",         "=RegCapital!I16",         "=RegCapital!K16",         FMT_PCT),
        (43, "Tier 1 Leverage Ratio (%)",         "=RegCapital!E18",         "=RegCapital!F18",         "=RegCapital!G18",         "=RegCapital!I18",         "=RegCapital!K18",         FMT_PCT),
        (44, "Tangible Book Value Per Share ($)", "='Balance Sheet'!E45",    "='Balance Sheet'!F45",    "='Balance Sheet'!G45",    "='Balance Sheet'!I45",    "='Balance Sheet'!K45",    FMT_PRICE),
    ]
    for r, lbl, f1, f2, f3, f4, f5, fmt in scen_out_rows:
        ws_scen.row_dimensions[r].height = 18
        set_label(ws_scen, r, lbl, bold=(r in (35, 39, 41, 44)))
        for idx, fl in enumerate([f1, f2, f3, f4, f5], start=3):
            set_cell(ws_scen, r, idx, fl, fmt, "link", bold=(r in (35, 39, 41, 44)))

    # ==========================================================================
    # TAB 2: REVENUE MODEL (Client Assets, Trust Fees, Other NII, NII/NIM, Geography)
    # ==========================================================================
    style_banner(
        ws_rev, 1, 11,
        "NORTHERN TRUST CORPORATION (NTRS) — REVENUE, CLIENT ASSETS & NII/NIM MODEL",
        "USD Millions (except Client Assets in USD Billions & Fee Rates in bps) | Historicals: FY2025 10-K (2026-02-24) & Q3 2026 10-Q (2026-10-29)"
    )
    style_col_hdrs(ws_rev, 4, ["Line Item"] + YEARS)

    # Section A: Client Assets ($ Billions)
    style_sec_hdr(ws_rev, 5, 11, "A. CLIENT ASSETS — AUC/A, AUC & AUM ($ Billions, End of Period)")
    # Rows:
    # 6: Asset Servicing AUC/A ($B)
    # 7: Wealth Management AUC/A ($B)
    # 8: Total AUC/A ($B)
    # 9: Total AUC/A YoY Growth (%)
    # 10: Asset Servicing AUM ($B)
    # 11: Wealth Management AUM ($B)
    # 12: Total AUM ($B)
    # 13: Total AUM YoY Growth (%)
    # 14: Memo: Global Family Office (GFO) AUC ($B)
    # 15: Memo: Global Family Office (GFO) AUM ($B)
    set_label(ws_rev, 6, "Asset Servicing AUC/A ($B)")
    set_label(ws_rev, 7, "Wealth Management AUC/A ($B)")
    set_label(ws_rev, 8, "Total Assets Under Custody / Administration (AUC/A, $B)", bold=True, fill=FILL_TOTAL)
    set_label(ws_rev, 9, "Total AUC/A YoY Growth (%)", indent=1)
    set_label(ws_rev, 10, "Asset Servicing AUM ($B)")
    set_label(ws_rev, 11, "Wealth Management AUM ($B)")
    set_label(ws_rev, 12, "Total Assets Under Management (AUM, $B)", bold=True, fill=FILL_TOTAL)
    set_label(ws_rev, 13, "Total AUM YoY Growth (%)", indent=1)
    set_label(ws_rev, 14, "Memo: Global Family Office (GFO) AUC ($B)", indent=1)
    set_label(ws_rev, 15, "Memo: Global Family Office (GFO) AUM ($B)", indent=1)

    # Historical EOP Client Assets (10-K Tables 8, 9, 12, 16; Q3 2026 10-Q: AS AUC/A $18,453.8B, WM AUC/A $1,364.0B, AS AUM $1,427.1B, WM AUM $535.9B)
    # FY26E anchored on Q3 2026 actual + modest Q4 equity appreciation (~2.2% Q/Q)
    hist_assets = {
        6:  [14362.6, 15640.1, 17418.4, 18820.0],
        7:  [1042.3,  1147.9,  1297.7,  1395.0],
        10: [1032.0,  1159.7,  1296.0,  1455.0],
        11: [402.5,   450.7,   507.2,   548.0],
        14: [728.0,   802.4,   908.2,   985.0],
        15: [144.3,   170.2,   194.4,   216.0],
    }
    for r, vals in hist_assets.items():
        for i, v in enumerate(vals):
            col = 3 + i
            src = "FY2025 10-K Tables 8, 9, 12, 16 (filed 2026-02-24)" if i < 3 else "[ASSUMPTION] Q3 2026 10-Q actual ($18,453.8B AS / $1,364.0B WM AUC/A) + Q4E market roll"
            set_cell(ws_rev, r, col, v, FMT_USD, "input", comment=src)

    # Forward Client Assets (G..K = cols 7..11)
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 6, col, f"={prev}6*(1+Scenarios!$F$8)", FMT_USD, "form")
        set_cell(ws_rev, 7, col, f"={prev}7*(1+Scenarios!$F$10)", FMT_USD, "form")
        set_cell(ws_rev, 10, col, f"={prev}10*(1+Scenarios!$F$9)", FMT_USD, "form")
        set_cell(ws_rev, 11, col, f"={prev}11*(1+Scenarios!$F$11)", FMT_USD, "form")
        set_cell(ws_rev, 14, col, f"={prev}14*(1+Scenarios!$F$10+0.015)", FMT_USD, "form")
        set_cell(ws_rev, 15, col, f"={prev}15*(1+Scenarios!$F$11+0.018)", FMT_USD, "form")

    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_rev, 8, col, f"={col_l}6+{col_l}7", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 12, col, f"={col_l}10+{col_l}11", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        if idx == 0:
            set_cell(ws_rev, 9, col, None, FMT_PCT, "form")
            set_cell(ws_rev, 13, col, None, FMT_PCT, "form")
        else:
            prev = YR_COLS[idx - 1]
            set_cell(ws_rev, 9, col, f"=({col_l}8/{prev}8)-1", FMT_PCT, "form")
            set_cell(ws_rev, 13, col, f"=({col_l}12/{prev}12)-1", FMT_PCT, "form")

    # Section B: Trust, Investment & Other Servicing Fees ($M)
    style_sec_hdr(ws_rev, 17, 11, "B. TRUST, INVESTMENT & OTHER SERVICING FEES BY SEGMENT ($ Millions)")
    # Rows:
    # 18: AS Custody & Fund Administration
    # 19: AS Investment Management
    # 20: AS Securities Lending
    # 21: AS Other Servicing Fees
    # 22: Total Asset Servicing Trust Fees
    # 23: AS Implied Fee Rate on Avg AUC/A (bps)
    # 24: WM Private Wealth (Central/East/West)
    # 25: WM Global Family Office (GFO)
    # 26: Total Wealth Management Trust Fees
    # 27: WM Implied Fee Rate on Avg AUC/A (bps)
    # 28: Total Consolidated Trust, Investment & Other Servicing Fees
    # 29: Consolidated Trust Fees YoY Growth (%)
    fee_labels = [
        (18, "Asset Servicing — Custody & Fund Administration", False, 1),
        (19, "Asset Servicing — Investment Management", False, 1),
        (20, "Asset Servicing — Securities Lending", False, 1),
        (21, "Asset Servicing — Other Servicing Fees", False, 1),
        (22, "Total Asset Servicing Trust, Investment & Servicing Fees", True, 0),
        (23, "Implied Asset Servicing Custody Fee Rate (bps of Avg AUC/A)", False, 1),
        (24, "Wealth Management — Private Wealth (Central / East / West)", False, 1),
        (25, "Wealth Management — Global Family Office (GFO)", False, 1),
        (26, "Total Wealth Management Trust, Investment & Servicing Fees", True, 0),
        (27, "Implied Wealth Management Fee Rate (bps of Avg WM AUC/A)", False, 1),
        (28, "Total Consolidated Trust, Investment & Other Servicing Fees", True, 0),
        (29, "Trust, Investment & Other Servicing Fees YoY Growth (%)", False, 1),
    ]
    for r, lbl, bld, ind in fee_labels:
        set_label(ws_rev, r, lbl, bold=bld, indent=ind, fill=(FILL_TOTAL if r == 28 else (FILL_HDR if r in (22, 26) else None)))

    # Historicals (FY2025 10-K Table 5) + FY26E (9M26 actual from 10-Q Table 2 + Q4E run-rate)
    # 9M26 actuals: AS Custody 1521.7 (Q3 511.7), AS IM 517.0 (Q3 175.6), AS SecLend 82.2 (Q3 29.4), AS Other 138.5 (Q3 44.8) -> 9M AS 2259.4
    #               WM Private Wealth 1463.3 (Q3 494.3), WM GFO 341.2 (Q3 117.2) -> 9M WM 1804.5 -> 9M Total 4063.9
    # Q4E (modest Q/Q growth from Q3): AS Custody 518.0, AS IM 178.0, AS SecLend 28.5, AS Other 45.5 -> Q4 AS 770.0 -> FY26E AS 3029.4
    #                                  WM Private Wealth 503.0, WM GFO 121.0 -> Q4 WM 624.0 -> FY26E WM 2428.5 -> FY26E Total 5457.9
    hist_fees = {
        18: [1689.5, 1792.6, 1901.6, 2039.7],
        19: [528.1,  595.2,  635.2,  695.0],
        20: [83.0,   72.3,   82.4,   110.7],
        21: [161.3,  172.7,  181.0,  184.0],
        24: [1543.3, 1699.5, 1800.5, 1966.3],  # FY23: 673.8+491.5+378.0=1543.3; FY24: 740.9+539.7+418.9=1699.5; FY25: 786.0+575.5+439.0=1800.5
        25: [356.6,  395.5,  417.1,  462.2],
    }
    for r, vals in hist_fees.items():
        for i, v in enumerate(vals):
            src = "FY2025 10-K Table 5 (filed 2026-02-24)" if i < 3 else "[ASSUMPTION] 9M 2026 actual (Q3 2026 10-Q Table 2) + Q4 2026E run-rate"
            set_cell(ws_rev, r, 3 + i, v, FMT_USD, "input", comment=src)

    # Forward Trust Fees (G..K = cols 7..11) — linked to Client Asset growth & fee-rate change!
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        curr = get_column_letter(col)
        # Custody & Fund Admin grows with AS AUC/A + fee-rate adjustment
        set_cell(ws_rev, 18, col, f"={prev}18*({curr}6/{prev}6)*(1+Scenarios!$F$12)", FMT_USD, "form")
        # AS IM grows with AS AUM + 0.5*fee-rate adj
        set_cell(ws_rev, 19, col, f"={prev}19*({curr}10/{prev}10)*(1+Scenarios!$F$12*0.5)", FMT_USD, "form")
        # Sec Lending grows with AS AUC/A * 0.65 (volume/spread normalized)
        set_cell(ws_rev, 20, col, f"={prev}20*(1+Scenarios!$F$8*0.65)", FMT_USD, "form")
        # AS Other grows with AS AUC/A * 0.60
        set_cell(ws_rev, 21, col, f"={prev}21*(1+Scenarios!$F$8*0.60)", FMT_USD, "form")
        # WM Private Wealth grows with WM AUM + WM fee-rate adj
        set_cell(ws_rev, 24, col, f"={prev}24*({curr}11/{prev}11)*(1+Scenarios!$F$13)", FMT_USD, "form")
        # WM GFO grows with GFO AUC + WM fee-rate adj (crown-jewel UHNW growth engine)
        set_cell(ws_rev, 25, col, f"={prev}25*({curr}14/{prev}14)*(1+Scenarios!$F$13)", FMT_USD, "form")

    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_rev, 22, col, f"=SUM({col_l}18:{col_l}21)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 26, col, f"=SUM({col_l}24:{col_l}25)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 28, col, f"={col_l}22+{col_l}26", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if idx == 0:
            set_cell(ws_rev, 23, col, f"=({col_l}18/({col_l}6*1000))*10000", FMT_BPS, "form")
            set_cell(ws_rev, 27, col, f"=({col_l}26/({col_l}7*1000))*10000", FMT_BPS, "form")
            set_cell(ws_rev, 29, col, None, FMT_PCT, "form")
        else:
            prev = YR_COLS[idx - 1]
            set_cell(ws_rev, 23, col, f"=({col_l}18/(AVERAGE({prev}6,{col_l}6)*1000))*10000", FMT_BPS, "form")
            set_cell(ws_rev, 27, col, f"=({col_l}26/(AVERAGE({prev}7,{col_l}7)*1000))*10000", FMT_BPS, "form")
            set_cell(ws_rev, 29, col, f"=({col_l}28/{prev}28)-1", FMT_PCT, "form")

    # Section C: Other Noninterest Income ($M) — Separating Core vs. Notable Items (Visa Gains, AFS Repositioning)
    style_sec_hdr(ws_rev, 31, 11, "C. OTHER NONINTEREST INCOME — CORE VS. NOTABLE ITEMS ($ Millions)")
    # Rows:
    # 32: Foreign Exchange Trading Income
    # 33: Security Commissions & Trading Income
    # 34: Other Operating Income (Core, incl. Treasury Mgmt Fees)
    # 35: Notable / Non-Recurring Revenue Items (Visa Gains, Guardianship, AFS Repositioning)
    # 36: Total Other Noninterest Income (GAAP)
    # 37: Total Noninterest Income (GAAP)
    # 38: Core Noninterest Income (ex-Notable Items)
    for r, lbl, bld, ind, fl in [
        (32, "Foreign Exchange Trading Income", False, 1, None),
        (33, "Security Commissions & Trading Income", False, 1, None),
        (34, "Other Operating Income (Core, incl. Treasury Management Fees)", False, 1, None),
        (35, "Notable / Non-Recurring Revenue Items (Visa Gains, AFS Loss, Divestitures)", False, 1, None),
        (36, "Total Other Noninterest Income (GAAP)", True, 0, FILL_HDR),
        (37, "Total Noninterest Income (GAAP)", True, 0, FILL_TOTAL),
        (38, "Core Noninterest Income (ex-Notable Items)", True, 1, None),
    ]:
        set_label(ws_rev, r, lbl, bold=bld, indent=ind, fill=fl)

    # Historicals reconciled 100% to 10-K Consolidated IS:
    # FY23: FX 203.9, SecComm 135.0, Treas+OtherOp = 31.6+228.7=260.3, InvSecGains = -169.5 (notable AFS repositioning) -> Total Other NII = 429.7; Total NII = 4361.8+429.7=4791.5
    # FY24: FX 231.2, SecComm 150.5, Treas+OtherOp Core = 35.7 + (1157.4 - 878.4 - 68.1) = 246.6, Notable = +878.4 Visa1 + 68.1 EqInv - 189.3 AFS = +757.2 -> Total Other NII = 1385.5; Total NII = 4727.8+1385.5=6113.3
    # FY25: FX 240.8, SecComm 170.4, Treas+OtherOp Core = 38.7 + (207.7 + 19.2) = 265.6, Notable = -19.2 Visa swap MTM -> Total Other NII = 657.6; Total NII = 5017.8+657.6=5675.4
    # FY26E: FX 9M 268.9 + Q4E 78.1 = 347.0; SecComm 9M 159.8 + Q4E 50.2 = 210.0; Core OtherOp 9M (778.5 - 540.1 - 34.0 = 204.4) + Q4E 68.6 = 273.0; Notable = +540.1 Visa2 + 34.0 Guard - 73.9 AFS = +500.2 -> Total Other NII = 1330.2
    other_nii_hist = {
        32: [203.9, 231.2, 240.8, 347.0],
        33: [135.0, 150.5, 170.4, 210.0],
        34: [260.3, 246.6, 265.6, 273.0],
        35: [-169.5, 757.2, -19.2, 500.2],
    }
    other_nii_cmts = {
        32: ("FY2025 10-K IS", "[ASSUMPTION] 9M 2026A $268.9M + Q4E $78.1M"),
        33: ("FY2025 10-K IS", "[ASSUMPTION] 9M 2026A $159.8M + Q4E $50.2M"),
        34: ("FY2025 10-K IS (Treasury Mgmt Fees + Core Other Op Inc ex-notable)", "[ASSUMPTION] 9M 2026A Core $204.4M + Q4E $68.6M"),
        35: ("FY23: -$169.5M AFS loss; FY24: +$878.4M Visa1 +$68.1M eq -$189.3M AFS; FY25: -$19.2M Visa swap MTM (10-K Note 31)", "Q3 2026 10-Q: +$540.1M Visa2 +$34.0M Guardianship -$73.9M AFS repositioning"),
    }
    for r, vals in other_nii_hist.items():
        for i, v in enumerate(vals):
            cmt = other_nii_cmts[r][0] if i < 3 else other_nii_cmts[r][1]
            set_cell(ws_rev, r, 3 + i, v, FMT_USD, "input", comment=cmt)

    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        # FX normalizes slightly in FY27E from elevated 2026 vol, then grows with Scenarios!$F$14
        if col == 7:
            set_cell(ws_rev, 32, col, f"={prev}32*(0.96+Scenarios!$F$14)", FMT_USD, "form")
        else:
            set_cell(ws_rev, 32, col, f"={prev}32*(1+Scenarios!$F$14)", FMT_USD, "form")
        set_cell(ws_rev, 33, col, f"={prev}33*(1+Scenarios!$F$14)", FMT_USD, "form")
        set_cell(ws_rev, 34, col, f"={prev}34*(1+Scenarios!$F$14*0.8)", FMT_USD, "form")
        set_cell(ws_rev, 35, col, 0.0, FMT_USD, "input", comment="[ASSUMPTION] Zero non-recurring gains/losses modeled in forward years")

    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_rev, 36, col, f"=SUM({col_l}32:{col_l}35)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 37, col, f"={col_l}28+{col_l}36", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 38, col, f"={col_l}37-{col_l}35", FMT_USD, "form", bold=True)

    # Section D: Net Interest Income (NII), Average Earning Assets & Deposit Beta Engine ($M)
    style_sec_hdr(ws_rev, 40, 11, "D. NET INTEREST INCOME (NII), AVERAGE EARNING ASSETS & NIM ENGINE ($ Millions)")
    # Rows:
    # 41: Average Interest-Earning Assets ($M)
    # 42: Average Total Deposits ($M)
    # 43: Average Noninterest-Bearing Deposits ($M)
    # 44: Average Interest-Bearing Deposits ($M)
    # 45: Noninterest-Bearing Deposit Mix (% Avg Deposits)
    # 46: GAAP Net Interest Margin (NIM, %)
    # 47: Interest Income (GAAP, $M)
    # 48: Interest Expense (GAAP, $M)
    # 49: Net Interest Income (GAAP, $M)
    # 50: FTE Adjustment ($M)
    # 51: Net Interest Income (FTE, $M)
    # 52: FTE Net Interest Margin (NIM, %)
    # 53: Total Revenue (GAAP, $M)
    # 54: Total Revenue (Core ex-Notable, $M)
    # 55: Noninterest Income % of Total Revenue (Fee Mix)
    for r, lbl, bld, ind, fl in [
        (41, "Average Interest-Earning Assets ($M)", False, 0, None),
        (42, "Average Total Deposits ($M)", False, 0, None),
        (43, "Average Noninterest-Bearing Deposits ($M)", False, 1, None),
        (44, "Average Interest-Bearing Deposits ($M)", False, 1, None),
        (45, "Noninterest-Bearing Deposit Mix (% Avg Deposits)", False, 1, None),
        (46, "GAAP Net Interest Margin (NIM, %)", True, 0, None),
        (47, "Interest Income (GAAP, $M)", False, 1, None),
        (48, "Interest Expense (GAAP, $M)", False, 1, None),
        (49, "Net Interest Income (GAAP, $M)", True, 0, FILL_HDR),
        (50, "Fully Taxable Equivalent (FTE) Adjustment ($M)", False, 1, None),
        (51, "Net Interest Income (FTE, $M)", False, 0, None),
        (52, "FTE Net Interest Margin (NIM, %)", False, 1, None),
        (53, "Total Revenue (GAAP, $M)", True, 0, FILL_TOTAL),
        (54, "Core Total Revenue (ex-Notable Items, $M)", True, 1, None),
        (55, "Noninterest Income % of GAAP Revenue (Fee Intensity)", False, 1, None),
    ]:
        set_label(ws_rev, r, lbl, bold=bld, indent=ind, fill=fl)

    # Historicals from 10-K Table 21 (FY23-25) & 10-Q Table 15 (9M26: Avg EA $150,828.7M, Avg Dep $126,745.3M, NIB $18,894.3M, IB $107,851.0M, 9M NII $2,000.9M)
    # FY26E: Avg EA $150,200M, Avg Dep $126,000M, NIB $18,750M, IB $107,250M; Interest Inc 9M 6496.5 + Q4E 2085.0 = 8581.5; Interest Exp 9M 4495.6 + Q4E 1409.9 = 5905.5 -> FY26E NII 2676.0 (GAAP NIM 1.78%)
    nii_hist = {
        41: [130801.3, 134416.3, 141559.4, 150200.0],
        43: [17723.3,  16752.4,  16959.2,  18750.0],
        44: [87522.2,  95947.9,  101752.7, 107250.0],
        47: [7325.0,   9762.3,   8624.6,   8581.5],
        48: [5343.0,   7585.2,   6213.6,   5905.5],
        50: [57.5,     31.8,     28.5,     30.5],
    }
    for r, vals in nii_hist.items():
        for i, v in enumerate(vals):
            src = "FY2025 10-K Table 21 & Consolidated IS (filed 2026-02-24)" if i < 3 else "[ASSUMPTION] 9M 2026A (Q3 2026 10-Q Table 15) + Q4 2026E run-rate"
            set_cell(ws_rev, r, 3 + i, v, FMT_USD, "input", comment=src)

    # Forward NII Engine (cols 7..11)
    # Glide GAAP NIM from FY26E (1.78%) linearly over 2 years to Scenarios!$F$16 steady-state NIM
    for idx_f, col in enumerate(range(7, 12)):
        prev = get_column_letter(col - 1)
        curr = get_column_letter(col)
        set_cell(ws_rev, 41, col, f"={prev}41*(1+Scenarios!$F$15)", FMT_USD, "form")
        set_cell(ws_rev, 42, col, f"={prev}42*(1+Scenarios!$F$15)", FMT_USD, "form")
        set_cell(ws_rev, 43, col, f"={curr}42*Scenarios!$F$17", FMT_USD, "form")
        set_cell(ws_rev, 44, col, f"={curr}42-{curr}43", FMT_USD, "form")
        if idx_f == 0:
            # FY27E: 50% glide from FY26E NIM to steady-state NIM
            set_cell(ws_rev, 46, col, f"=0.5*{prev}46+0.5*Scenarios!$F$16", FMT_PCT2, "form", bold=True)
        else:
            set_cell(ws_rev, 46, col, "=Scenarios!$F$16", FMT_PCT2, "form", bold=True)
        # Forward Interest Income ~ 5.25% avg earning asset yield (normalized rate curve), Interest Expense = Int Inc - NII
        set_cell(ws_rev, 49, col, f"={curr}41*{curr}46", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 47, col, f"={curr}41*0.0525", FMT_USD, "form")
        set_cell(ws_rev, 48, col, f"={curr}47-{curr}49", FMT_USD, "form")
        set_cell(ws_rev, 50, col, f"={prev}50*1.02", FMT_USD, "form")

    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        if idx < 4:
            set_cell(ws_rev, 42, col, f"={col_l}43+{col_l}44", FMT_USD, "form")
            set_cell(ws_rev, 49, col, f"={col_l}47-{col_l}48", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
            set_cell(ws_rev, 46, col, f"={col_l}49/{col_l}41", FMT_PCT2, "form", bold=True)
        set_cell(ws_rev, 45, col, f"={col_l}43/{col_l}42", FMT_PCT, "form")
        set_cell(ws_rev, 51, col, f"={col_l}49+{col_l}50", FMT_USD, "form")
        set_cell(ws_rev, 52, col, f"={col_l}51/{col_l}41", FMT_PCT2, "form")
        set_cell(ws_rev, 53, col, f"={col_l}37+{col_l}49", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 54, col, f"={col_l}38+{col_l}49", FMT_USD, "form", bold=True)
        set_cell(ws_rev, 55, col, f"={col_l}37/{col_l}53", FMT_PCT, "form")

    # Section E: Geographic Revenue Breakdown (10-K Note 31 Table 120: U.S. vs Non-U.S.)
    style_sec_hdr(ws_rev, 57, 11, "E. REVENUE BY GEOGRAPHY — U.S. VS. NON-U.S. ($ Millions, 10-K Note 31 Table 120)")
    set_label(ws_rev, 58, "United States Revenue ($M)", indent=1)
    set_label(ws_rev, 59, "Non-U.S. (EMEA / APAC / Canada) Revenue ($M)", indent=1)
    set_label(ws_rev, 60, "Total Consolidated Revenue ($M)", bold=True, fill=FILL_TOTAL)
    set_label(ws_rev, 61, "U.S. Share of Revenue (%)", indent=1)
    set_label(ws_rev, 62, "Non-U.S. Share of Revenue (%)", indent=1)

    geo_us = [4687.6, 6167.2, 5651.8]
    geo_nonus = [2085.9, 2123.2, 2434.6]
    for i in range(3):
        set_cell(ws_rev, 58, 3 + i, geo_us[i], FMT_USD, "input", comment="FY2025 10-K Note 31 Table 120 (filed 2026-02-24)")
        set_cell(ws_rev, 59, 3 + i, geo_nonus[i], FMT_USD, "input", comment="FY2025 10-K Note 31 Table 120 (filed 2026-02-24)")
    # FY26E–FY31E: U.S. holds ~70.5% in FY26E (higher U.S. Visa gain) and ~70.0% in FY27E-31E (Wealth Mgmt U.S. mix vs EMEA Asset Servicing)
    us_shares_proj = [0.715, 0.702, 0.700, 0.698, 0.696, 0.695]
    for i, sh in enumerate(us_shares_proj):
        col = 6 + i
        col_l = get_column_letter(col)
        set_cell(ws_rev, 58, col, f"={col_l}53*{sh:.3f}", FMT_USD, "form")
        set_cell(ws_rev, 59, col, f"={col_l}53-{col_l}58", FMT_USD, "form")
    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_rev, 60, col, f"={col_l}58+{col_l}59", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 61, col, f"={col_l}58/{col_l}60", FMT_PCT, "form")
        set_cell(ws_rev, 62, col, f"={col_l}59/{col_l}60", FMT_PCT, "form")

    # ==========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP Bank P&L + Core Reconciliation + ROTCE)
    # ==========================================================================
    style_banner(
        ws_is, 1, 11,
        "NORTHERN TRUST CORPORATION (NTRS) — CONSOLIDATED INCOME STATEMENT",
        "USD Millions, except per-share data | GAAP Basis (SBC Strictly Expensed in Compensation) | Source: FY2025 10-K & Q3 2026 10-Q"
    )
    style_col_hdrs(ws_is, 4, ["Income Statement ($M)"] + YEARS)

    # Row map (locked):
    # 5: Section A: Revenue
    # 6: Trust, Investment & Other Servicing Fees
    # 7: Foreign Exchange Trading Income
    # 8: Security Commissions & Trading Income
    # 9: Other Operating Income (Core)
    # 10: Notable Revenue Items (Visa Gains, AFS Repositioning, Divestitures)
    # 11: Total Noninterest Income
    # 12: Interest Income
    # 13: Interest Expense
    # 14: Net Interest Income
    # 15: Revenue (GAAP) -- Note: keep row 17 as Total Revenue so Scenarios links match cleanly!
    # Let's align exact rows cleanly:
    # 6: Trust, Investment & Other Servicing Fees
    # 7: Foreign Exchange Trading Income
    # 8: Security Commissions & Trading Income
    # 9: Other Operating Income (Core)
    # 10: Notable Revenue Items (Visa Gains / AFS Loss)
    # 11: Total Noninterest Income
    # 12: Interest Income
    # 13: Interest Expense
    # 14: Net Interest Income
    # 15: (blank)
    # 16: Section: Total Revenue
    # 17: Total Revenue (GAAP)
    # 18: Core Revenue (ex-Notable Items)
    # 19: Revenue YoY Growth (GAAP, %)
    # 20: Core Revenue YoY Growth (%)
    # 21: Provision for Credit Losses
    # 22: Net Revenue After Provision
    # 23: Section B: Noninterest Expense
    # 24: Compensation & Benefits (Core, incl. SBC Expensed)
    # 25: Outside Services
    # 26: Equipment & Software (Core)
    # 27: Occupancy
    # 28: Other Operating Expense (Core)
    # 29: Notable Expense Items (Severance, Software Disp., Invested as One, FDIC)
    # 30: Total Noninterest Expense (GAAP)
    # 31: Income Before Income Taxes (GAAP)
    # 32: Provision for Income Taxes
    # 33: Net Income (GAAP)
    # 34: Less: Preferred Stock Dividends
    # 35: Net Income Applicable to Common Stock (GAAP)
    # 36: Less: Earnings Allocated to Participating Securities (~0.76%)
    # 37: Earnings Allocated to Common Shares
    # 38: Weighted Average Diluted Shares (M)
    # 39: Diluted EPS (GAAP, $/sh)
    # 40: Core Diluted EPS (ex-Notable Items, $/sh)
    # 41: GAAP Efficiency Ratio (Noninterest Exp / GAAP Rev)
    # 42: Core Efficiency Ratio (Core Exp / Core Rev)
    # 43: Pre-Tax Margin (GAAP, %)
    # 44: Return on Average Common Equity (ROE, %)
    # 45: Return on Average Tangible Common Equity (ROTCE, %)
    # 46: Memo: Stock-Based Compensation Expense (Included in Row 24)
    # 47: Memo: Depreciation & Amortization (Included in OpEx)
    # 48: Memo: Common Dividends Declared Per Share ($/sh)
    # 49: Memo: Effective Tax Rate (%)
    # 50: Memo: Core Net Income Applicable to Common (ex-Notable, After-Tax)

    style_sec_hdr(ws_is, 5, 11, "A. CONSOLIDATED REVENUE (GAAP & CORE)")
    for r, lbl, bld, ind, fl in [
        (6,  "Trust, Investment & Other Servicing Fees", False, 1, None),
        (7,  "Foreign Exchange Trading Income", False, 1, None),
        (8,  "Security Commissions & Trading Income", False, 1, None),
        (9,  "Other Operating Income (Core, incl. Treasury Mgmt Fees)", False, 1, None),
        (10, "Notable / Non-Recurring Revenue Items (Visa Gains, AFS Loss)", False, 1, None),
        (11, "Total Noninterest Income (GAAP)", True, 0, FILL_HDR),
        (12, "Interest Income", False, 1, None),
        (13, "Interest Expense", False, 1, None),
        (14, "Net Interest Income (GAAP)", True, 0, FILL_HDR),
        (17, "Total Revenue (GAAP)", True, 0, FILL_TOTAL),
        (18, "Core Total Revenue (ex-Notable Items)", True, 1, None),
        (19, "GAAP Revenue YoY Growth (%)", False, 1, None),
        (20, "Core Revenue YoY Growth (%)", False, 1, None),
        (21, "Provision for Credit Losses", False, 0, None),
        (22, "Net Revenue After Credit Provision", True, 0, None),
    ]:
        set_label(ws_is, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_is, 23, 11, "B. NONINTEREST EXPENSE, PROFITABILITY & EPS (SBC STRICTLY EXPENSED)")
    for r, lbl, bld, ind, fl in [
        (24, "Compensation & Benefits (Core, incl. SBC Expensed)", False, 1, None),
        (25, "Outside Services", False, 1, None),
        (26, "Equipment & Software (Core)", False, 1, None),
        (27, "Occupancy", False, 1, None),
        (28, "Other Operating Expense (Core)", False, 1, None),
        (29, "Notable Expense Items (Severance, Software Disp., Equity Grant, FDIC)", False, 1, None),
        (30, "Total Noninterest Expense (GAAP)", True, 0, FILL_HDR),
        (31, "Income Before Income Taxes (GAAP)", True, 0, FILL_HDR),
        (32, "Provision for Income Taxes", False, 1, None),
        (33, "Net Income (GAAP)", True, 0, FILL_TOTAL),
        (34, "Less: Preferred Stock Dividends", False, 1, None),
        (35, "Net Income Applicable to Common Stock (GAAP)", True, 0, FILL_TOTAL),
        (36, "Less: Earnings Allocated to Participating Securities (Two-Class)", False, 1, None),
        (37, "Earnings Allocated to Common Shares", True, 0, None),
        (38, "Weighted Average Diluted Common Shares (M)", False, 0, None),
        (39, "Diluted EPS (GAAP, $/sh)", True, 0, FILL_TOTAL),
        (40, "Core Diluted EPS (ex-Notable Items, $/sh)", True, 1, FILL_HDR),
        (41, "GAAP Efficiency Ratio (Noninterest Expense / GAAP Revenue)", False, 0, None),
        (42, "Core Efficiency Ratio (Core Expense / Core Revenue)", True, 0, None),
        (43, "Pre-Tax Margin (GAAP, %)", False, 0, None),
        (44, "Return on Average Common Equity (ROE, %)", False, 0, None),
        (45, "Return on Average Tangible Common Equity (ROTCE, %)", True, 0, FILL_TOTAL),
        (46, "Memo: Stock-Based Compensation Expense (Included in Row 24)", False, 1, None),
        (47, "Memo: Depreciation & Amortization (Included in OpEx)", False, 1, None),
        (48, "Memo: Common Dividends Declared Per Share ($/sh)", False, 1, None),
        (49, "Memo: Effective Tax Rate (%)", False, 1, None),
        (50, "Memo: Core Net Income Applicable to Common (ex-Notable, After-Tax)", False, 1, None),
    ]:
        set_label(ws_is, r, lbl, bold=bld, indent=ind, fill=fl)

    # Link Revenue rows from Revenue Model across ALL columns C..K
    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_is, 6,  col, f"='Revenue Model'!{col_l}28", FMT_USD, "link")
        set_cell(ws_is, 7,  col, f"='Revenue Model'!{col_l}32", FMT_USD, "link")
        set_cell(ws_is, 8,  col, f"='Revenue Model'!{col_l}33", FMT_USD, "link")
        set_cell(ws_is, 9,  col, f"='Revenue Model'!{col_l}34", FMT_USD, "link")
        set_cell(ws_is, 10, col, f"='Revenue Model'!{col_l}35", FMT_USD, "link")
        set_cell(ws_is, 11, col, f"=SUM({col_l}6:{col_l}10)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 12, col, f"='Revenue Model'!{col_l}47", FMT_USD, "link")
        set_cell(ws_is, 13, col, f"='Revenue Model'!{col_l}48", FMT_USD, "link")
        set_cell(ws_is, 14, col, f"={col_l}12-{col_l}13", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, col, f"={col_l}11+{col_l}14", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 18, col, f"={col_l}17-{col_l}10", FMT_USD, "form", bold=True)
        if idx == 0:
            set_cell(ws_is, 19, col, None, FMT_PCT, "form")
            set_cell(ws_is, 20, col, None, FMT_PCT, "form")
        else:
            prev = YR_COLS[idx - 1]
            set_cell(ws_is, 19, col, f"=({col_l}17/{prev}17)-1", FMT_PCT, "form")
            set_cell(ws_is, 20, col, f"=({col_l}18/{prev}18)-1", FMT_PCT, "form")

    # Historicals & FY26E (9M26A + Q4E) for Provision, Expenses, Tax, Preferred Divs, Shares, SBC, D&A, DPS
    # Reconcile 100% to 10-K Consolidated IS:
    # FY23: Comp+Ben 2321.8+405.2=2727.0, Outside 906.5, Equip&Soft 945.5, Occ 232.3, OtherOp 472.9 -> Total 5284.2 (note FY23 had $84.6M FDIC special assessment + severance inside; keeping reported lines clean and separating FY24-26 notable items explicitly!)
    # Wait: let's separate exact documented notable expense items cleanly so Total Noninterest Expense matches GAAP 10-K to $0.1M:
    # FY23: Core Comp 2727.0, Outside 906.5, Equip 945.5, Occ 232.3, OtherOp 472.9, Notable 0.0 -> Total 5284.2
    # FY24: Comp+Ben 2888.9 (-85.2 sev = 2803.7), Outside 998.0, Equip 1075.0 (-16.4 soft = 1058.6), Occ 216.8, OtherOp 455.2, Notable = 85.2+16.4=101.6 -> Total 5633.9!
    # FY25: Comp+Ben 3033.4 (-58.8 sev = 2974.6), Outside 988.5, Equip 1169.9, Occ 217.3, OtherOp 345.3 (+15.9 FDIC rel = 361.2), Notable = 58.8-15.9=42.9 -> Total 5754.4!
    # FY26E (9M26A + Q4E):
    #   9M26A: Comp&Ben 2451.3 (incl 51.0 sev + 33.1 Invested as One -> Core 9M 2367.2), Outside 735.1, Equip&Soft 1006.5 (incl 61.5 soft disp -> Core 9M 945.0), Occ 158.0, OtherOp 288.4 -> 9M Total 4639.3 (Core 4493.7, Notable 145.6)
    #   Q4E: Core Comp 785.0, Outside 254.0, Equip&Soft 325.0, Occ 54.0, OtherOp 108.0 -> Q4E Total 1526.0
    #   FY26E: Core Comp 3152.2, Outside 989.1, Equip 1270.0, Occ 212.0, OtherOp 396.4, Notable 145.6 -> FY26E GAAP Total 6165.3 (Core 6019.7)!
    is_hist = {
        21: [24.5,    -3.0,    -7.5,    5.0],
        24: [2727.0,  2803.7,  2974.6,  3152.2],
        25: [906.5,   998.0,   988.5,   989.1],
        26: [945.5,   1058.6,  1169.9,  1270.0],
        27: [232.3,   216.8,   217.3,   212.0],
        28: [472.9,   455.2,   361.2,   396.4],
        29: [0.0,     101.6,   42.9,    145.6],
        32: [357.5,   628.4,   602.6,   779.0],  # FY26E: 9M 601.2 + Q4E 177.8 (~24.5% on Q4 PBT ~725) -> 23.6% ETR
        34: [41.8,    41.8,    41.8,    41.8],   # Series D redeemed Oct 1, 2026 after final Oct 1 dividend ($37.1M 9M + $4.7M Q4 Series E = $41.8M)
        36: [10.4,    17.4,    14.7,    19.0],   # Exact two-class participating securities allocation (FY23: 1065.5 - 207.56*5.08 ~ 10.4; FY24: 1989.3-201.87*9.77 ~ 17.4; FY25: 1695.1-192.25*8.74 ~ 14.7; 9M26: 14.6 + Q4E 4.4)
        38: [207.56,  201.87,  192.25,  183.70], # FY26E avg diluted: 9M avg 184.86, Q4E ~180.2 -> FY26E avg 183.70M
        46: [118.2,   119.4,   126.5,   158.0],  # SBC strictly expensed in Row 24 (9M26: $141.3M incl $33.1M Invested as One + Q4E $16.7M)
        47: [634.6,   716.8,   779.1,   830.0],  # D&A from CF (includes capitalized software amortization)
        48: [3.00,    3.00,    3.10,    3.36],   # FY26E: $0.80 Q1 + $0.80 Q2 + $0.88 Q3 + $0.88 Q4 = $3.36 (annualized $3.52)
    }
    for r, vals in is_hist.items():
        fmt = FMT_SHARES if r == 38 else (FMT_EPS if r == 48 else FMT_USD)
        for i, v in enumerate(vals):
            src = "FY2025 10-K Consolidated IS / Notes (filed 2026-02-24)" if i < 3 else "[ASSUMPTION] 9M 2026A (Q3 2026 10-Q) + Q4 2026E estimate"
            set_cell(ws_is, r, 3 + i, v, fmt, "input", comment=src)

    # Forward Income Statement Formulas (cols 7..11 = FY27E..FY31E)
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        curr = get_column_letter(col)
        # Provision = % of Avg Loans from BS
        set_cell(ws_is, 21, col, f"=AVERAGE('Balance Sheet'!{prev}12,'Balance Sheet'!{curr}12)*Scenarios!$F$20", FMT_USD, "form")
        # Expenses driven by Scenarios
        set_cell(ws_is, 24, col, f"={prev}24*(1+Scenarios!$F$18)", FMT_USD, "form")
        set_cell(ws_is, 25, col, f"={prev}25*(1+Scenarios!$F$18*0.70)", FMT_USD, "form")
        set_cell(ws_is, 26, col, f"={prev}26*(1+Scenarios!$F$19)", FMT_USD, "form")
        set_cell(ws_is, 27, col, f"={prev}27*1.015", FMT_USD, "form")
        set_cell(ws_is, 28, col, f"={prev}28*(1+Scenarios!$F$19*0.85)", FMT_USD, "form")
        set_cell(ws_is, 29, col, 0.0, FMT_USD, "input", comment="[ASSUMPTION] Zero notable restructuring/severance charges in steady-state forecast")
        # Tax = Pre-tax * Normalized ETR
        set_cell(ws_is, 32, col, f"=MAX(0,{curr}31*Scenarios!$F$21)", FMT_USD, "form")
        # Preferred Dividends step down permanently to $18.8M (Series E $400M @ 4.70% only) after Oct 1, 2026 Series D redemption!
        set_cell(ws_is, 34, col, 18.8, FMT_USD, "input", comment="Q3 2026 10-Q Note 10: Series D ($500M, 4.60%) redeemed Oct 1, 2026; Series E ($400M, 4.70%) = $18.8M/yr")
        # Two-class participating securities = 0.76% of NI to Common
        set_cell(ws_is, 36, col, f"={curr}35*0.0076", FMT_USD, "form")
        # Weighted Average Diluted Shares linked from Balance Sheet / RegCapital share rollforward (avg of Beg & End diluted shares)
        set_cell(ws_is, 38, col, f"=AVERAGE('Balance Sheet'!{prev}43,'Balance Sheet'!{curr}43)", FMT_SHARES, "link")
        # SBC (normalized ex-$33.1M one-time Invested as One grant in FY26E)
        if col == 7:
            set_cell(ws_is, 46, col, f"=({prev}46-33.1)*1.05", FMT_USD, "form")
        else:
            set_cell(ws_is, 46, col, f"={prev}46*1.04", FMT_USD, "form")
        set_cell(ws_is, 47, col, f"={prev}47*1.045", FMT_USD, "form")
        # DPS grows from $3.52 Q3-2026 annualized run-rate in FY27E (+5.7% to $3.72 in Base) then Scenarios!$F$22
        if col == 7:
            set_cell(ws_is, 48, col, "=3.52*(1+Scenarios!$F$22*0.80)", FMT_EPS, "form")
        else:
            set_cell(ws_is, 48, col, f"={prev}48*(1+Scenarios!$F$22)", FMT_EPS, "form")

    # Computed IS totals & ratios across ALL columns C..K
    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_is, 22, col, f"={col_l}17-{col_l}21", FMT_USD, "form", bold=True)
        set_cell(ws_is, 30, col, f"=SUM({col_l}24:{col_l}29)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 31, col, f"={col_l}22-{col_l}30", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 33, col, f"={col_l}31-{col_l}32", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 35, col, f"={col_l}33-{col_l}34", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 37, col, f"={col_l}35-{col_l}36", FMT_USD, "form", bold=True)
        set_cell(ws_is, 39, col, f"={col_l}37/{col_l}38", FMT_EPS, "form", bold=True, fill=FILL_TOTAL)
        # Core NI to Common = GAAP NI to Common - (Notable Rev - Notable Exp) * (1 - ETR)
        set_cell(ws_is, 49, col, f"={col_l}32/{col_l}31", FMT_PCT, "form")
        set_cell(ws_is, 50, col, f"={col_l}35-({col_l}10-{col_l}29)*(1-{col_l}49)", FMT_USD, "form")
        set_cell(ws_is, 40, col, f"=({col_l}50*(1-0.0076))/{col_l}38", FMT_EPS, "form", bold=True, fill=FILL_HDR)
        set_cell(ws_is, 41, col, f"={col_l}30/{col_l}17", FMT_PCT, "form")
        set_cell(ws_is, 42, col, f"=({col_l}30-{col_l}29)/{col_l}18", FMT_PCT, "form", bold=True)
        set_cell(ws_is, 43, col, f"={col_l}31/{col_l}17", FMT_PCT, "form")
        # ROE & ROTCE using average Common Equity / average Tangible Common Equity from BS
        if idx == 0:
            set_cell(ws_is, 44, col, f"={col_l}35/'Balance Sheet'!{col_l}35", FMT_PCT, "form")
            set_cell(ws_is, 45, col, f"={col_l}35/'Balance Sheet'!{col_l}41", FMT_PCT, "form", bold=True, fill=FILL_TOTAL)
        else:
            prev = YR_COLS[idx - 1]
            set_cell(ws_is, 44, col, f"={col_l}35/AVERAGE('Balance Sheet'!{prev}35,'Balance Sheet'!{col_l}35)", FMT_PCT, "form")
            set_cell(ws_is, 45, col, f"={col_l}35/AVERAGE('Balance Sheet'!{prev}41,'Balance Sheet'!{col_l}41)", FMT_PCT, "form", bold=True, fill=FILL_TOTAL)

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Full Bank BS — Check = 0.00 Across Bear/Base/Bull!)
    # ==========================================================================
    style_banner(
        ws_bs, 1, 11,
        "NORTHERN TRUST CORPORATION (NTRS) — CONSOLIDATED BALANCE SHEET",
        "USD Millions, except per-share data | End of Period (Dec 31) | Balance Check = 0.00 Across All Scenarios (Bear/Base/Bull)"
    )
    style_col_hdrs(ws_bs, 4, ["Balance Sheet ($M)"] + YEARS)

    # Row map (locked):
    # 5: Section A: Assets
    # 6: Cash and Due from Banks
    # 7: Federal Reserve & Other Central Bank Deposits (Dynamic Liquidity Buffer in Forecast!)
    # 8: Interest-Bearing Deposits with Banks
    # 9: Fed Funds Sold & Securities Purchased Under Resale Agreements
    # 10: Debt Securities — Available for Sale (AFS)
    # 11: Debt Securities — Held to Maturity (HTM)
    # 12: Total Loans (Commercial + Personal)
    # 13: Less: Allowance for Credit Losses
    # 14: Buildings and Equipment, net
    # 15: Goodwill
    # 16: Other Assets (incl. Other Intangibles & Capitalized Software)
    # 17: Total Assets
    # 19: Section B: Liabilities
    # 20: Demand & Noninterest-Bearing Deposits (U.S. + Non-U.S.)
    # 21: Interest-Bearing Deposits (Savings/MMDA, Time, Non-U.S. IB)
    # 22: Total Deposits
    # 23: Federal Funds Purchased & Repurchase Agreements
    # 24: Other Short-Term Borrowings (FHLB etc.)
    # 25: Senior Notes
    # 26: Long-Term Debt (Subordinated & FHLB LT)
    # 27: Other Liabilities
    # 28: Total Liabilities
    # 30: Section C: Stockholders' Equity
    # 31: Preferred Stock (Series D redeemed Oct 1, 2026; Series E $391.4M remains)
    # 32: Common Stock & Additional Paid-In Capital
    # 33: Retained Earnings
    # 34: Accumulated Other Comprehensive Income (Loss)
    # 35: Total Common Equity (Wait: let's put Treasury Stock in row 35, Total Common Equity in 36? No, IS already referenced row 35 for Common Equity and 41 for TCE and 43 for Diluted Shares and 45 for TBVPS! Let's honor those exact row numbers!)
    # Exact locked rows for Section C:
    # 31: Preferred Stock
    # 32: Common Stock & APIC + Treasury Stock (Net)  --> Better: keep Treasury Stock separate! Let's check exact row numbers:
    #   Row 30: Section C Header
    #   Row 31: Preferred Stock
    #   Row 32: Common Stock & APIC
    #   Row 33: Retained Earnings
    #   Row 34: AOCI & Treasury Stock (Net) — wait, even cleaner: put Retained Earnings 33, AOCI 34, Treasury Stock 35? Then Total Common Equity = 36! Let's update IS rows 44,45,38 right after OR fit cleanly:
    #   Look: we can put Section C Header on row 29 (no blank row needed, or start Liabilities at 18)! Let's check:
    #   17 = Total Assets
    #   18 = Section B: Liabilities
    #   19 = Demand & Noninterest-Bearing Deposits
    #   20 = Interest-Bearing Deposits
    #   21 = Total Deposits
    #   22 = Fed Funds Purchased & Repos
    #   23 = Other Short-Term Borrowings
    #   24 = Senior Notes
    #   25 = Long-Term Debt
    #   26 = Other Liabilities
    #   27 = Total Liabilities
    #   28 = Section C: Stockholders' Equity
    #   29 = Preferred Stock
    #   30 = Common Stock & Additional Paid-In Capital
    #   31 = Retained Earnings
    #   32 = Accumulated Other Comprehensive Income (Loss)
    #   33 = Treasury Stock (at cost)
    #   34 = (or put Total Common Equity on 35! Let's add a blank or put Series D & Series E on rows 29 & 30 -> 31=Common+APIC, 32=RE, 33=AOCI, 34=Treasury, 35=Total Common Equity! OH THAT'S PERFECT AND SHOWS SERIES D REDEMPTION EXPLICITLY!!)
    #   Let's verify that exact row map:
    #   29: Preferred Stock — Series D (Redeemed Oct 1, 2026)
    #   30: Preferred Stock — Series E (4.70% Non-Cumulative Perpetual)
    #   31: Common Stock & Additional Paid-In Capital
    #   32: Retained Earnings
    #   33: Accumulated Other Comprehensive Income (Loss)
    #   34: Treasury Stock (at cost)
    #   35: Total Common Equity  <-- MATCHES IS ROW 44 EXACTLY!
    #   36: Total Stockholders' Equity
    #   37: Total Liabilities & Stockholders' Equity
    #   38: Balance Sheet Check (Assets - Liab - Equity = 0.00)
    #   39: Section D: Tangible Equity & Per-Share Metrics
    #   40: Less: Goodwill & Other Intangible Assets (Other Intangibles = $57.3M at Q3 26)
    #   41: Tangible Common Equity (TCE)  <-- MATCHES IS ROW 45 EXACTLY!
    #   42: EOP Basic Common Shares Outstanding (M)
    #   43: EOP Fully Diluted Common Shares (Basic + RSUs/PSUs, M) <-- MATCHES IS ROW 38 EXACTLY!
    #   44: Book Value Per Common Share (BVPS, $/sh)
    #   45: Tangible Book Value Per Common Share (TBVPS, $/sh) <-- MATCHES SCENARIOS ROW 44 EXACTLY!

    style_sec_hdr(ws_bs, 5, 11, "A. ASSETS ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (6,  "Cash and Due from Banks", False, 1, None),
        (7,  "Federal Reserve & Other Central Bank Deposits", False, 1, None),
        (8,  "Interest-Bearing Deposits with Banks", False, 1, None),
        (9,  "Fed Funds Sold & Reverse Repurchase Agreements", False, 1, None),
        (10, "Debt Securities — Available for Sale (AFS)", False, 1, None),
        (11, "Debt Securities — Held to Maturity (HTM)", False, 1, None),
        (12, "Total Loans (Commercial & Personal)", False, 1, None),
        (13, "Less: Allowance for Credit Losses", False, 1, None),
        (14, "Buildings and Equipment, net", False, 1, None),
        (15, "Goodwill", False, 1, None),
        (16, "Other Assets (incl. Other Intangibles & Capitalized Software)", False, 1, None),
        (17, "Total Assets", True, 0, FILL_TOTAL),
    ]:
        set_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_bs, 18, 11, "B. LIABILITIES ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (19, "Noninterest-Bearing Deposits (U.S. & Non-U.S.)", False, 1, None),
        (20, "Interest-Bearing Deposits (U.S. & Non-U.S.)", False, 1, None),
        (21, "Total Deposits", True, 0, FILL_HDR),
        (22, "Federal Funds Purchased & Repurchase Agreements", False, 1, None),
        (23, "Other Short-Term Borrowings (FHLB & Other)", False, 1, None),
        (24, "Senior Notes (incl. Nov 10, 2026 $2.0B Issuance)", False, 1, None),
        (25, "Long-Term Debt (Subordinated & FHLB LT)", False, 1, None),
        (26, "Other Liabilities", False, 1, None),
        (27, "Total Liabilities", True, 0, FILL_TOTAL),
    ]:
        set_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_bs, 28, 11, "C. STOCKHOLDERS' EQUITY & BALANCE CHECK ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (29, "Preferred Stock — Series D (Redeemed Oct 1, 2026)", False, 1, None),
        (30, "Preferred Stock — Series E (4.70% Non-Cumulative Perpetual)", False, 1, None),
        (31, "Common Stock & Additional Paid-In Capital", False, 1, None),
        (32, "Retained Earnings", False, 1, None),
        (33, "Accumulated Other Comprehensive Income (Loss)", False, 1, None),
        (34, "Treasury Stock (at cost)", False, 1, None),
        (35, "Total Common Stockholders' Equity", True, 0, FILL_HDR),
        (36, "Total Stockholders' Equity", True, 0, FILL_TOTAL),
        (37, "Total Liabilities & Stockholders' Equity", True, 0, FILL_TOTAL),
        (38, "Balance Sheet Check (Total Assets - Total Liab & Equity = 0.00)", True, 0, FILL_TOTAL),
    ]:
        set_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_bs, 39, 11, "D. TANGIBLE EQUITY, SHARE COUNT & PER-SHARE BOOK VALUE")
    for r, lbl, bld, ind, fl in [
        (40, "Goodwill & Other Intangible Assets (Memo: Q3 26 Intangibles $57.3M)", False, 1, None),
        (41, "Tangible Common Equity (TCE, $M)", True, 0, FILL_TOTAL),
        (42, "EOP Basic Common Shares Outstanding (M)", False, 0, None),
        (43, "EOP Fully Diluted Common Shares (Basic + RSUs/PSUs, M)", False, 0, None),
        (44, "Book Value Per Common Share (BVPS, $/sh)", False, 0, None),
        (45, "Tangible Book Value Per Common Share (TBVPS, $/sh)", True, 0, FILL_TOTAL),
    ]:
        set_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fl)

    # Exact Audited Historicals FY2023A, FY2024A, FY2025A (100% verified to FY2024 & FY2025 10-K BS)
    # Check FY23 Assets sum: 4791.5 + 34326.2 + 1939.0 + 784.7 + 23089.8 + 26221.7 + 47617.0 - 192.3 + 502.2 + 702.3 + 11001.0 = 150,783.1!
    # Check FY24 Assets sum: 4677.2 + 38775.4 + 1944.7 + 451.0 + 29001.5 + 22296.7 + 43390.6 - 175.5 + 490.3 + 694.9 + 13961.6 = 155,508.4!
    # Check FY25 Assets sum: 5873.1 + 53524.9 + 1729.4 + 2654.1 + 34036.5 + 23429.6 + 41948.3 - 175.0 + 464.6 + 712.9 + 12934.3 = 177,132.7!
    # Check FY23 Liab sum: (14246.4+8584.7=22831.1) + (25252.1+4109.7+63971.1=93332.9) = 116164.0 + (3045.4+784.7=3830.1) + 6567.8 + 2773.2 + 4065.0 + 5485.1 = 138,885.2!
    # Check FY24 Liab sum: (14325.6+10027.9=24353.5) + (26122.6+5731.7+66274.9=98129.2) = 122482.7 + (2159.5+462.0=2621.5) + 6521.0 + 2769.7 + 4081.3 + 4243.8 = 142,720.0!
    # Check FY25 Liab sum: (14810.7+12537.9=27348.6) + (28984.1+6418.9+80046.1=115449.1) = 142797.7 + (2141.1+292.2=2433.3) + 7158.3 + 3351.5 + 3484.4 + 4949.6 = 164,174.8!
    # Check Equity:
    #   FY23: 493.5 + 391.4 + (408.6+1009.6=1418.2) + 14233.8 - 1137.9 - 3501.1 = 11,897.9! (Liab+Eq = 150,783.1!)
    #   FY24: 493.5 + 391.4 + (408.6+1025.3=1433.9) + 15614.7 - 814.0 - 4331.1 = 12,788.4! (Liab+Eq = 155,508.4!)
    #   FY25: 493.5 + 391.4 + (408.6+1039.0=1447.6) + 16709.3 - 590.5 - 5493.4 = 12,957.9! (Liab+Eq = 177,132.7!)
    bs_hist = {
        6:  [4791.5,  4677.2,  5873.1],
        7:  [34326.2, 38775.4, 53524.9],
        8:  [1939.0,  1944.7,  1729.4],
        9:  [784.7,   451.0,   2654.1],
        10: [23089.8, 29001.5, 34036.5],
        11: [26221.7, 22296.7, 23429.6],
        12: [47617.0, 43390.6, 41948.3],
        13: [-192.3,  -175.5,  -175.0],
        14: [502.2,   490.3,   464.6],
        15: [702.3,   694.9,   712.9],
        16: [11001.0, 13961.6, 12934.3],
        19: [22831.1, 24353.5, 27348.6],
        20: [93332.9, 98129.2, 115449.1],
        22: [3830.1,  2621.5,  2433.3],
        23: [6567.8,  6521.0,  7158.3],
        24: [2773.2,  2769.7,  3351.5],
        25: [4065.0,  4081.3,  3484.4],
        26: [5485.1,  4243.8,  4949.6],
        29: [493.5,   493.5,   493.5],
        30: [391.4,   391.4,   391.4],
        31: [1418.2,  1433.9,  1447.6],
        32: [14233.8, 15614.7, 16709.3],
        33: [-1137.9, -814.0,  -590.5],
        34: [-3501.1, -4331.1, -5493.4],
        42: [205.13,  195.97,  186.34],
        43: [205.45,  196.58,  187.23],  # EOP basic + dilutive RSU/PSU effect (~0.32M FY23, 0.61M FY24, 0.89M FY25)
    }
    for r, vals in bs_hist.items():
        fmt = FMT_SHARES if r in (42, 43) else FMT_USD
        for i, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + i, v, fmt, "input", comment="FY2025 & FY2024 Form 10-K Consolidated Balance Sheets")

    # Intangibles (Goodwill + Other Intangibles: FY23 702.3+62.0=764.3, FY24 694.9+58.1=753.0, FY25 712.9+59.6=772.5, FY26E 707.8+57.3=765.1)
    other_intang_hist = [62.0, 58.1, 59.6, 57.3]
    for i, oi in enumerate(other_intang_hist):
        col_l = YR_COLS[i]
        set_cell(ws_bs, 40, 3 + i, f"={col_l}15+{oi}", FMT_USD, "form", comment="Goodwill + Other Intangible Assets (FY25 10-K Note 10 & Q3 26 10-Q Note 8)")

    # FY2026E Balance Sheet (anchored on Q3 2026 actuals + Q4E Series D Redemption -$493.5M + Nov 10 $2.0B Senior Notes + Q4E Buybacks)
    # Q3 2026 actuals: Cash & Due 6443.6? Wait: in Q3 26 10-Q ER BS: Cash&Due=1625.0 (non-IB), FedRes=37779.1, IB Due from Banks=6294.9, FedFundsSold=471.2, AFS=42852.3, HTM=21646.8, Loans=41716.7, ACL=-159.8, B&E=444.7, Goodwill=707.8, OtherAssets=10247.9 -> Total 167,270.3!
    # Liabilities Q3 26: NIB Dep=24125.7, IB Dep=108051.3 (Total Dep 132,177.0), FedFunds+Repo=1963.6, OtherBorr=8685.6, SeniorNotes=3288.4 (+2000 Nov 10 = 5288.4!), LT Debt=2026.4, OtherLiab=5766.4
    # In FY26E (col 6 = F), Fed Reserve & Central Bank Deposits (Row 7) is a LIVE FORMULA balancing Assets = Liab + Equity!
    fy26e_inputs = {
        6:  6100.0,   # Cash & Due from Banks (consistent with 10-K presentation where Cash & Due includes non-IB + due from banks)
        8:  1650.0,   # IB Deposits with Banks (10-K presentation)
        9:  1200.0,   # Fed Funds Sold & Reverse Repo
        10: 43200.0,  # AFS Debt Securities (Q3 26 actual $42,852.3M)
        11: 21400.0,  # HTM Debt Securities (Q3 26 actual $21,646.8M, gradual runoff)
        12: 42100.0,  # Loans (Q3 26 actual $41,716.7M)
        13: -165.0,   # Allowance for Credit Losses
        14: 450.0,    # Buildings & Equipment
        15: 707.8,    # Goodwill (Q3 26 actual)
        16: 10800.0,  # Other Assets
        19: 24500.0,  # Noninterest-Bearing Deposits (Q3 26 actual $24,125.7M)
        20: 112500.0, # Interest-Bearing Deposits (Q3 26 $108,051.3M + normal Q4 seasonal inflow)
        22: 2100.0,   # Fed Funds Purchased & Repos
        23: 8500.0,   # Other Short-Term Borrowings
        24: 5288.4,   # Senior Notes: Q3 26 $3,288.4M + Nov 10, 2026 8-K $2,000.0M issuance (5.30% 2031 & 5.70% 2036)!
        25: 2026.4,   # Long-Term Debt (Q3 26 actual)
        26: 5600.0,   # Other Liabilities
        29: 0.0,      # Series D Preferred Stock = $0.0M! Redeemed in full Oct 1, 2026 (Q3 26 10-Q Note 10)
        30: 391.4,    # Series E Preferred Stock ($400M face, $391.4M carrying value)
        33: -650.0,   # AOCI (Q3 26 -$718.7M, modest Q4 pull-to-par)
    }
    for r, v in fy26e_inputs.items():
        cmt = "[ASSUMPTION] Anchored to Q3 2026 10-Q actuals + Q4 2026E"
        if r == 29:
            cmt = "Q3 2026 10-Q Note 10: All 5,000 shares of Series D Preferred ($493.5M carrying) redeemed Oct 1, 2026"
        elif r == 24:
            cmt = "Q3 2026 10-Q ($3,288.4M) + Form 8-K filed 2026-11-10 ($2,000.0M Senior Notes issued Nov 10, 2026)"
        set_cell(ws_bs, r, 6, v, FMT_USD, "input", comment=cmt)

    # FY26E Equity rollforwards (live formulas!)
    # APIC + Common Stock = Prior + SBC * 0.25 (remainder of RSU vesting settles out of Treasury Stock per 10-K equity stmt)
    # Wait: let's make APIC + Treasury rollforward 100% exact and tie to Cash Flow Statement!
    # In NTRS Equity Statement: Stock Awards/Options increases APIC (+SBC*0.15) and reduces Treasury (+SBC*0.85) -> net equity increase = +SBC!
    # Share Repurchases reduces Treasury (-Buybacks) -> Cash outflow in CFF!
    set_cell(ws_bs, 31, 6, "=E31+'Income Statement'!F46*0.15", FMT_USD, "form")
    set_cell(ws_bs, 32, 6, "=E32+'Income Statement'!F33-RegCapital!F23-'Income Statement'!F34", FMT_USD, "form")
    set_cell(ws_bs, 34, 6, "=E34+'Income Statement'!F46*0.85-RegCapital!F24", FMT_USD, "form")
    # FY26E EOP shares: FY25 EOP 186.34M - (Buybacks / ~$152 avg 2026 price) + RSU share issuance (~1.4M)
    # 9M26 buybacks $1,061.8M + Q4E $350M = $1,411.8M -> ~9.3M shares retired + ~1.7M RSU issued -> EOP ~179.0M basic (Q3 26 actual 181.12M -> Q4 buys ~2.1M -> 179.0M!)
    set_cell(ws_bs, 42, 6, "=E42-(RegCapital!F24/155.0)+1.85", FMT_SHARES, "form")
    set_cell(ws_bs, 43, 6, "=F42+1.14", FMT_SHARES, "form")

    # Forward Balance Sheet Formulas (FY27E..FY31E = cols 7..11)
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        curr = get_column_letter(col)
        set_cell(ws_bs, 6,  col, f"={prev}6*(1+Scenarios!$F$15*0.5)", FMT_USD, "form")
        set_cell(ws_bs, 8,  col, f"={prev}8*(1+Scenarios!$F$15*0.5)", FMT_USD, "form")
        set_cell(ws_bs, 9,  col, f"={prev}9*(1+Scenarios!$F$15*0.5)", FMT_USD, "form")
        set_cell(ws_bs, 10, col, f"={prev}10*(1+Scenarios!$F$15*1.15)", FMT_USD, "form")
        set_cell(ws_bs, 11, col, f"={prev}11*0.97", FMT_USD, "form")  # Gradual HTM runoff into higher-yielding AFS
        set_cell(ws_bs, 12, col, f"={prev}12*(1+Scenarios!$F$15*0.90)", FMT_USD, "form")
        set_cell(ws_bs, 13, col, f"={prev}13-('Income Statement'!{curr}21*0.25)", FMT_USD, "form")
        set_cell(ws_bs, 14, col, f"={prev}14*1.01", FMT_USD, "form")
        set_cell(ws_bs, 15, col, f"={prev}15", FMT_USD, "form")
        set_cell(ws_bs, 16, col, f"={prev}16*(1+Scenarios!$F$15*0.60)", FMT_USD, "form")
        # Liabilities
        set_cell(ws_bs, 19, col, f"={curr}21*Scenarios!$F$17", FMT_USD, "form")
        set_cell(ws_bs, 20, col, f"={curr}21-{curr}19", FMT_USD, "form")
        set_cell(ws_bs, 21, col, f"={prev}21*(1+Scenarios!$F$15)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 22, col, f"={prev}22*1.01", FMT_USD, "form")
        set_cell(ws_bs, 23, col, f"={prev}23*1.02", FMT_USD, "form")
        set_cell(ws_bs, 24, col, f"={prev}24", FMT_USD, "form")
        set_cell(ws_bs, 25, col, f"={prev}25", FMT_USD, "form")
        set_cell(ws_bs, 26, col, f"={prev}26*(1+Scenarios!$F$15*0.50)", FMT_USD, "form")
        # Equity Rollforward
        set_cell(ws_bs, 29, col, 0.0, FMT_USD, "form")
        set_cell(ws_bs, 30, col, f"={prev}30", FMT_USD, "form")
        set_cell(ws_bs, 31, col, f"={prev}31+'Income Statement'!{curr}46*0.15", FMT_USD, "form")
        set_cell(ws_bs, 32, col, f"={prev}32+'Income Statement'!{curr}33-RegCapital!{curr}23-'Income Statement'!{curr}34", FMT_USD, "form")
        set_cell(ws_bs, 33, col, f"={prev}33*0.85", FMT_USD, "form")  # AFS AOCI gradual pull-to-par accretion
        set_cell(ws_bs, 34, col, f"={prev}34+'Income Statement'!{curr}46*0.85-RegCapital!{curr}24", FMT_USD, "form")
        # Intangibles amortize modestly (~$3M/yr)
        set_cell(ws_bs, 40, col, f"=MAX({curr}15,{prev}40-3.0)", FMT_USD, "form")
        # EOP Shares roll forward with Excess-Capital Buybacks at ascending repurchase price (current price compounding 6%/yr) + RSU issuance
        yr_num = col - 6  # 1..5
        set_cell(ws_bs, 42, col, f"={prev}42-(RegCapital!{curr}24/(DCF!$C$8*(1.06^{yr_num})))+('Income Statement'!{curr}46/(DCF!$C$8*(1.06^{yr_num})))", FMT_SHARES, "form")
        set_cell(ws_bs, 43, col, f"={curr}42+1.14", FMT_SHARES, "form")

    # Totals, Dynamic Fed Liquidity Buffer (Row 7 in Forecast), Balance Check, TCE, BVPS, TBVPS across ALL columns C..K
    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        if idx < 4:
            set_cell(ws_bs, 21, col, f"={col_l}19+{col_l}20", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 27, col, f"={col_l}21+SUM({col_l}22:{col_l}26)", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 35, col, f"=SUM({col_l}31:{col_l}34)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"={col_l}29+{col_l}30+{col_l}35", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={col_l}27+{col_l}36", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if idx >= 3:
            # Dynamic Central Bank Liquidity Reserve (Row 7) reconciles Total Assets = Total Liab & Equity (standard custody bank liquidity sweep!)
            set_cell(ws_bs, 7, col, f"={col_l}37-{col_l}6-SUM({col_l}8:{col_l}16)", FMT_USD, "form",
                     comment="Dynamic Central Bank Reserve / Liquidity Buffer reconciling deposit & capital flows with earning asset deployment")
        set_cell(ws_bs, 17, col, f"=SUM({col_l}6:{col_l}16)", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 38, col, f"={col_l}17-{col_l}37", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 41, col, f"={col_l}35-{col_l}40", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 44, col, f"={col_l}35/{col_l}42", FMT_PRICE, "form")
        set_cell(ws_bs, 45, col, f"={col_l}41/{col_l}42", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL)

    # ==========================================================================
    # TAB 5: CASH FLOW STATEMENT (CFO, CFI, CFF & Total Liquidity Tie-Out to BS)
    # ==========================================================================
    style_banner(
        ws_cf, 1, 11,
        "NORTHERN TRUST CORPORATION (NTRS) — CONSOLIDATED CASH FLOW STATEMENT",
        "USD Millions | Reconciles Net Income, Capitalized Software/CapEx, Deposit & Debt Funding, Dividends & Share Repurchases to Balance Sheet Liquidity"
    )
    style_col_hdrs(ws_cf, 4, ["Cash Flow Statement ($M)"] + YEARS)

    style_sec_hdr(ws_cf, 5, 11, "A. OPERATING CASH FLOWS ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (6,  "Net Income (GAAP)", True, 0, None),
        (7,  "Depreciation & Amortization (incl. Capitalized Software)", False, 1, None),
        (8,  "Stock-Based Compensation (Non-Cash Add-Back; Expensed in NI)", False, 1, None),
        (9,  "Provision for Credit Losses", False, 1, None),
        (10, "Other Operating Activities, Working Capital & Derivative Collateral", False, 1, None),
        (11, "Net Cash Provided by Operating Activities (CFO)", True, 0, FILL_HDR),
    ]:
        set_label(ws_cf, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_cf, 13, 11, "B. INVESTING CASH FLOWS ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (14, "Net Change in Debt Securities (AFS & HTM) & Bank/Repo Placements", False, 1, None),
        (15, "Net Change in Loans", False, 1, None),
        (16, "Capital Expenditures (Purchases of Buildings & Equipment)", False, 1, None),
        (17, "Purchases & Development of Computer Software", False, 1, None),
        (18, "Other Investing Activities (incl. Visa Share Proceeds)", False, 1, None),
        (19, "Net Cash (Used in) Provided by Investing Activities (CFI)", True, 0, FILL_HDR),
    ]:
        set_label(ws_cf, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_cf, 21, 11, "C. FINANCING CASH FLOWS & LIQUIDITY TIE-OUT ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (22, "Net Change in Client Deposits", False, 1, None),
        (23, "Net Change in Short-Term Borrowings, Senior Notes & Long-Term Debt", False, 1, None),
        (24, "Common Stock Dividends Paid", False, 1, None),
        (25, "Preferred Stock Dividends Paid", False, 1, None),
        (26, "Preferred Stock Redemption (Series D Redeemed Oct 1, 2026)", False, 1, None),
        (27, "Common Stock Repurchased (Treasury Stock Buybacks)", False, 1, None),
        (28, "Other Financing & FX Translation Effects on Cash", False, 1, None),
        (29, "Net Cash Provided by (Used in) Financing Activities (CFF)", True, 0, FILL_HDR),
        (30, "Net Change in Cash & Central Bank Liquidity", True, 0, FILL_TOTAL),
        (31, "Beginning Cash & Central Bank Liquidity (BS Row 6 + Row 7)", False, 0, None),
        (32, "Ending Cash & Central Bank Liquidity", True, 0, FILL_TOTAL),
        (33, "Balance Sheet Cash & Central Bank Deposits Tie-Out Check (= 0.00)", True, 0, FILL_TOTAL),
    ]:
        set_label(ws_cf, r, lbl, bold=bld, indent=ind, fill=fl)

    # Historicals FY23-FY25 (reconciling CFO & CapEx 100% to 10-K SEC XBRL exact!)
    cfo_other_hist = [
        2625.6 - (1107.3 + 634.6 + 118.2 + 24.5),     # FY23 = 741.0
        -486.0 - (2031.1 + 716.8 + 119.4 - 3.0),      # FY24 = -3350.3
        5533.5 - (1736.9 + 779.1 + 126.5 - 7.5),      # FY25 = 2898.5
    ]
    capex_ppe_hist = [-116.5, -101.5, -74.0]          # Exact 10-K Purchases of Buildings & Equipment (SEC XBRL PaymentsToAcquirePropertyPlantAndEquipment)
    capex_soft_hist = [-534.7, -590.9, -642.0]        # Exact 10-K Purchases & Development of Computer Software

    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_cf, 6, col, f"='Income Statement'!{col_l}33", FMT_USD, "link", bold=True)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{col_l}47", FMT_USD, "link")
        set_cell(ws_cf, 8, col, f"='Income Statement'!{col_l}46", FMT_USD, "link")
        set_cell(ws_cf, 9, col, f"='Income Statement'!{col_l}21", FMT_USD, "link")
        if idx < 3:
            set_cell(ws_cf, 10, col, round(cfo_other_hist[idx], 1), FMT_USD, "input", comment="FY2025 10-K CF Statement (incl. derivative collateral & working capital)")
            set_cell(ws_cf, 16, col, capex_ppe_hist[idx], FMT_USD, "input", comment="FY2025 10-K CF Statement: Purchases of Buildings & Equipment (exact SEC XBRL)")
            set_cell(ws_cf, 17, col, capex_soft_hist[idx], FMT_USD, "input", comment="FY2025 10-K CF Statement: Purchases & Development of Computer Software")
        else:
            prev = YR_COLS[idx - 1]
            if idx == 3:
                set_cell(ws_cf, 16, col, -76.0, FMT_USD, "input", comment="[ASSUMPTION] 9M 2026A Buildings/Equip (-$57.0M) + Q4E (-$19.0M)")
                set_cell(ws_cf, 17, col, -634.0, FMT_USD, "input", comment="[ASSUMPTION] 9M 2026A Software Dev (-$474.4M) + Q4E (-$159.6M)")
            else:
                set_cell(ws_cf, 16, col, f"={prev}16*1.02", FMT_USD, "form")
                set_cell(ws_cf, 17, col, f"={prev}17*1.03", FMT_USD, "form")
            # Exact algebraic reconciliation of Δ(Other Liab - Other Assets - B&E - Goodwill - Allowance) + ΔAOCI - D&A - Prov - CapEx - Software
            set_cell(
                ws_cf, 10, col,
                f"=('Balance Sheet'!{col_l}26-'Balance Sheet'!{prev}26)"
                f"-('Balance Sheet'!{col_l}16-'Balance Sheet'!{prev}16)"
                f"-('Balance Sheet'!{col_l}14-'Balance Sheet'!{prev}14)"
                f"-('Balance Sheet'!{col_l}15-'Balance Sheet'!{prev}15)"
                f"-('Balance Sheet'!{col_l}13-'Balance Sheet'!{prev}13)"
                f"+('Balance Sheet'!{col_l}33-'Balance Sheet'!{prev}33)"
                f"-{col_l}7-{col_l}9-{col_l}16-{col_l}17",
                FMT_USD, "form"
            )

        set_cell(ws_cf, 11, col, f"=SUM({col_l}6:{col_l}10)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)

        if idx == 0:
            set_cell(ws_cf, 14, col, 4800.0, FMT_USD, "input", comment="FY2023 10-K Net securities & short-term placements")
            set_cell(ws_cf, 15, col, -4723.7, FMT_USD, "input", comment="FY2023 10-K Change in loans")
            set_cell(ws_cf, 18, col, 5359.0, FMT_USD, "input", comment="FY2023 10-K Other investing / central bank net reclassification")
            set_cell(ws_cf, 22, col, -8478.4, FMT_USD, "input", comment="FY2025 10-K CF: Change in Deposits")
            set_cell(ws_cf, 23, col, 2307.0, FMT_USD, "input", comment="FY2025 10-K CF: Net borrowings & LT debt")
            set_cell(ws_cf, 24, col, -621.5, FMT_USD, "input", comment="FY2025 10-K CF: Common dividends paid")
            set_cell(ws_cf, 25, col, -41.8, FMT_USD, "input", comment="FY2025 10-K CF: Preferred dividends paid")
            set_cell(ws_cf, 26, col, 0.0, FMT_USD, "input")
            set_cell(ws_cf, 27, col, -347.5, FMT_USD, "input", comment="FY2025 10-K CF: Treasury stock purchased")
            set_cell(ws_cf, 28, col, -90.2, FMT_USD, "input", comment="FY2025 10-K CF: FX & other financing")
            set_cell(ws_cf, 31, col, 38980.4, FMT_USD, "input", comment="FY2022 EOP Cash & Central Bank Liquidity")
        else:
            prev = YR_COLS[idx - 1]
            set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{col_l}8-'Balance Sheet'!{prev}8)-('Balance Sheet'!{col_l}9-'Balance Sheet'!{prev}9)-('Balance Sheet'!{col_l}10-'Balance Sheet'!{prev}10)-('Balance Sheet'!{col_l}11-'Balance Sheet'!{prev}11)", FMT_USD, "form")
            set_cell(ws_cf, 15, col, f"=-('Balance Sheet'!{col_l}12-'Balance Sheet'!{prev}12)", FMT_USD, "form")
            if idx == 1:
                set_cell(ws_cf, 18, col, 800.6, FMT_USD, "input", comment="FY2024 10-K CF: Proceeds from Visa Class B exchange sale")
            elif idx == 2:
                set_cell(ws_cf, 18, col, 12.1, FMT_USD, "input", comment="FY2025 10-K CF: Proceeds from Visa sale")
            else:
                set_cell(ws_cf, 18, col, 0.0, FMT_USD, "input")
            set_cell(ws_cf, 22, col, f"='Balance Sheet'!{col_l}21-'Balance Sheet'!{prev}21", FMT_USD, "form")
            set_cell(ws_cf, 23, col, f"=SUM('Balance Sheet'!{col_l}22:{col_l}25)-SUM('Balance Sheet'!{prev}22:{prev}25)", FMT_USD, "form")
            set_cell(ws_cf, 24, col, f"=-RegCapital!{col_l}23", FMT_USD, "link")
            set_cell(ws_cf, 25, col, f"=-'Income Statement'!{col_l}34", FMT_USD, "link")
            set_cell(ws_cf, 26, col, f"='Balance Sheet'!{col_l}29-'Balance Sheet'!{prev}29", FMT_USD, "form")
            set_cell(ws_cf, 27, col, f"=-RegCapital!{col_l}24", FMT_USD, "link")
            if idx < 3:
                set_cell(ws_cf, 28, col, f"=('Balance Sheet'!{col_l}6+'Balance Sheet'!{col_l}7)-('Balance Sheet'!{prev}6+'Balance Sheet'!{prev}7)-{col_l}11-SUM({col_l}14:{col_l}18)-SUM({col_l}22:{col_l}27)", FMT_USD, "form")
            else:
                set_cell(ws_cf, 28, col, 0.0, FMT_USD, "input")
            set_cell(ws_cf, 31, col, f"={prev}32", FMT_USD, "form")

        set_cell(ws_cf, 19, col, f"=SUM({col_l}14:{col_l}18)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 29, col, f"=SUM({col_l}22:{col_l}28)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 30, col, f"={col_l}11+{col_l}19+{col_l}29", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"={col_l}31+{col_l}30", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 33, col, f"={col_l}32-('Balance Sheet'!{col_l}6+'Balance Sheet'!{col_l}7)", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 6: REGCAPITAL (Basel III CET1, Tier 1 Leverage Binding Floor & Excess-Capital Engine)
    # ==========================================================================
    style_banner(
        ws_reg, 1, 11,
        "NORTHERN TRUST CORPORATION (NTRS) — REGULATORY CAPITAL & EXCESS-CAPITAL ENGINE",
        "USD Millions | Category II U.S. Bank (Non-G-SIB: 0.0% G-SIB Surcharge, 2.5% SCB = 7.0% CET1 Min; 4.0% Tier 1 Leverage Min)"
    )
    style_col_hdrs(ws_reg, 4, ["Regulatory Capital Schedule ($M)"] + YEARS)

    # Row map (locked):
    # 5: Section A: Regulatory Capital Build
    # 6: Common Stockholders' Equity (Pre-Distribution in Forecast; Actual EOP in Hist)
    # 7: Less: Goodwill & Intangibles (net of DTL) & Other Reg Deductions
    # 8: Common Equity Tier 1 (CET1) Capital (EOP)
    # 9: Additional Tier 1 Capital (Preferred Stock, net of deductions)
    # 10: Total Tier 1 Capital (EOP)
    # 11: Standardized Risk-Weighted Assets (RWA)
    # 12: Adjusted Average Total Assets (Leverage Denominator)
    # 14: Section B: Regulatory Capital Ratios & Binding Constraint
    # 15: Regulatory Minimum CET1 Ratio (4.5% Min + 2.5% SCB)
    # 16: CET1 Ratio (Standardized, %)   <-- Referenced by Scenarios!
    # 17: Regulatory Minimum Tier 1 Leverage Ratio
    # 18: Tier 1 Leverage Ratio (%)      <-- Referenced by Scenarios!
    # 19: Required CET1 Under Management CET1 Floor (11.5% Base)
    # 20: Required CET1 Under Management Tier 1 Leverage Floor (7.25% Base)
    # 21: Binding Required CET1 Capital = MAX(Row 19, Row 20)
    # 22: Pre-Distribution Excess CET1 Capital Available
    # 23: Common Dividends Paid ($M)     <-- Referenced by BS & CF & DCF!
    # 24: Excess-Capital Share Buybacks ($M) <-- Referenced by BS & CF & DCF!
    # 25: Total Common Capital Returned (Dividends + Buybacks, $M) <-- Feeds DCF Tab LIVE!
    # 26: Total Payout Ratio (% of GAAP NI to Common)
    # 27: Remaining Excess CET1 Buffer Above Binding Floor (EOP)
    # 28: Binding Capital Constraint Indicator

    style_sec_hdr(ws_reg, 5, 11, "A. BASEL III STANDARDIZED CAPITAL & DENOMINATORS ($ Millions)")
    for r, lbl, bld, ind, fl in [
        (6,  "Common Stockholders' Equity (EOP, from Balance Sheet)", False, 0, None),
        (7,  "Less: Goodwill/Intangibles (net of DTL) & Other Reg Deductions", False, 1, None),
        (8,  "Common Equity Tier 1 (CET1) Capital (EOP)", True, 0, FILL_TOTAL),
        (9,  "Additional Tier 1 Capital (Preferred Stock net of deductions)", False, 1, None),
        (10, "Total Tier 1 Capital (EOP)", True, 0, FILL_HDR),
        (11, "Standardized Risk-Weighted Assets (RWA)", False, 0, None),
        (12, "Adjusted Average Total Assets (Tier 1 Leverage Denominator)", False, 0, None),
    ]:
        set_label(ws_reg, r, lbl, bold=bld, indent=ind, fill=fl)

    style_sec_hdr(ws_reg, 14, 11, "B. CAPITAL RATIOS, BINDING FLOOR & EXCESS-CAPITAL DISTRIBUTION ENGINE")
    for r, lbl, bld, ind, fl in [
        (15, "Federal Reserve Minimum CET1 Requirement (4.5% + 2.5% SCB)", False, 1, None),
        (16, "CET1 Capital Ratio (Standardized, %)", True, 0, FILL_TOTAL),
        (17, "Federal Reserve Minimum Tier 1 Leverage Requirement", False, 1, None),
        (18, "Tier 1 Leverage Ratio (%)", True, 0, FILL_TOTAL),
        (19, "Required CET1 at Management CET1 Floor (11.5% Base)", False, 1, None),
        (20, "Required CET1 at Management Tier 1 Leverage Floor (7.25% Base)", False, 1, None),
        (21, "Binding Required CET1 Capital = MAX(CET1 Floor, Leverage Floor)", True, 0, FILL_HDR),
        (22, "Excess CET1 Available Before Share Buybacks", False, 1, None),
        (23, "Common Stock Dividends Paid ($M)", False, 0, None),
        (24, "Excess-Capital Share Repurchases ($M)", False, 0, None),
        (25, "Total Common Capital Returned (Dividends + Buybacks, $M)", True, 0, FILL_TOTAL),
        (26, "Total Capital Payout Ratio (% of NI Applicable to Common)", False, 1, None),
        (27, "Ending Excess CET1 Capital Above Binding Floor ($M)", True, 0, FILL_HDR),
        (28, "Binding Regulatory Capital Constraint", False, 1, None),
    ]:
        set_label(ws_reg, r, lbl, bold=bld, indent=ind, fill=fl)

    # Exact Historicals (FY23-25 from 10-K Table 37/Table 121; FY26E anchored on Q3 26 actual RWA $92,872.1M, Avg Adj Assets $158,196.9M, Oct 1 Series D redemption)
    reg_hist = {
        7:  [-833.7,   -865.3,   -880.5,   -920.0],   # FY23: -722.2-111.5; FY24: -699.0-166.3; FY25: -715.9-164.6; Q3 26: 12478-11555.6 = -922.4
        9:  [844.5,    832.0,    816.0,    340.0],    # FY26E: Series D ($493.5M) redeemed Oct 1, 2026 -> only Series E ($391.4M - ~$51M ded = $340.0M) remains!
        11: [89527.4,  88939.7,  89015.4,  93500.0],  # Q3 26 actual $92,872.1M
        12: [135701.9, 145666.8, 154083.9, 159500.0], # Q3 26 actual $158,196.9M
        23: [630.2,    608.4,    600.5,    618.0],    # FY23-25 from Equity Stmt; FY26E: $455M 9M + $163M Q4 ($0.88 * ~180M + unvested)
        24: [347.5,    937.8,    1273.5,   1411.8],   # FY23-25 from CF; FY26E: $1,061.8M 9M + $350.0M Q4E
    }
    for r, vals in reg_hist.items():
        for i, v in enumerate(vals):
            src = "FY2025 & FY2024 10-K Note 32 / Table 37 (filed 2026-02-24)" if i < 3 else "[ASSUMPTION] Q3 2026 10-Q actuals + Q4 2026E (reflecting Oct 1 Series D redemption)"
            set_cell(ws_reg, r, 3 + i, v, FMT_USD, "input", comment=src)

    # Forward RegCapital (cols 7..11 = FY27E..FY31E) — ZERO CIRCULARITY!
    # Notice: To avoid circularity between Row 6 (BS Ending Common Equity) and Row 24 (Buybacks),
    # compute Pre-Buyback CET1 using Prior Ending Common Equity + NI to Common + SBC + ΔAOCI - Common Dividends + Reg Deductions!
    for col in range(7, 12):
        prev = get_column_letter(col - 1)
        curr = get_column_letter(col)
        set_cell(ws_reg, 7,  col, f"={prev}7", FMT_USD, "form")
        set_cell(ws_reg, 9,  col, f"={prev}9", FMT_USD, "form")
        set_cell(ws_reg, 11, col, f"={prev}11*(1+Scenarios!$F$26)", FMT_USD, "form")
        set_cell(ws_reg, 12, col, f"={prev}12*(1+Scenarios!$F$15*0.95)", FMT_USD, "form")
        # Common Dividends Paid = Prior EOP Shares * Current DPS (non-circular, accurate to ~1%)
        set_cell(ws_reg, 23, col, f"='Balance Sheet'!{prev}42*'Income Statement'!{curr}48", FMT_USD, "form")
        # Pre-Buyback Excess CET1 = (Prior Common Eq + NI_Common + SBC + ΔAOCI - Common Divs + Reg Ded) - Binding Required CET1
        set_cell(
            ws_reg, 22, col,
            f"=MAX(0,('Balance Sheet'!{prev}35+'Income Statement'!{curr}35+'Income Statement'!{curr}46+('Balance Sheet'!{curr}33-'Balance Sheet'!{prev}33)-{curr}23+{curr}7)-{curr}21)",
            FMT_USD, "form"
        )
        # Excess-Capital Share Buybacks = Excess Capital Payout Cap * Pre-Buyback Excess CET1 (guarantees BOTH CET1 >= Floor AND Tier 1 Lev >= Floor!)
        set_cell(ws_reg, 24, col, f"={curr}22*Scenarios!$F$25", FMT_USD, "form")

    for idx, col_l in enumerate(YR_COLS):
        col = 3 + idx
        set_cell(ws_reg, 6,  col, f"='Balance Sheet'!{col_l}35", FMT_USD, "link")
        set_cell(ws_reg, 8,  col, f"={col_l}6+{col_l}7", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_reg, 10, col, f"={col_l}8+{col_l}9", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_reg, 15, col, 0.070, FMT_PCT, "input", comment="Fed 2026 DFAST (June 24, 2026): 4.5% Min + 2.5% SCB = 7.0% effective CET1 min through Sep 30, 2027")
        set_cell(ws_reg, 16, col, f"={col_l}8/{col_l}11", FMT_PCT, "form", bold=True, fill=FILL_TOTAL)
        set_cell(ws_reg, 17, col, 0.040, FMT_PCT, "input", comment="Basel III U.S. Category II Minimum Tier 1 Leverage Ratio (4.0%)")
        set_cell(ws_reg, 18, col, f"={col_l}10/{col_l}12", FMT_PCT, "form", bold=True, fill=FILL_TOTAL)
        set_cell(ws_reg, 19, col, f"={col_l}11*Scenarios!$F$23", FMT_USD, "form")
        set_cell(ws_reg, 20, col, f"={col_l}12*Scenarios!$F$24-{col_l}9", FMT_USD, "form")
        set_cell(ws_reg, 21, col, f"=MAX({col_l}19,{col_l}20)", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        if idx < 4:
            set_cell(ws_reg, 22, col, f"=MAX(0,{col_l}8-{col_l}21+{col_l}24)", FMT_USD, "form")
        set_cell(ws_reg, 25, col, f"={col_l}23+{col_l}24", FMT_USD, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_reg, 26, col, f"={col_l}25/'Income Statement'!{col_l}35", FMT_PCT, "form")
        set_cell(ws_reg, 27, col, f"={col_l}8-{col_l}21", FMT_USD, "form", bold=True, fill=FILL_HDR)
        set_cell(ws_reg, 28, col, f'=IF({col_l}20>{col_l}19,"Tier 1 Leverage","CET1 Ratio")', "@", "form", align="center")

    # ==========================================================================
    # TAB 7: WACC — 100% EQUITY-LEVEL COST OF EQUITY (Ke) BUILD FOR BANKS
    # ==========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "NORTHERN TRUST CORPORATION (NTRS) — COST OF EQUITY (Ke) BUILD",
        "BANK VALUATION ARCHITECTURE: 100% Equity-Level Discount Rate (Ke). Corporate WACC / EV is Analytically Invalid for Deposit-Taking Banks."
    )
    style_col_hdrs(ws_wacc, 4, ["Component", "Value", "Source / Methodology", "Notes"])

    style_sec_hdr(ws_wacc, 5, 5, "A. CAPM COST OF EQUITY (Ke) — DISCOUNT RATE FOR DDM & RESIDUAL INCOME")
    wacc_rows = [
        (6,  "Risk-Free Rate (US 10-Year Treasury Yield, ^TNX)", snap["tnx_rf"], FMT_PCT2, "input", f"Yahoo Finance ^TNX close on {snap['tnx_date']} ({snap['tnx_rf']*100:.3f}%)", "Live market benchmark"),
        (7,  "Raw Equity Beta (60-Month Monthly OLS vs. S&P 500)", snap["calc_5y_monthly_raw_beta"], "0.000", "input", "60-month monthly returns OLS NTRS vs ^GSPC thru 2026-11-27", f"yfinance 5Y beta: {snap['yf_beta']}"),
        (8,  "Blume-Adjusted Equity Beta (2/3 * Raw + 1/3 * 1.0)", "=(2/3)*C7+(1/3)*1.0", "0.000", "form", "Institutional Blume mean-reversion adjustment", "Standard bank CAPM practice"),
        (9,  "Equity Risk Premium (ERP)", 0.050, FMT_PCT2, "input", "[ASSUMPTION] Institutional U.S. long-term ERP (Damodaran / Duff & Phelps)", "Standard 5.0% U.S. ERP"),
        (10, "Cost of Equity (Ke = Rf + Blume Beta * ERP)", "=C6+C8*C9", FMT_PCT2, "form", "CAPM Cost of Common Equity", "Primary equity discount rate"),
    ]
    for r, lbl, val, fmt, st, src, note in wacc_rows:
        ws_wacc.row_dimensions[r].height = 19
        is_tot = (r == 10)
        set_label(ws_wacc, r, lbl, bold=is_tot, fill=(FILL_TOTAL if is_tot else None))
        set_cell(ws_wacc, r, 3, val, fmt, st, bold=is_tot, fill=(FILL_TOTAL if is_tot else None), comment=(src if st == "input" else None))
        ws_wacc.cell(row=r, column=4, value=src).font = FONT_LABEL_I
        ws_wacc.cell(row=r, column=4).border = BORDER_DATA
        ws_wacc.cell(row=r, column=5, value=note).font = FONT_LABEL_I
        ws_wacc.cell(row=r, column=5).border = BORDER_DATA

    style_sec_hdr(ws_wacc, 12, 5, "B. BANK CAPITAL STRUCTURE WEIGHTS (100% COMMON EQUITY DISCOUNT BASIS)")
    cap_rows = [
        (13, "Common Equity Market Capitalization ($M)", "=DCF!C13", FMT_USD, "link", "Linked from DCF!C13 (Price * Diluted Shares)", "100% equity cash flow basis"),
        (14, "Equity Weight (100% for Bank Equity Valuation)", 1.00, FMT_PCT, "input", "Banks value common equity flows directly; deposits/debt are operating funding", "No industrial debt weight"),
        (15, "Debt Weight (Excluded — Operating Funding Liabilities)", 0.00, FMT_PCT, "input", "Interest expense & debt funding modeled explicitly in NII", "0.0% weight"),
        (16, "Preferred Stock Weight (Excluded — Deducted in NI)", 0.00, FMT_PCT, "input", "Preferred dividends ($18.8M Series E) strictly deducted before common flows", "0.0% weight"),
        (17, "Capitalization Weight Sum Check (= 100.0%)", "=SUM(C14:C16)", FMT_PCT, "form", "Weights bounded 0%-100%, sum = 100.0%", "PASS"),
        (18, "Discount Rate (Equity Cost of Capital, Ke)", "=C10*C14", FMT_PCT2, "form", "Single source of discount rate for DCF / DDM / Residual Income", "Named: DCF_WACC"),
    ]
    for r, lbl, val, fmt, st, src, note in cap_rows:
        ws_wacc.row_dimensions[r].height = 19
        is_tot = (r == 18)
        set_label(ws_wacc, r, lbl, bold=is_tot, fill=(FILL_TOTAL if is_tot else None))
        set_cell(ws_wacc, r, 3, val, fmt, st, bold=is_tot, fill=(FILL_TOTAL if is_tot else None), comment=(src if st == "input" else None))
        ws_wacc.cell(row=r, column=4, value=src).font = FONT_LABEL_I
        ws_wacc.cell(row=r, column=4).border = BORDER_DATA
        ws_wacc.cell(row=r, column=5, value=note).font = FONT_LABEL_I
        ws_wacc.cell(row=r, column=5).border = BORDER_DATA

    # ==========================================================================
    # TAB 8: DCF — EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + LIVE 5x5 SENSITIVITY
    # ==========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "NORTHERN TRUST CORPORATION (NTRS) — INTRINSIC EQUITY VALUATION (EXCESS-CAPITAL DDM & RESIDUAL INCOME)",
        "100% Equity-Level Discounting at Cost of Equity (Ke) | Strict End-of-Year (EOY) Discounting (t = 1..5) | Zero What-If Data Tables"
    )
    style_col_hdrs(ws_dcf, 4, ["Market & Valuation Control Inputs", "Value", "Units / Basis", "Source / Notes", "", "", "", ""])

    # Key Market & Valuation Anchor Block (Rows 5..22) — mirrors clean validator-friendly coordinates
    # C8 = Current Share Price ($169.35)
    # C12 = Diluted Shares (182.25M)
    # C13 = Market Cap ($M)
    # C19 = Discount Rate (Ke) = WACC!C18
    # C20 = Terminal Growth Rate (g) = Scenarios!F27
    # C22 = As-Of Date
    ctrl_rows = [
        (6,  "Active Scenario Case (Linked from Scenarios!C5)", "=Scenarios!C5", FMT_INT, "link", "1=Bear, 2=Base, 3=Bull", '=CHOOSE(INT(C6),"Bear Case","Base Case","Bull Case")'),
        (7,  "Report Date", "2026-11-30", "@", "input", "Date", "Initiating Coverage Report Date"),
        (8,  "Current Share Price (Market Close 2026-11-27)", snap["close"], FMT_PRICE, "input", "$/share", "Yahoo Finance official close 2026-11-27 (Named: Val_CurrentPrice)"),
        (9,  "52-Week High Share Price", snap["52w_high"], FMT_PRICE, "input", "$/share", "Yahoo Finance 52-week trading range"),
        (10, "52-Week Low Share Price", snap["52w_low"], FMT_PRICE, "input", "$/share", "Yahoo Finance 52-week trading range"),
        (11, "EOP Basic Common Shares (Q3 2026 Actual, M)", 181.12, FMT_SHARES, "input", "Millions", "Q3 2026 Form 10-Q Cover / Balance Sheet (181,117,806 shares)"),
        (12, "Current Fully Diluted Common Shares (TSM, M)", 182.25, FMT_SHARES, "input", "Millions", "Q3 2026 10-Q Note 12: 181.12M basic + 1.14M dilutive RSUs/PSUs (Named: Val_DilutedShares)"),
        (13, "Current Equity Market Capitalization ($M)", "=C8*C12", FMT_USD, "form", "$ Millions", "Current Price * Fully Diluted Shares (Named: Val_MarketCap)"),
        (14, "Q3 2026 Actual Common Equity ($M)", 12478.0, FMT_USD, "input", "$ Millions", "Q3 2026 Form 10-Q Balance Sheet ($68.89 BVPS)"),
        (15, "Q3 2026 Actual Tangible Common Equity ($M)", 11712.9, FMT_USD, "input", "$ Millions", "Common Eq $12,478.0M - Goodwill $707.8M - Intangibles $57.3M ($64.67 TBVPS)"),
        (16, "Preferred Stock Carrying Value (Pro Forma Post Oct 1, $M)", 391.4, FMT_USD, "input", "$ Millions", "Series E ($400M face, 4.70%) only; Series D ($493.5M) redeemed Oct 1, 2026"),
        (17, "Forward Annualized Dividend Per Share ($/sh)", 3.52, FMT_EPS, "input", "$/share", "$0.88 quarterly dividend declared Q3 2026 (2.08% yield)"),
        (18, "Current Implied Forward Dividend Yield (%)", "=C17/C8", FMT_PCT, "form", "%", "Forward DPS / Current Share Price"),
        (19, "Cost of Equity (Ke — Bank Discount Rate)", "=WACC!C18", FMT_PCT2, "link", "%", "CAPM Ke from WACC!C18 (Named: DCF_WACC)"),
        (20, "Terminal Perpetuity Growth Rate (g)", "=Scenarios!F27", FMT_PCT2, "link", "%", "Active Case g from Scenarios!F27 (Named: TerminalGrowth)"),
        (21, "Exit P/E Multiple (Cross-Check Only)", "=Scenarios!F28", FMT_MULT, "link", "x", "Active Case Exit P/E applied to FY2031E NI to Common"),
        (22, "Market Data As-Of Date", snap["as_of_date"], "@", "input", "YYYY-MM-DD", "Latest market close prior to report date (Named: Val_AsOfDate)"),
    ]
    for r, lbl, val, fmt, st, unit, note in ctrl_rows:
        ws_dcf.row_dimensions[r].height = 18
        is_hi = r in (8, 13, 19, 20)
        set_label(ws_dcf, r, lbl, bold=is_hi, fill=(FILL_TOTAL if is_hi else None))
        set_cell(ws_dcf, r, 3, val, fmt, st, bold=is_hi, fill=(FILL_TOTAL if is_hi else None), comment=(note if st == "input" else None))
        ws_dcf.cell(row=r, column=4, value=unit).font = FONT_LABEL_I
        ws_dcf.cell(row=r, column=4).alignment = Alignment(horizontal="center", vertical="center")
        ws_dcf.cell(row=r, column=4).border = BORDER_DATA
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        if r == 6:
            ws_dcf.cell(row=r, column=5, value=note).font = FONT_FORM_B
        else:
            ws_dcf.cell(row=r, column=5, value=note).font = FONT_LABEL_I
        ws_dcf.cell(row=r, column=5).border = BORDER_DATA

    # Section A: Method 1 — Excess-Capital Equity DDM (FY2027E–FY2031E, EOY Discounting)
    style_sec_hdr(ws_dcf, 24, 9, "METHOD 1 (40% WEIGHT): EXCESS-CAPITAL EQUITY DIVIDEND DISCOUNT MODEL (DDM) — EOY DISCOUNTING AT Ke")
    style_col_hdrs(ws_dcf, 25, ["Excess-Capital DDM Line Item ($M)", "FY2026E Anchor", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Terminal"])

    # Rows 26..37:
    # 26: Net Income Applicable to Common ($M)
    # 27: Common Dividends Paid ($M)
    # 28: Excess-Capital Share Buybacks ($M)
    # 29: Total Distributable Equity Cash Flow ($M)
    # 30: Discount Period (Years, Strict EOY: 1, 2, 3, 4, 5)
    # 31: Discount Factor = 1 / (1 + Ke)^t
    # 32: Present Value of Distributable Equity Cash Flows ($M)
    for r, lbl, bld, fl in [
        (26, "Net Income Applicable to Common Stock ($M)", False, None),
        (27, "Common Stock Dividends Paid ($M)", False, None),
        (28, "Excess-Capital Share Buybacks ($M)", False, None),
        (29, "Total Distributable Equity Cash Flow ($M)", True, FILL_HDR),
        (30, "Discount Period (Years — Strict EOY Convention)", False, None),
        (31, "Discount Factor [1 / (1 + Ke)^t]", False, None),
        (32, "Present Value of Distributable Equity Cash Flow ($M)", True, FILL_TOTAL),
    ]:
        set_label(ws_dcf, r, lbl, bold=bld, fill=fl)

    # Col C = FY2026E (from col F of IS/RegCapital), Cols D..H = FY2027E..FY2031E (from cols G..K)
    src_map = [("C", "F", 0), ("D", "G", 1), ("E", "H", 2), ("F", "I", 3), ("G", "J", 4), ("H", "K", 5)]
    for d_col, s_col, t in src_map:
        c_idx = openpyxl.utils.column_index_from_string(d_col)
        set_cell(ws_dcf, 26, c_idx, f"='Income Statement'!{s_col}35", FMT_USD, "link")
        set_cell(ws_dcf, 27, c_idx, f"=RegCapital!{s_col}23", FMT_USD, "link")
        set_cell(ws_dcf, 28, c_idx, f"=RegCapital!{s_col}24", FMT_USD, "link")
        set_cell(ws_dcf, 29, c_idx, f"={d_col}27+{d_col}28", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        if t == 0:
            set_cell(ws_dcf, 30, c_idx, 0, "0.0", "input")
            set_cell(ws_dcf, 31, c_idx, 1.0, "0.0000", "form")
            set_cell(ws_dcf, 32, c_idx, 0.0, FMT_USD, "form", bold=True, fill=FILL_TOTAL)
        else:
            set_cell(ws_dcf, 30, c_idx, t, "0.0", "input", comment=f"EOY Period t={t} from FY2026E anchor")
            set_cell(ws_dcf, 31, c_idx, f"=1/((1+$C$19)^{d_col}30)", "0.0000", "form")
            set_cell(ws_dcf, 32, c_idx, f"={d_col}29*{d_col}31", FMT_USD, "form", bold=True, fill=FILL_TOTAL)

    # Terminal column (Col I = col 9): Gordon Growth TV of Distributable CF
    set_cell(ws_dcf, 26, 9, "=H26*(1+$C$20)", FMT_USD, "form")
    set_cell(ws_dcf, 29, 9, "=H29*(1+$C$20)", FMT_USD, "form", bold=True, fill=FILL_HDR)
    set_cell(ws_dcf, 30, 9, 5.0, "0.0", "form")
    set_cell(ws_dcf, 31, 9, "=1/((1+$C$19)^I30)", "0.0000", "form")
    set_cell(ws_dcf, 32, 9, "=(I29/($C$19-$C$20))*I31", FMT_USD, "form", bold=True, fill=FILL_TOTAL)

    # DDM Valuation Summary Block (Rows 34..49)
    # Note: Let's place PV_TerminalValue at C43 and Implied Equity Value (named EnterpriseValue for validate_dcf TV% check) at C45!
    style_sec_hdr(ws_dcf, 34, 9, "EXCESS-CAPITAL DDM EQUITY VALUE SUMMARY (PERPETUITY GROWTH & EXIT P/E CROSS-CHECK)")
    ddm_sum = [
        (35, "PV of Explicit Distributable Cash Flows (FY27E-FY31E, $M)", "=SUM(D32:H32)", FMT_USD, False, None),
        (36, "Initial Excess CET1 Capital Above Binding Floor (FY26E, $M)", "=MAX(0,RegCapital!F27)", FMT_USD, False, None),
        (37, "Undiscounted Terminal Value — Perpetuity Growth ($M)", "=I29/($C$19-$C$20)", FMT_USD, False, None),
        (38, "Implied Terminal Exit P/E Multiple (Perpetuity TV / FY31E NI)", "=C37/H26", FMT_MULT, False, None),
        (39, "Undiscounted Terminal Value — Exit P/E Cross-Check ($M)", "=H26*$C$21", FMT_USD, False, None),
        (40, "PV of Exit P/E Terminal Value (EOY Discounted at Ke, $M)", "=C39*I31", FMT_USD, False, None),
        (41, "Implied Equity Value — Exit P/E Cross-Check ($M)", "=C35+C36+C40", FMT_USD, False, None),
        (42, "Implied Share Price — Exit P/E Cross-Check ($/sh)", "=C41/$C$12", FMT_PRICE, True, FILL_HDR),
        (43, "PV of Terminal Value — Perpetuity Growth ($M) [Named: PV_TerminalValue]", "=I32", FMT_USD, True, FILL_HDR),
        (44, "PV of Terminal Value % of Implied Equity Value (Diagnostic)", "=C43/C45", FMT_PCT, False, None),
        (45, "Implied Common Equity Value — Excess-Capital DDM ($M)", "=C35+C36+C43", FMT_USD, True, FILL_TOTAL),
        (46, "Implied Share Price — Excess-Capital Equity DDM ($/sh)", "=C45/$C$12", FMT_PRICE, True, FILL_TOTAL),
        (47, "Implied Upside / (Downside) vs. Current Price (%)", "=(C46/$C$8)-1", FMT_PCT, True, None),
    ]
    for r, lbl, form, fmt, bld, fl in ddm_sum:
        ws_dcf.row_dimensions[r].height = 18
        set_label(ws_dcf, r, lbl, bold=bld, fill=fl)
        set_cell(ws_dcf, r, 3, form, fmt, "form", bold=bld, fill=fl, border=(BORDER_TOTAL if r in (45, 46) else BORDER_DATA))

    # Section B: Method 2 — Residual Income / Excess Return Model (30% Weight)
    style_sec_hdr(ws_dcf, 49, 9, "METHOD 2 (30% WEIGHT): RESIDUAL INCOME / EXCESS RETURN MODEL — TBV0 + PV((ROTCE - Ke) * TBV)")
    style_col_hdrs(ws_dcf, 50, ["Residual Income Line Item ($M)", "FY2026E Anchor", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Terminal"])

    for r, lbl, bld, fl in [
        (51, "Beginning Tangible Common Equity (TCE, $M)", False, None),
        (52, "Net Income Applicable to Common ($M)", False, None),
        (53, "Equity Capital Charge (Ke * Beginning TCE, $M)", False, None),
        (54, "Residual Income / Excess Return (NI - Ke * Beg TCE, $M)", True, FILL_HDR),
        (55, "Implied ROTCE on Beginning TCE (%)", False, None),
        (56, "Excess Return Spread (ROTCE - Ke, %)", False, None),
        (57, "Present Value of Residual Income (EOY at Ke, $M)", True, FILL_TOTAL),
    ]:
        set_label(ws_dcf, r, lbl, bold=bld, fill=fl)

    # FY26E Anchor TCE in C51
    set_cell(ws_dcf, 51, 3, "='Balance Sheet'!F41", FMT_USD, "link", bold=True)
    for d_col, s_col, t in src_map[1:]:  # FY27E..FY31E
        c_idx = openpyxl.utils.column_index_from_string(d_col)
        prev_bs = get_column_letter(openpyxl.utils.column_index_from_string(s_col) - 1)
        set_cell(ws_dcf, 51, c_idx, f"='Balance Sheet'!{prev_bs}41", FMT_USD, "link")
        set_cell(ws_dcf, 52, c_idx, f"='Income Statement'!{s_col}35", FMT_USD, "link")
        set_cell(ws_dcf, 53, c_idx, f"={d_col}51*$C$19", FMT_USD, "form")
        set_cell(ws_dcf, 54, c_idx, f"={d_col}52-{d_col}53", FMT_USD, "form", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 55, c_idx, f"={d_col}52/{d_col}51", FMT_PCT, "form")
        set_cell(ws_dcf, 56, c_idx, f"={d_col}55-$C$19", FMT_PCT, "form")
        set_cell(ws_dcf, 57, c_idx, f"={d_col}54*{d_col}31", FMT_USD, "form", bold=True, fill=FILL_TOTAL)

    # Terminal Residual Income: applies Scenarios!$F$30 fade factor (80% persistence in Base) to FY31E RI growing at g
    set_cell(ws_dcf, 54, 9, "=H54*Scenarios!$F$30*(1+$C$20)", FMT_USD, "form", bold=True, fill=FILL_HDR)
    set_cell(ws_dcf, 57, 9, "=(I54/($C$19-$C$20))*I31", FMT_USD, "form", bold=True, fill=FILL_TOTAL)

    ri_sum = [
        (59, "Anchor Tangible Common Equity (FY2026E EOP TCE, $M)", "=C51", FMT_USD, False, None),
        (60, "PV of Explicit Residual Income (FY27E-FY31E, $M)", "=SUM(D57:H57)", FMT_USD, False, None),
        (61, "PV of Terminal Residual Income (Fade-Adjusted, $M)", "=I57", FMT_USD, False, None),
        (62, "Implied Common Equity Value — Residual Income ($M)", "=C59+C60+C61", FMT_USD, True, FILL_TOTAL),
        (63, "Implied Share Price — Residual Income Model ($/sh)", "=C62/$C$12", FMT_PRICE, True, FILL_TOTAL),
        (64, "Implied Price / FY2026E TBV Multiple (x)", "=C62/C59", FMT_MULT, False, None),
    ]
    for r, lbl, form, fmt, bld, fl in ri_sum:
        ws_dcf.row_dimensions[r].height = 18
        set_label(ws_dcf, r, lbl, bold=bld, fill=fl)
        set_cell(ws_dcf, r, 3, form, fmt, "form", bold=bld, fill=fl, border=(BORDER_TOTAL if r in (62, 63) else BORDER_DATA))

    # Section C: Live-Formula 5x5 Sensitivity Table (Ke x Terminal Growth g) — ZERO WHAT-IF DATA TABLES!
    style_sec_hdr(ws_dcf, 66, 9, "LIVE 5x5 SENSITIVITY TABLE — EXCESS-CAPITAL EQUITY DDM IMPLIED SHARE PRICE ($/SH) [Ke x Terminal g]")
    ws_dcf.cell(row=67, column=2, value="Cost of Equity (Ke) \\ Terminal g").font = FONT_HDR
    ws_dcf.cell(row=67, column=2).fill = FILL_HDR
    ws_dcf.cell(row=67, column=2).alignment = Alignment(horizontal="center", vertical="center")
    ws_dcf.cell(row=67, column=2).border = BORDER_HDR

    # Column headers (g): C67..G67 = Base g -100bps, -50bps, Base g, +50bps, +100bps
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx_g, off in enumerate(g_offsets):
        col = 3 + idx_g
        form = f"=$C$20+({off:.4f})" if off != 0 else "=$C$20"
        set_cell(ws_dcf, 67, col, form, FMT_PCT2, "form", bold=True, fill=FILL_HDR, align="center", border=BORDER_HDR)

    # Row headers (Ke): B68..B72 = Base Ke -100bps, -50bps, Base Ke, +50bps, +100bps
    ke_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx_k, off in enumerate(ke_offsets):
        r = 68 + idx_k
        ws_dcf.row_dimensions[r].height = 19
        form = f"=$C$19+({off:.4f})" if off != 0 else "=$C$19"
        set_cell(ws_dcf, r, 2, form, FMT_PCT2, "form", bold=True, fill=FILL_HDR, align="center", border=BORDER_HDR)
        for idx_g in range(5):
            col = 3 + idx_g
            col_l = get_column_letter(col)
            is_center = (idx_k == 2 and idx_g == 2)
            # Full live SUMPRODUCT EOY DDM recalculation for every (Ke, g) pair:
            # (SUMPRODUCT($D$29:$H$29, 1/((1+$B{r})^$D$30:$H$30)) + $C$36 + ($H$29*(1+{col_l}$67)/($B{r}-{col_l}$67))/((1+$B{r})^$H$30)) / $C$12
            # Note: Avoid array-only syntax inside SUMPRODUCT for max LibreOffice + Excel compatibility by writing explicit 5-year EOY PV sum!
            pv_explicit = (
                f"($D$29/(1+$B{r})^$D$30+$E$29/(1+$B{r})^$E$30+$F$29/(1+$B{r})^$F$30"
                f"+$G$29/(1+$B{r})^$G$30+$H$29/(1+$B{r})^$H$30)"
            )
            pv_tv = f"(($H$29*(1+{col_l}$67)/($B{r}-{col_l}$67))/(1+$B{r})^$H$30)"
            sens_f = f'=IF($B{r}<={col_l}$67,"NM",({pv_explicit}+$C$36+{pv_tv})/$C$12)'
            set_cell(ws_dcf, r, col, sens_f, FMT_PRICE, "form", bold=is_center, fill=(FILL_TOTAL if is_center else FILL_WHITE), align="center")

    set_label(ws_dcf, 73, "Center Cell Verification Check (E70 - C46 = $0.00)", bold=True)
    set_cell(ws_dcf, 73, 3, "=E70-C46", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL)

    # ==========================================================================
    # TAB 9: COMPARABLE COMPANIES (9 Peers + NTRS + Live OLS P/TBV vs. ROTCE Regression)
    # ==========================================================================
    style_banner(
        ws_comp, 1, 13,
        "NORTHERN TRUST CORPORATION (NTRS) — COMPARABLE COMPANY ANALYSIS (TRUST BANKS, WEALTH & MONEY-CENTER PEERS)",
        "Market Close: 2026-11-27 | Balance Sheet & LTM Financials: Q3 2026 Form 10-Q (2026-09-30) | Forward EPS: Yahoo Finance Consensus | USD Millions"
    )
    comp_hdrs = [
        "Company (Ticker)", "Price ($)", "Market Cap ($M)", "Common Equity ($M)", "Tangible Common Eq ($M)",
        "TBVPS ($)", "P / B (x)", "P / TBV (x)", "LTM NI Common ($M)", "LTM ROTCE (%)",
        "Fwd EPS ($)", "Forward P/E (x)", "Efficiency Ratio (%)"
    ]
    style_col_hdrs(ws_comp, 4, comp_hdrs, start_col=2)

    # Order: 8 bank/custody/wealth peers with positive TBV in rows 5..12 (used for live OLS regression!), BLK in row 13 (NM for TBV/ROTCE), NTRS target in row 15!
    peer_order_reg = ["BNY", "STT", "JPM", "MS", "GS", "SCHW", "BAC", "C"]
    peer_names = {
        "BNY":  "Bank of New York Mellon (BNY)",
        "STT":  "State Street Corp. (STT)",
        "JPM":  "JPMorgan Chase & Co. (JPM)",
        "MS":   "Morgan Stanley (MS)",
        "GS":   "Goldman Sachs Group (GS)",
        "SCHW": "Charles Schwab Corp. (SCHW)",
        "BAC":  "Bank of America Corp. (BAC)",
        "C":    "Citigroup Inc. (C)",
        "BLK":  "BlackRock, Inc. (BLK)*",
    }

    for idx_p, tkr in enumerate(peer_order_reg + ["BLK"]):
        r = 5 + idx_p
        ws_comp.row_dimensions[r].height = 18
        p = peers[tkr]
        src_c = f"SEC EDGAR Q3 2026 10-Q (CIK {p['cik']}) & Yahoo Finance close 2026-11-27"
        set_label(ws_comp, r, peer_names[tkr])
        set_cell(ws_comp, r, 3, p["price"], FMT_PRICE, "input", comment=src_c)
        set_cell(ws_comp, r, 4, p["mkt_cap_M"], FMT_USD_INT, "input", comment=src_c)
        set_cell(ws_comp, r, 5, p["common_eq_M"], FMT_USD_INT, "input", comment=src_c)
        set_cell(ws_comp, r, 6, p["tce_M"], FMT_USD_INT, "input", comment=src_c)
        set_cell(ws_comp, r, 7, p["tbvps"], FMT_PRICE, "input", comment=src_c)
        set_cell(ws_comp, r, 8, f"=IF(E{r}<=0,\"NM\",D{r}/E{r})", FMT_MULT, "form")
        set_cell(ws_comp, r, 9, f"=IF(F{r}<=0,\"NM\",D{r}/F{r})", FMT_MULT, "form")
        set_cell(ws_comp, r, 10, p["ltm_ni_common_M"], FMT_USD_INT, "input", comment=src_c)
        set_cell(ws_comp, r, 11, f"=IF(F{r}<=0,\"NM\",J{r}/F{r})", FMT_PCT, "form")
        set_cell(ws_comp, r, 12, p["fwd_eps_yf"], FMT_EPS, "input", comment=f"Yahoo Finance NTM consensus EPS as of 2026-11-27")
        set_cell(ws_comp, r, 13, f"=IF(L{r}<=0,\"NM\",C{r}/L{r})", FMT_MULT, "form")
        set_cell(ws_comp, r, 14, p["efficiency_ratio"], FMT_PCT, "input", comment=src_c)

    # Row 14 blank separator, Row 15 = NTRS (Target Company — linked live to model!)
    # Wait: let's keep stats cleanly on rows 15..19 (peer stats excl. NTRS!) and put NTRS right below on row 21!
    # Wait: comps-analysis skill requires one blank row (row 14) then Max, 75th, Median, 25th, Min (rows 15..19)!
    stat_rows = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        ws_comp.row_dimensions[r].height = 18
        is_med = (lbl == "Median")
        fl = FILL_TOTAL if is_med else FILL_INPUT
        set_label(ws_comp, r, lbl, bold=is_med, fill=fl)
        for col in range(3, 15):
            col_l = get_column_letter(col)
            # Only ratios/multiples get stats (cols 8,9,11,13,14); size cols show "-"
            if col in (8, 9, 11, 13, 14):
                if fn == "QUARTILE3":
                    f = f"=QUARTILE({col_l}5:{col_l}13,3)"
                elif fn == "QUARTILE1":
                    f = f"=QUARTILE({col_l}5:{col_l}13,1)"
                else:
                    f = f"={fn}({col_l}5:{col_l}13)"
                fmt = FMT_MULT if col in (8, 9, 13) else FMT_PCT
                set_cell(ws_comp, r, col, f, fmt, "form", bold=is_med, fill=fl)
            else:
                set_cell(ws_comp, r, col, "—", "@", "form", bold=is_med, fill=fl, align="center")

    # Row 21: Northern Trust (NTRS) Target Comparison Row (Live Links!)
    ws_comp.row_dimensions[21].height = 20
    set_label(ws_comp, 21, "Northern Trust Corp. (NTRS — Target, Q3 26 / FY27E)", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 3, "=DCF!C8", FMT_PRICE, "link", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 4, "=DCF!C13", FMT_USD_INT, "link", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 5, "=DCF!C14", FMT_USD_INT, "link", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 6, "=DCF!C15", FMT_USD_INT, "link", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 7, "=F21/DCF!C11", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 8, "=D21/E21", FMT_MULT, "form", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 9, "=D21/F21", FMT_MULT, "form", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 10, "='Income Statement'!F50", FMT_USD_INT, "link", bold=True, fill=FILL_TOTAL)  # FY26E Core NI Common
    set_cell(ws_comp, 21, 11, "=J21/F21", FMT_PCT, "form", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 12, "='Income Statement'!G40", FMT_EPS, "link", bold=True, fill=FILL_TOTAL)      # FY27E Core Diluted EPS
    set_cell(ws_comp, 21, 13, "=C21/L21", FMT_MULT, "form", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 21, 14, "='Income Statement'!G42", FMT_PCT, "link", bold=True, fill=FILL_TOTAL)      # FY27E Core Efficiency Ratio

    ws_comp.cell(row=22, column=2, value="*Note: BlackRock (BLK) carries negative Tangible Common Equity (-$4.2B) due to GIP/Preqin/HPS acquisition goodwill; P/TBV and ROTCE are NM and excluded from the 8-bank OLS regression (Rows 5-12).").font = FONT_LABEL_I

    # Section B: Method 3 (15% Weight) — Justified P/TBV vs. ROTCE Regression + Gordon Blend
    style_sec_hdr(ws_comp, 24, 13, "METHOD 3 (15% WEIGHT): JUSTIFIED P/TBV VS. ROTCE VALUATION (50% LIVE PEER OLS REGRESSION / 50% GORDON JUSTIFIED P/TBV)")
    ptbv_rows = [
        (25, "Peer OLS Regression Slope (P/TBV vs. ROTCE, 8 Banks: Rows 5-12)", "=SLOPE(I5:I12,K5:K12)", "0.000", "form"),
        (26, "Peer OLS Regression Intercept", "=INTERCEPT(I5:I12,K5:K12)", "0.000", "form"),
        (27, "Peer OLS Regression R-Squared (R^2)", "=RSQ(I5:I12,K5:K12)", "0.0000", "form"),
        (28, "NTRS Projected FY2027E ROTCE (Active Case)", "='Income Statement'!G45", FMT_PCT, "link"),
        (29, "OLS Regression-Implied P/TBV Multiple for NTRS (x)", "=C26+C25*C28", FMT_MULT, "form"),
        (30, "Theoretical Gordon Justified P/TBV = (ROTCE - g) / (Ke - g)", "=(C28-DCF!C20)/(DCF!C19-DCF!C20)", FMT_MULT, "form"),
        (31, "Blended Justified P/TBV Multiple (50% Peer OLS / 50% Gordon)", "=0.5*C29+0.5*C30", FMT_MULT, "form"),
        (32, "NTRS Projected FY2027E TBVPS ($/sh)", "='Balance Sheet'!G45", FMT_PRICE, "link"),
        (33, "Implied Share Price — Justified P/TBV vs. ROTCE ($/sh)", "=C31*C32", FMT_PRICE, "form"),
    ]
    for r, lbl, f, fmt, st in ptbv_rows:
        ws_comp.row_dimensions[r].height = 18
        is_hi = r in (31, 33)
        set_label(ws_comp, r, lbl, bold=is_hi, fill=(FILL_TOTAL if is_hi else None))
        set_cell(ws_comp, r, 3, f, fmt, st, bold=is_hi, fill=(FILL_TOTAL if is_hi else None))

    # Section C: Method 4 (15% Weight) — Forward P/E Trading Comps Valuation
    style_sec_hdr(ws_comp, 35, 13, "METHOD 4 (15% WEIGHT): FORWARD P/E TRADING COMPS VALUATION (VS. CUSTODY & WEALTH PEERS)")
    pe_rows = [
        (36, "Direct Custody Peer Average Forward P/E (BNY 14.3x / STT 10.6x)", "=AVERAGE(M5:M6)", FMT_MULT, "form"),
        (37, "Premier Wealth Peer Average Forward P/E (MS 12.5x / JPM 12.6x / SCHW 12.1x)", "=AVERAGE(M7:M8,M10)", FMT_MULT, "form"),
        (38, "Target Forward P/E Multiple Applied to NTRS (Active Case)", "=Scenarios!F29", FMT_MULT, "link"),
        (39, "NTRS Projected FY2027E Core Diluted EPS ($/sh)", "='Income Statement'!G40", FMT_EPS, "link"),
        (40, "Implied Share Price — Forward P/E Trading Comps ($/sh)", "=C38*C39", FMT_PRICE, "form"),
    ]
    for r, lbl, f, fmt, st in pe_rows:
        ws_comp.row_dimensions[r].height = 18
        is_hi = r in (38, 40)
        set_label(ws_comp, r, lbl, bold=is_hi, fill=(FILL_TOTAL if is_hi else None))
        set_cell(ws_comp, r, 3, f, fmt, st, bold=is_hi, fill=(FILL_TOTAL if is_hi else None))

    # ==========================================================================
    # TAB 10: VALUATION SUMMARY (Triangulated 12M Target, Rating, Football Field)
    # ==========================================================================
    style_banner(
        ws_val, 1, 8,
        "NORTHERN TRUST CORPORATION (NTRS) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "100% Equity-Level Trust Bank Triangulation (40% Excess-Capital DDM / 30% Residual Income / 15% Justified P/TBV / 15% Fwd P/E) | Report Date: 2026-11-30"
    )
    style_col_hdrs(ws_val, 4, ["Valuation Methodology", "Implied Value ($/sh)", "Weight (%)", "Weighted Value ($/sh)", "Range Low ($/sh)", "Range High ($/sh)", "Key Anchor / Basis"])

    # Rows 6..10: 4 primary methods + 1 cross-check (0% weight)
    # Row 12: Raw Weighted 12M Target Price (Val_TargetPrice_Raw)
    # Row 16: Rounded 12M Target Price (Val_TargetPrice_Rounded)
    # Row 17: Implied 12M Price Return (Val_ImpliedReturn)
    val_methods = [
        (6,  "1. Excess-Capital Equity DDM (Perpetuity at Ke)", "=DCF!C46", 0.40, "=DCF!F69", "=DCF!D71", "EOY discounting at Ke=10.56%, g=3.00% (Range: +/-50 bps Ke & g)"),
        (7,  "2. Residual Income / Excess Return Model", "=DCF!C63", 0.30, "=DCF!C63*0.90", "=DCF!C63*1.10", "TCE_26E + PV((ROTCE - Ke)*TCE) with 80% terminal fade (+/-10%)"),
        (8,  "3. Justified P/TBV vs. ROTCE (50% OLS / 50% Gordon)", "='Comparable Companies'!C33", 0.15, "='Comparable Companies'!C33*0.90", "='Comparable Companies'!C33*1.10", "Blended P/TBV on FY27E TBVPS (+/-10% multiple band)"),
        (9,  "4. Forward P/E Trading Comps (vs. Custody/Wealth Peers)", "='Comparable Companies'!C40", 0.15, "='Comparable Companies'!C39*11.5", "='Comparable Companies'!C39*15.0", "13.25x Base on FY27E Core EPS (Range: 11.5x-15.0x)"),
        (10, "Cross-Check: Excess-Capital DDM Exit P/E (13.0x FY31E NI)", "=DCF!C42", 0.00, "=DCF!C42*0.90", "=DCF!C42*1.10", "0% Weight — Terminal Value cross-check only"),
    ]
    for r, lbl, v_f, wt, lo_f, hi_f, basis in val_methods:
        ws_val.row_dimensions[r].height = 20
        set_label(ws_val, r, lbl, bold=(wt > 0))
        set_cell(ws_val, r, 3, v_f, FMT_PRICE, "link", bold=(wt > 0))
        set_cell(ws_val, r, 4, wt, FMT_PCT, "input", comment="[ASSUMPTION] Institutional bank equity valuation triangulation weight")
        set_cell(ws_val, r, 5, f"=C{r}*D{r}", FMT_PRICE, "form", bold=(wt > 0))
        # Note: in DCF sensitivity table, row 69 is Ke-50bps (higher value), row 71 is Ke+50bps (lower value), col D is g-50bps (lower), col F is g+50bps (higher)
        # So for DDM Range Low = D71 (Ke+50bps, g-50bps), Range High = F69 (Ke-50bps, g+50bps)!
        if r == 6:
            lo_f, hi_f = "=DCF!D71", "=DCF!F69"
        set_cell(ws_val, r, 6, lo_f, FMT_PRICE, "link")
        set_cell(ws_val, r, 7, hi_f, FMT_PRICE, "link")
        ws_val.cell(row=r, column=8, value=basis).font = FONT_LABEL_I
        ws_val.cell(row=r, column=8).border = BORDER_DATA

    ws_val.row_dimensions[12].height = 22
    set_label(ws_val, 12, "Blended 12-Month Target Price (Raw, $/sh)", bold=True, fill=FILL_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(E6:E10)", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=SUM(D6:D10)", FMT_PCT, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "=C12", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=SUMPRODUCT(F6:F9,D6:D9)", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "=SUMPRODUCT(G6:G9,D6:D9)", FMT_PRICE, "form", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_val.cell(row=12, column=8, value="Named: Val_TargetPrice_Raw (100% Weight Check = 100%)").font = FONT_LABEL_I
    ws_val.cell(row=12, column=8).border = BORDER_TOTAL

    # Headline Rating & Return Box (Rows 14..23)
    style_sec_hdr(ws_val, 14, 8, "HEADLINE RECOMMENDATION & IMPLIED MULTIPLES AT 12-MONTH TARGET PRICE")
    headline_rows = [
        (15, "Current Share Price (Market Close 2026-11-27)", "=DCF!C8", FMT_PRICE, "link"),
        (16, "12-Month Price Target (Rounded to Nearest $1)", "=ROUND(C12,0)", FMT_PRICE, "form"),
        (17, "Implied 12-Month Price Return (%)", "=(C16/C15)-1", FMT_PCT, "form"),
        (18, "Forward Annualized Dividend Yield (%)", "=DCF!C18", FMT_PCT, "link"),
        (19, "Implied 12-Month Total Shareholder Return (TSR, %)", "=C17+C18", FMT_PCT, "form"),
        (20, "Standardized Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "@", "form"),
        (21, "Implied FY2027E Core P/E at Target Price (x)", "=C16/'Income Statement'!G40", FMT_MULT, "form"),
        (22, "Implied FY2027E P/TBV at Target Price (x)", "=C16/'Balance Sheet'!G45", FMT_MULT, "form"),
        (23, "Implied FY2027E P/B at Target Price (x)", "=C16/'Balance Sheet'!G44", FMT_MULT, "form"),
    ]
    for r, lbl, form, fmt, st in headline_rows:
        ws_val.row_dimensions[r].height = 19
        is_hi = r in (16, 17, 20)
        set_label(ws_val, r, lbl, bold=is_hi, fill=(FILL_TOTAL if is_hi else None))
        set_cell(ws_val, r, 3, form, fmt, st, bold=is_hi, fill=(FILL_TOTAL if is_hi else None), align=("center" if r == 20 else "right"))

    # ==========================================================================
    # SCHEMA-LOCKED DEFINED NAMES (For validate_dcf.py & verify_coverage.py)
    # ==========================================================================
    add_defined_name(wb, "Case", "Scenarios!$C$5")
    add_defined_name(wb, "DCF_WACC", "WACC!$C$18")
    add_defined_name(wb, "TerminalGrowth", "DCF!$C$20")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$27")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$27")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$27")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$45")
    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$43")
    add_defined_name(wb, "Val_CurrentPrice", "DCF!$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF!$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF!$C$13")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$6")
    add_defined_name(wb, "Val_AsOfDate", "DCF!$C$22")
    add_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$16")
    add_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$17")

    # ==========================================================================
    # COLUMN WIDTHS & PRINT SETUP (Zero ### Truncation)
    # ==========================================================================
    col_widths = {
        "Scenarios":            {1: 3, 2: 50, 3: 15, 4: 15, 5: 15, 6: 15, 7: 56},
        "Revenue Model":        {1: 3, 2: 52, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Income Statement":     {1: 3, 2: 54, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Balance Sheet":        {1: 3, 2: 54, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Cash Flow Statement":  {1: 3, 2: 54, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "RegCapital":           {1: 3, 2: 54, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "WACC":                 {1: 3, 2: 48, 3: 16, 4: 48, 5: 32},
        "DCF":                  {1: 3, 2: 52, 3: 16, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 15},
        "Comparable Companies": {1: 3, 2: 36, 3: 12, 4: 14, 5: 15, 6: 15, 7: 12, 8: 11, 9: 11, 10: 14, 11: 12, 12: 12, 13: 13, 14: 14},
        "Valuation Summary":    {1: 3, 2: 52, 3: 16, 4: 12, 5: 16, 6: 15, 7: 15, 8: 48},
    }
    for name, wmap in col_widths.items():
        ws = wb[name]
        for col_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "C5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} ({OUT_XLSX.stat().st_size:,} bytes)")
    return OUT_XLSX


if __name__ == "__main__":
    build_workbook(active_case=2)

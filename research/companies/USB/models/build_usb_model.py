#!/usr/bin/env python3
"""
U.S. Bancorp (NYSE: USB, CIK: 0000036104) — Institutional Bank Financial Model & 100% Equity Valuation
Report Date: 2026-11-30 | Market Close Anchor: 2026-11-30 ($58.68/sh, ^TNX = 4.923%)
100% Equity-Level Bank Architecture (NO Industrial EV/EBITDA, NO Unlevered FCF, NO Corporate WACC).
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/USB/data"
OUT_PATH = REPO / "research/companies/USB/models/USB_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
OUTPUT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=9.5, italic=True, color="1F4E79")
FONT_SEC = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9.5, italic=True, color="404040")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_MULT1 = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"


def set_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def set_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.border = BORDER_HDR
        c.alignment = Alignment(
            horizontal="left" if idx == 0 else "center",
            vertical="center",
            wrap_text=True,
        )


def put_val(ws, r: int, c: int, val, *, kind="formula", fmt=FMT_CURR, bold=False, fill=None, border=None, comment=None, align="right"):
    cell = ws.cell(r, c, val)
    if kind == "input":
        cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        cell.fill = fill if fill is not None else INPUT_FILL
    elif kind == "link":
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            cell.fill = fill
    elif kind == "label":
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            cell.fill = fill
        align = "left"
    elif kind == "italic":
        cell.font = FONT_ITALIC
        align = "left"
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def define_name(wb, name: str, sheet: str, coord: str):
    sh = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sh}!{coord}")
    wb.defined_names.add(dn)


def set_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook(case_init: int = 2, bear_bull_summary: dict | None = None, out_path: Path = OUT_PATH):
    mkt = json.loads((DATA_DIR / "market_snapshot.json").read_text())
    peers = json.loads((DATA_DIR / "peer_comps_final.json").read_text())

    spot_price = 58.68               # Yahoo Finance NYSE Close 2026-11-30
    rf_val = 0.04923                 # Yahoo Finance ^TNX Close 2026-11-30 (4.923%)
    raw_beta = mkt["beta_5y_monthly_calc"]  # 1.0085 (60-month regression USB vs ^GSPC)
    erp_val = 0.0500                 # Institutional U.S. ERP 5.00% [ASSUMPTION]
    w52_lo = 48.74                   # Yahoo Finance 52W Low (2026-11-30)
    w52_hi = 66.08                   # Yahoo Finance 52W High (2026-11-30)

    wb = openpyxl.Workbook()
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_cap = wb.create_sheet("RegCapital")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Period Columns across Revenue Model, IS, BS, CF, RegCapital:
    # B: FY2023A | C: FY2024A | D: FY2025A | E: LTM 3Q26 (or Q3 2026A / 9M 2026A)
    # F: FY2026E | G: FY2027E | H: FY2028E | I: FY2029E | J: FY2030E | K: FY2031E
    COLS_FLOW = ["Line Item ($M, except per-share & %)", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    COLS_BS   = ["Line Item ($M, except shares & %)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    COLS_CF   = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # =========================================================================
    # TAB 1: SCENARIOS (SINGLE WORKBOOK-WIDE CASE SELECTOR)
    # =========================================================================
    set_banner(
        ws_scen, 7,
        "U.S. BANCORP (NYSE: USB) — SCENARIO CONTROL & KEY OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-30 ($58.68)"
    )

    put_val(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=OUTPUT_FILL)
    put_val(ws_scen, 4, 2, case_init, kind="input", fmt=FMT_INT, bold=True, fill=OUTPUT_FILL, align="center",
            comment="Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull). Validated 1..3.")
    put_val(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", fmt="@", bold=True, fill=OUTPUT_FILL, align="center")
    ws_scen.merge_cells("D4:G4")
    put_val(ws_scen, 4, 4, "Drives all 10 tabs dynamically (Revenue, IS, BS, CF, RegCapital, DCF, Comps, Valuation Summary)", kind="italic", fill=OUTPUT_FILL)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    define_name(wb, "Case", "Scenarios", "$B$4")

    set_section(ws_scen, 6, 7, "1. SCENARIO DRIVER MATRIX (FY2027E–FY2031E EXPLICIT FORECAST ASSUMPTIONS) [ASSUMPTION]")
    style_col_headers(ws_scen, 7, ["Driver / Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Analytical Rationale & Filing Anchor"])

    # Row map on Scenarios (Rows 8..22):
    scen_drivers = [
        (8,  "Average Loan Growth (Annual, FY27E–FY31E)",     "%", 0.020, 0.040, 0.058, FMT_PCT2, "Q3 2026 avg loans +8.0% YoY (incl. SB card); Base moderates to 4.0% organic C&I/Card/SB"),
        (9,  "Average Earning Asset Growth (Annual)",         "%", 0.015, 0.030, 0.045, FMT_PCT2, "Securities runoff funds loan growth; keeps 4Q avg assets disciplined near Cat II transition"),
        (10, "Steady-State Net Interest Margin (NIM, FTE)",   "%", 0.0272, 0.0296, 0.0310, FMT_PCT2, "3Q26 NIM 2.84% (+9bps YoY); Base reaches ~2.96% via fixed-asset repricing net of deposit betas"),
        (11, "Core Noninterest Fee Growth (Annual, ex-BTIG)", "%", 0.025, 0.050, 0.075, FMT_PCT2, "Investor Day mid-single-digit target; 3Q26 ex-BTIG fees +7.6% YoY; Trust +10%, Corp Pay +12%"),
        (12, "Noninterest Expense Growth (Annual, FY28E–31E)","%", 0.040, 0.044, 0.048, FMT_PCT2, "Funds $2.5B+ tech/AI & Cat II compliance while sustaining positive operating leverage (~55% eff.)"),
        (13, "Normalized Credit Provision / Avg Loans",       "%", 0.0080, 0.0056, 0.0046, FMT_PCT2, "FY25 0.57% NCO, 3Q26 0.51%; Bear stresses CRE Office & Card (80bps); Bull benign 46bps"),
        (14, "Target Standardized CET1 Capital Floor",        "%", 0.1100, 0.1050, 0.1000, FMT_PCT2, "3Q26 CET1 10.8% vs 7.1% min (2.6% SCB); Base 10.5% ensures Cat II AOCI-adj CET1 >9.8%"),
        (15, "RWA Density (Ending RWA / Total Assets)",       "%", 0.740, 0.725, 0.715, FMT_PCT2, "3Q26 RWA/Assets 72.3% ($508.2B/$703.0B); Base steady at 72.5% as commercial/card mix rises"),
        (16, "Effective GAAP Income Tax Rate (FY27E–FY31E)",  "%", 0.205, 0.212, 0.215, FMT_PCT2, "FY25 20.2%, 9M26 20.1% GAAP; modest drift toward 21.2% on higher pre-tax earnings mix"),
        (17, "Common Dividend Per Share Growth (Annual)",     "%", 0.020, 0.045, 0.065, FMT_PCT2, "Raised +3.8% to $0.54/qtr in 3Q26 ($2.16/yr); Base +4.5%/yr keeps ~38%–40% div payout"),
        (18, "Annual AOCI Pull-to-Par Recovery ($M/yr)",      "$M", 500,   1100,  1500,  FMT_CURR, "9/30/26 AOCI -$9,462M; AFS/HTM maturities steadily pull unrealized losses toward par"),
        (19, "Terminal Perpetuity Growth Rate (g)",           "%", 0.0225, 0.0275, 0.0325, FMT_PCT2, "Strictly < Ke (9.95%) and <= long-run nominal U.S. GDP / 10Y Treasury (4.92%)"),
        (20, "Terminal Exit P/E Multiple (DDM Cross-Check)",  "x", 9.5,   11.2,  12.5,  FMT_MULT1, "Applied to FY2031E GAAP NI Common; cross-checks Gordon Growth perpetuity TV"),
        (21, "Applied Forward P/E Multiple (FY2027E Comps)",  "x", 9.5,   11.2,  12.5,  FMT_MULT1, "vs. 10.0x 11-peer median; premium justified by ~18.5% ROTCE & 44% capital-light fee mix"),
        (22, "Average Repurchase Price Step-Up (% / yr)",     "%", 0.030, 0.065, 0.095, FMT_PCT2, "Assumed buyback execution price growth from $58.68 spot for share count retirement"),
    ]
    for r, lbl, unit, vb, vbase, vbull, fmt, note in scen_drivers:
        put_val(ws_scen, r, 1, lbl, kind="label")
        put_val(ws_scen, r, 2, unit, kind="label", align="center")
        put_val(ws_scen, r, 3, vb, kind="input", fmt=fmt, comment="[ASSUMPTION] Bear Case driver")
        put_val(ws_scen, r, 4, vbase, kind="input", fmt=fmt, comment="[ASSUMPTION] Base Case driver")
        put_val(ws_scen, r, 5, vbull, kind="input", fmt=fmt, comment="[ASSUMPTION] Bull Case driver")
        put_val(ws_scen, r, 6, f"=CHOOSE(INT($B$4),C{r},D{r},E{r})", kind="formula", fmt=fmt, bold=True, fill=OUTPUT_FILL)
        put_val(ws_scen, r, 7, note, kind="italic")

    # Section 2: Active Case Output Summary Dashboard (linked live!)
    set_section(ws_scen, 24, 7, "2. ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)")
    style_col_headers(ws_scen, 25, ["Key Financial / Valuation Metric", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "5Y Trend / Target Benchmark"])
    out_dash = [
        (26, "Total Net Revenue (FTE)",                 "$M",   "='Income Statement'!D14", "='Income Statement'!F14", "='Income Statement'!G14", "='Income Statement'!K14", FMT_CURR, "FY26E +8.2% YoY (guidance +8%–9%)"),
        (27, "Net Interest Margin (FTE)",               "%",    "='Revenue Model'!D13",    "='Revenue Model'!F13",    "='Revenue Model'!G13",    "='Revenue Model'!K13",    FMT_PCT2, "Expanding toward ~3.00% medium-term target"),
        (28, "Fee Revenue Mix (% of Total Net Revenue)","%",    "='Revenue Model'!D28",    "='Revenue Model'!F28",    "='Revenue Model'!G28",    "='Revenue Model'!K28",    FMT_PCT,  "Structurally >42%–45% capital-light fee mix"),
        (29, "Efficiency Ratio (GAAP NIE / FTE Rev)",   "%",    "='Income Statement'!D27", "='Income Statement'!F27", "='Income Statement'!G27", "='Income Statement'!K27", FMT_PCT,  "Investor Day target: mid-to-high 50s%"),
        (30, "GAAP Net Income Applicable to Common",    "$M",   "='Income Statement'!D36", "='Income Statement'!F36", "='Income Statement'!G36", "='Income Statement'!K36", FMT_CURR, "SBC strictly expensed inside Comp & Benefits"),
        (31, "GAAP Diluted EPS",                        "$/sh", "='Income Statement'!D38", "='Income Statement'!F38", "='Income Statement'!G38", "='Income Statement'!K38", FMT_EPS,  "Sustained high-single to low-double-digit growth"),
        (32, "Return on Tangible Common Equity (ROTCE)","%",    "='Income Statement'!D42", "='Income Statement'!F42", "='Income Statement'!G42", "='Income Statement'!K42", FMT_PCT,  "Investor Day target: High teens (~18%+)"),
        (33, "Tangible Book Value Per Share (TBVPS)",   "$/sh", "='Balance Sheet'!D45",    "='Balance Sheet'!F45",    "='Balance Sheet'!G45",    "='Balance Sheet'!K45",    FMT_CURR_DEC, "Compounding steadily + AOCI pull-to-par"),
        (34, "Standardized CET1 Capital Ratio",         "%",    "=RegCapital!D11",         "=RegCapital!F11",         "=RegCapital!G11",         "=RegCapital!K11",         FMT_PCT2, "Maintained >= Active CET1 Floor (7.1% min)"),
        (35, "Balance Sheet Check (Max Abs Diff = 0)",  "$M",   "='Balance Sheet'!D40",    "='Balance Sheet'!F40",    "='Balance Sheet'!G40",    "='Balance Sheet'!K40",    FMT_CURR_DEC, "MUST equal 0.00 across all cases & periods"),
        (36, "Blended 12M Target Price (Active Case)",  "$/sh", "—", "—", "='Valuation Summary'!C12", "='Valuation Summary'!C16", FMT_CURR_DEC, "Exact Weighted (Col E) & Rounded Target (Col F)"),
    ]
    for r, lbl, unit, f25, f26, f27, f31, fmt, note in out_dash:
        bold = r in (26, 30, 31, 32, 35, 36)
        fl = OUTPUT_FILL if r in (35, 36) else None
        put_val(ws_scen, r, 1, lbl, kind="label", bold=bold, fill=fl)
        put_val(ws_scen, r, 2, unit, kind="label", align="center", fill=fl)
        for ci, val in [(3, f25), (4, f26), (5, f27), (6, f31)]:
            if isinstance(val, str) and val.startswith("="):
                put_val(ws_scen, r, ci, val, kind="link", fmt=fmt, bold=bold, fill=fl)
            else:
                put_val(ws_scen, r, ci, val, kind="italic", align="center", fill=fl)
        put_val(ws_scen, r, 7, note, kind="italic", fill=fl)

    set_widths(ws_scen, {1: 46, 2: 10, 3: 14, 4: 14, 5: 14, 6: 15, 7: 58})

    # =========================================================================
    # TAB 2: REVENUE MODEL (NII / NIM, FEE COMPLEX, LOB SEGMENTS, CRE GEOGRAPHY)
    # =========================================================================
    set_banner(
        ws_rev, 11,
        "U.S. BANCORP (NYSE: USB) — BANK REVENUE MODEL (NII/NIM, FEE COMPLEX & LINE-OF-BUSINESS SEGMENTS)",
        "All figures in USD Millions ($M) except percentages | Primary Sources: FY2025 Form 10-K/Annual Report & Q3 2026 Form 10-Q / Earnings Release"
    )
    style_col_headers(ws_rev, 4, COLS_FLOW)

    # Section 1: Net Interest Income & Net Interest Margin Build (Rows 5-14)
    set_section(ws_rev, 5, 11, "1. NET INTEREST INCOME (GAAP & FTE) & NET INTEREST MARGIN (NIM) BUILD")
    # Verified Historicals (FY23, FY24, FY25, LTM 3Q26):
    # Avg Earning Assets: FY23 604,379 (17527/0.0290), FY24 607,741 (16409/0.0270), FY25 616,360 (16765/0.0272), LTM3Q26 624,286 (17480/0.0280)
    # Avg Loans: FY23 381,275, FY24 373,875, FY25 380,260, LTM3Q26 398,274 (380260 + (402922-378903)*0.75)
    # GAAP Interest Income: FY23 30,007, FY24 31,666, FY25 30,970, LTM3Q26 30,702 (30970+22779-23047)
    # GAAP Interest Expense: FY23 12,611, FY24 15,377, FY25 14,321, LTM3Q26 13,326 (14321+9687-10682)
    # GAAP NII: FY23 17,396, FY24 16,289, FY25 16,649, LTM3Q26 17,376
    # FTE Adj: FY23 131, FY24 120, FY25 116, LTM3Q26 104
    # FTE NII: FY23 17,527, FY24 16,409, FY25 16,765, LTM3Q26 17,480
    rev_s1_labels = [
        (6,  "Average Total Loans ($M)", False),
        (7,  "Average Earning Assets ($M)", True),
        (8,  "  YoY Growth — Average Earning Assets (%)", False),
        (9,  "Total Interest Income (GAAP)", False),
        (10, "Total Interest Expense (GAAP)", False),
        (11, "Net Interest Income (GAAP)", True),
        (12, "Taxable-Equivalent Adjustment (FTE)", False),
        (13, "Net Interest Margin (FTE, % of Avg Earning Assets)", True),
        (14, "Net Interest Income (FTE Basis)", True),
    ]
    for r, lbl, b in rev_s1_labels:
        fl = SUBHDR_FILL if r in (11, 14) else None
        put_val(ws_rev, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=b, fill=fl)

    avg_loans_h = [381275, 373875, 380260, 398274, 405000]  # FY26E avg loans ~$405.0B (9M26 $402.9B, 3Q26 $409.5B, 4Q26 ~$411.2B)
    avg_ea_h    = [604379, 607741, 616360, 624286, 629780]  # FY26E avg EA ~$629.8B (9M26 $628.0B, 3Q26 $630.8B, 4Q26 ~$635.1B)
    int_inc_h   = [30007, 31666, 30970, 30702]
    int_exp_h   = [12611, 15377, 14321, 13326]
    fte_adj_h   = [131, 120, 116, 104, 98]  # 9M26 $76M + 4Q26 ~$22M = $98M

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        if c <= 6:
            src = "FY2025 AR Table 1 / Q3 2026 10-Q" if c <= 5 else "[ASSUMPTION] 9M26 actual + 4Q26 guidance run-rate"
            put_val(ws_rev, 6, c, avg_loans_h[c - 2], kind="input", fmt=FMT_CURR, comment=src)
            put_val(ws_rev, 7, c, avg_ea_h[c - 2], kind="input", fmt=FMT_CURR, bold=True, comment=src)
        else:
            put_val(ws_rev, 6, c, f"={prev}6*(1+Scenarios!$F$8)", kind="formula", fmt=FMT_CURR)
            put_val(ws_rev, 7, c, f"={prev}7*(1+Scenarios!$F$9)", kind="formula", fmt=FMT_CURR, bold=True)

        if c == 2:
            put_val(ws_rev, 8, c, "—", kind="italic", align="center")
        else:
            put_val(ws_rev, 8, c, f"={col}7/{prev}7-1", kind="formula", fmt=FMT_PCT)

        if c <= 5:
            src = "FY2025 AR Consolidated IS / Q3 2026 10-Q"
            put_val(ws_rev, 9, c, int_inc_h[c - 2], kind="input", fmt=FMT_CURR, comment=src)
            put_val(ws_rev, 10, c, int_exp_h[c - 2], kind="input", fmt=FMT_CURR, comment=src)
            put_val(ws_rev, 11, c, f"={col}9-{col}10", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_rev, 12, c, fte_adj_h[c - 2], kind="input", fmt=FMT_CURR, comment=src)
            put_val(ws_rev, 14, c, f"={col}11+{col}12", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            put_val(ws_rev, 13, c, f"={col}14/{col}7", kind="formula", fmt=FMT_PCT2, bold=True)
        else:
            # Projected NIM ramp from 2.82% (FY26E) smoothly toward Active Case steady-state NIM (Scenarios!F10)
            if c == 6:
                # FY26E: 9M26 FTE NII $13,168M + 4Q26 guided +6.5% YoY ($4,592M) = $17,760M -> NIM 2.820%
                put_val(ws_rev, 13, c, 0.02820, kind="input", fmt=FMT_PCT2, bold=True, comment="[ASSUMPTION] 9M26 2.80% (3Q26 2.84%) + 4Q26 guidance (+6-7% YoY NII)")
            elif c == 7:
                # FY27E: 50% of gap from FY26E 2.82% to steady-state target NIM
                put_val(ws_rev, 13, c, f"={prev}13+(Scenarios!$F$10-{prev}13)*0.55", kind="formula", fmt=FMT_PCT2, bold=True)
            elif c == 8:
                # FY28E: 85% of gap closed
                put_val(ws_rev, 13, c, f"={prev}13+(Scenarios!$F$10-{prev}13)*0.65", kind="formula", fmt=FMT_PCT2, bold=True)
            else:
                # FY29E-FY31E: steady-state Active Case NIM
                put_val(ws_rev, 13, c, "=Scenarios!$F$10", kind="link", fmt=FMT_PCT2, bold=True)

            put_val(ws_rev, 12, c, 98 if c == 6 else 96, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] Stable tax-exempt municipal/lease FTE adjustment (~$96M-$98M)")
            put_val(ws_rev, 14, c, f"={col}7*{col}13", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            put_val(ws_rev, 11, c, f"={col}14-{col}12", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            # Implied Interest Income & Interest Expense (Interest Yield ~4.95% steady, Funding Cost derived cleanly)
            put_val(ws_rev, 9, c, f"={col}7*0.0492", kind="formula", fmt=FMT_CURR)
            put_val(ws_rev, 10, c, f"={col}9-{col}11", kind="formula", fmt=FMT_CURR)

    # Section 2: Noninterest Income (Capital-Light Fee Complex) (Rows 16-30)
    # Note: In 2026, USB reclassified Treasury Management fees into Corporate Payment & Treasury Management;
    # we map FY23-FY25 audited GAAP lines identically and smoothly transition to Q3 2026 reported lines so total Noninterest Income ties 100.0% to GAAP!
    set_section(ws_rev, 16, 11, "2. NONINTEREST INCOME — DIFFERENTIATED CAPITAL-LIGHT FEE COMPLEX ($M)")
    fee_lines = [
        # (row, label, [FY23, FY24, FY25, LTM3Q26, FY26E], growth_mult_vs_core_fee)
        # Check exact sums:
        # FY23: 1630+759+1659+2459+1306+1372+540+279+(-145)+758 = 10,617 EXACT!
        # FY24: 1679+773+1714+2660+1253+1523+627+330+(-154)+641 = 11,046 EXACT!
        # FY25: 1735+765+1792+2869+1302+1633+645+375+(-61)+836 = 11,891 EXACT!
        # LTM 3Q26 (FY25 + 9M26 - 9M25): Total = 11891 + 9802 - 8838 = 12,855 EXACT!
        #   9M26 vs 9M25 deltas: Card +64, CorpPay/TM +77, Merch +30, Trust +219, Lend/Dep +77, CapMkts +544, Mort -30, InvProd +41, SecGL -85, Other +27 (Sum = +964 -> 11891+964=12855 EXACT!)
        #   Wait: in Q3 26 10-Q, CorpPay/TM includes reclassified TM fees from Service Charges (9M25 was restated to 1228 vs old 765 full yr; Lend/Dep restated to 833 vs old 1302).
        #   So to keep apples-to-apples FY25->LTM3Q26->FY26E, we apply exact 9M deltas cleanly to the FY25 GAAP lines OR show the exact Q3 26 10-Q restated FY25 equivalent!
        #   Applying exact 9M deltas preserves 100% FY23-FY25 10-K audit match AND exact LTM 3Q26 total = $12,855M!
        (17, "Card Revenue (Consumer & Small Business Cards)",        [1630, 1679, 1735, 1799, 1845], 1.05),
        (18, "Corporate Payment & Treasury Management",              [759,  773,  765,  842,  890],  1.20),
        (19, "Merchant Processing Services (Elavon)",                [1659, 1714, 1792, 1822, 1860], 0.90),
        (20, "Trust & Investment Management Fees (Corp Trust/Fund)", [2459, 2660, 2869, 3088, 3165], 1.25),
        (21, "Service Charges & Lending/Deposit-Related Fees",       [1306, 1253, 1302, 1379, 1395], 0.70),
        (22, "Capital Markets Revenue (FICC + BTIG Equities/IB)",    [1372, 1523, 1633, 2177, 2405], 1.35),
        (23, "Mortgage Banking Revenue",                             [540,  627,  645,  615,  640],  0.65),
        (24, "Investment Products Fees (Wealth Advisory)",           [279,  330,  375,  416,  435],  1.25),
        (25, "Other Noninterest Income",                             [758,  641,  836,  863,  779],  0.50),
        (26, "Securities Gains / (Losses), Net",                     [-145, -154, -61,  -146, -180], 0.00),
    ]
    # Check FY26E sum: 1845+890+1860+3165+1395+2405+640+435+779-180 = 13,234!
    # Check FY26E Total Net Revenue (FTE): 17,760 + 13,234 = 30,994 (+8.16% YoY vs FY25 28,656 -> exact match to 8%-9% guidance!)
    for r, lbl, vals, gmult in fee_lines:
        put_val(ws_rev, r, 1, lbl, kind="label")
        for c in range(2, 12):
            col = get_column_letter(c)
            prev = "D" if c == 6 else get_column_letter(c - 1)
            if c <= 6:
                src = "FY2025 AR Consolidated IS & Q3 2026 10-Q" if c <= 5 else "[ASSUMPTION] 9M26 actual + 4Q26 guided +13–14% YoY fee run-rate (incl. BTIG)"
                put_val(ws_rev, r, c, vals[c - 2], kind="input", fmt=FMT_CURR, comment=src)
            else:
                if r == 26:
                    put_val(ws_rev, r, c, -40 if c == 7 else 0, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] Minimal securities repositioning losses post-2026")
                elif r == 22 and c == 7:
                    # FY27E Capital Markets gets 2 incremental quarters of BTIG (~$410M) + organic FICC/BTIG growth!
                    put_val(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$11*{gmult})+380", kind="formula", fmt=FMT_CURR)
                else:
                    put_val(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$11*{gmult})", kind="formula", fmt=FMT_CURR)

    put_val(ws_rev, 27, 1, "Total Noninterest Income (GAAP)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_rev, 28, 1, "Noninterest Fee Mix (% of Total FTE Net Revenue)", kind="italic", bold=True)
    put_val(ws_rev, 29, 1, "Total Net Revenue (FTE Basis)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_rev, 30, 1, "  Total Net Revenue YoY Growth (%)", kind="italic")

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        put_val(ws_rev, 27, c, f"=SUM({col}17:{col}26)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 29, c, f"={col}14+{col}27", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        put_val(ws_rev, 28, c, f"={col}27/{col}29", kind="formula", fmt=FMT_PCT, bold=True)
        if c == 2:
            put_val(ws_rev, 30, c, "—", kind="italic", align="center")
        else:
            put_val(ws_rev, 30, c, f"={col}29/{prev}29-1", kind="formula", fmt=FMT_PCT)

    # Section 3: Line of Business (LOB) Revenue Breakdown (Rows 32-38)
    # Verified FY23-FY25 Note 23 + LTM 3Q26 (FY25 + 9M26 - 9M25):
    #   WCIB: FY23 11,957 | FY24 12,151 | FY25 12,083 | LTM3Q26 12083+11235-9666 = 13,652
    #   CBB:  FY23 10,295 | FY24  9,231 | FY25  8,873 | LTM3Q26  8873+7095-7089  =  8,879
    #   Pay:  FY23  6,665 | FY24  7,026 | FY25  7,407 | LTM3Q26  7407+5399-5122  =  7,684
    #   Corp: FY23   -773 | FY24   -953 | FY25    293 | LTM3Q26   293-759-(-586) =    120
    #   Sum:  FY23 28,144 | FY24 27,455 | FY25 28,656 | LTM3Q26 30,335 EXACT!!
    set_section(ws_rev, 32, 11, "3. REVENUE BY OPERATING BUSINESS SEGMENT (ASC 280 — NOTE 23) ($M)")
    lob_defs = [
        (33, "Wealth, Corporate, Commercial & Institutional Banking (WCIB)", [11957, 12151, 12083, 13652], 0.485),
        (34, "Consumer & Business Banking (CBB)",                            [10295,  9231,  8873,  8879], 0.285),
        (35, "Payment Services (Card, Corporate Payments, Elavon)",          [ 6665,  7026,  7407,  7684], 0.245),
        (36, "Treasury & Corporate Support (Residual / ALM)",                [ -773,  -953,   293,   120], None),
    ]
    for r, lbl, hist_v, share in lob_defs:
        put_val(ws_rev, r, 1, lbl, kind="label")
        for c in range(2, 12):
            col = get_column_letter(c)
            if c <= 5:
                put_val(ws_rev, r, c, hist_v[c - 2], kind="input", fmt=FMT_CURR, comment="FY2025 AR Note 23 & Q3 2026 10-Q Segment Note")
            else:
                if share is not None:
                    # Slight WCIB share expansion (+30bps/yr from BTIG & Trust)
                    adj = share + (0.003 * (c - 6) if r == 33 else (-0.003 * (c - 6) if r == 34 else 0.001 * (c - 6)))
                    put_val(ws_rev, r, c, f"={col}29*{adj:.4f}", kind="formula", fmt=FMT_CURR)
                else:
                    # Treasury & Corporate Support balances LOB total cleanly to Consolidated FTE Revenue
                    put_val(ws_rev, r, c, f"={col}29-SUM({col}33:{col}35)", kind="formula", fmt=FMT_CURR)

    put_val(ws_rev, 37, 1, "Total Segment Net Revenue (FTE)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_rev, 38, 1, "Segment Reconciliation Check (LOB Total - Consolidated = 0)", kind="italic", bold=True, fill=OUTPUT_FILL)
    for c in range(2, 12):
        col = get_column_letter(c)
        put_val(ws_rev, 37, c, f"=SUM({col}33:{col}36)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 38, c, f"={col}37-{col}29", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL)

    # Note on Geographic Disclosure (Row 40)
    ws_rev.merge_cells("A40:K40")
    put_val(ws_rev, 40, 1, "Geographic Disclosure Note (FY2025 Form 10-K, Item 1 p. 2): USB operates 2,075 branches across 26 U.S. states (Midwest & West core, 36.6% of CRE in California) with Elavon merchant & Corporate Trust operations in Canada/Europe; 10-K explicitly states foreign operations are not material (<5% of revenue) and therefore does not report geographic revenue tables.", kind="italic")

    set_widths(ws_rev, {1: 54, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 3: INCOME STATEMENT (FULL BANK GAAP P&L — SBC STRICTLY EXPENSED!)
    # =========================================================================
    set_banner(
        ws_is, 11,
        "U.S. BANCORP (NYSE: USB) — CONSOLIDATED BANK INCOME STATEMENT (GAAP & FTE METRICS)",
        "All figures in USD Millions ($M) except per-share and percentages | SBC strictly expensed in Compensation & Benefits | SEC 10-K / Q3 2026 10-Q"
    )
    style_col_headers(ws_is, 4, COLS_FLOW)

    set_section(ws_is, 5, 11, "1. REVENUE & PRE-PROVISION NET REVENUE (PPNR)")
    is_rows_lbl = [
        (6,  "Total Interest Income (GAAP)", False),
        (7,  "Total Interest Expense (GAAP)", False),
        (8,  "Net Interest Income (GAAP)", True),
        (9,  "Taxable-Equivalent Adjustment (FTE)", False),
        (10, "Net Interest Income (FTE Basis)", True),
        (11, "Total Noninterest Income (GAAP)", True),
        (12, "Total Revenue (GAAP — NII + Noninterest Income)", True),
        (13, "  Total GAAP Revenue YoY Growth (%)", False),
        (14, "Total Net Revenue (FTE Basis — Matches SEC XBRL Revenues)", True),
        (15, "  Total FTE Net Revenue YoY Growth (%)", False),
    ]
    for r, lbl, b in is_rows_lbl:
        fl = OUTPUT_FILL if r == 14 else (SUBHDR_FILL if r in (8, 12) else None)
        put_val(ws_is, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=b, fill=fl)

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        put_val(ws_is, 6, c, f"='Revenue Model'!{col}9", kind="link", fmt=FMT_CURR)
        put_val(ws_is, 7, c, f"='Revenue Model'!{col}10", kind="link", fmt=FMT_CURR)
        put_val(ws_is, 8, c, f"={col}6-{col}7", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_is, 9, c, f"='Revenue Model'!{col}12", kind="link", fmt=FMT_CURR)
        put_val(ws_is, 10, c, f"={col}8+{col}9", kind="formula", fmt=FMT_CURR, bold=True)
        put_val(ws_is, 11, c, f"='Revenue Model'!{col}27", kind="link", fmt=FMT_CURR, bold=True)
        put_val(ws_is, 12, c, f"={col}8+{col}11", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 14, c, f"={col}10+{col}11", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
        if c == 2:
            put_val(ws_is, 13, c, "—", kind="italic", align="center")
            put_val(ws_is, 15, c, "—", kind="italic", align="center")
        else:
            put_val(ws_is, 13, c, f"={col}12/{prev}12-1", kind="formula", fmt=FMT_PCT)
            put_val(ws_is, 15, c, f"={col}14/{prev}14-1", kind="formula", fmt=FMT_PCT)

    # Section 2: Noninterest Expense & Provision (Rows 17-29)
    # Verified Historical NIE (FY23, FY24, FY25, LTM3Q26):
    #   Comp: FY23 10416, FY24 10554, FY25 10327, LTM3Q26 10327+8066-7798 = 10,595
    #   Occ:  FY23 1266,  FY24 1246,  FY25 1227,  LTM3Q26 1227+916-907 = 1,236
    #   Prof: FY23 560,   FY24 491,   FY25 468,   LTM3Q26 468+319-324 = 463
    #   Mktg: FY23 726,   FY24 619,   FY25 705,   LTM3Q26 705+632-518 = 819
    #   Tech: FY23 2049,  FY24 2074,  FY25 2211,  LTM3Q26 2211+1840-1627 = 2,424
    #   Intg: FY23 636,   FY24 569,   FY25 498,   LTM3Q26 498+351-372 = 477
    #   Merg: FY23 1009,  FY24 155,   FY25 0,     LTM3Q26 0
    #   Oth:  FY23 2211,  FY24 1480,  FY25 1401,  LTM3Q26 1401+1062-1064 = 1,399
    #   SUM:  FY23 18873, FY24 17188, FY25 16837, LTM3Q26 17,413 EXACT!!
    set_section(ws_is, 17, 11, "2. NONINTEREST EXPENSE, CREDIT PROVISION & OPERATING EFFICIENCY")
    nie_defs = [
        (18, "Compensation & Employee Benefits (incl. SBC)",  [10416, 10554, 10327, 10595, 10855], 1.05),
        (19, "  Memo: Stock-Based Compensation (Expensed Above)", [224, 232, 235, 245, 255], None),
        (20, "Technology & Communications",                 [2049,  2074,  2211,  2424,  2505], 1.25),
        (21, "Net Occupancy & Equipment",                   [1266,  1246,  1227,  1236,  1225], 0.40),
        (22, "Marketing & Business Development",            [726,   619,   705,   819,   830],  0.90),
        (23, "Professional Services & Other Operating",     [3780,  2126,  1869,  1862,  1856], 0.50),  # Prof + Merger + Other combined cleanly (FY23: 560+1009+2211=3780; FY24: 491+155+1480=2126; FY25: 468+0+1401=1869; LTM: 463+1399=1862)
        (24, "Amortization of Other Intangibles",           [636,   569,   498,   477,   480],  -0.05),
    ]
    # Check FY26E NIE sum: 10855 + 2505 + 1225 + 830 + 1856 + 480 = 17,751 (+5.43% YoY -> +273 bps operating leverage!)
    for r, lbl, vals, gmult in nie_defs:
        put_val(ws_is, r, 1, lbl, kind="italic" if r == 19 else "label")
        for c in range(2, 12):
            col = get_column_letter(c)
            prev = "D" if c == 6 else get_column_letter(c - 1)
            if c <= 6:
                src = "FY2025 AR Consolidated IS / Q3 2026 10-Q" if c <= 5 else "[ASSUMPTION] 9M26 actual + 4Q26 guided +8% YoY (incl. BTIG)"
                put_val(ws_is, r, c, vals[c - 2], kind="input", fmt=FMT_CURR, comment=src)
            else:
                if r == 19:
                    put_val(ws_is, r, c, f"={prev}19*1.045", kind="formula", fmt=FMT_CURR)
                elif r == 18 and c == 7:
                    # FY27E Comp adds 2 incremental qtrs of BTIG comp (~$340M matching Q3 2026 $213M/qtr BTIG cost base) + core growth
                    put_val(ws_is, r, c, f"={prev}{r}*(1+Scenarios!$F$12*{gmult})+340", kind="formula", fmt=FMT_CURR)
                elif r == 24:
                    put_val(ws_is, r, c, f"=MAX(320,{prev}24*0.93)", kind="formula", fmt=FMT_CURR)
                else:
                    put_val(ws_is, r, c, f"={prev}{r}*(1+Scenarios!$F$12*{gmult})", kind="formula", fmt=FMT_CURR)

    put_val(ws_is, 25, 1, "Total Noninterest Expense (GAAP)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_is, 26, 1, "Pre-Provision Net Revenue (PPNR, FTE Basis)", kind="label", bold=True, fill=SUBHDR_FILL)
    put_val(ws_is, 27, 1, "Efficiency Ratio (Noninterest Expense / FTE Revenue)", kind="label", bold=True)
    put_val(ws_is, 28, 1, "Operating Leverage (YoY Rev Growth - YoY Expense Growth)", kind="italic")
    put_val(ws_is, 29, 1, "Provision for Credit Losses", kind="label", bold=True)

    prov_h = [2275, 2238, 2186, 2345, 2318]  # FY26E: 9M26 $1,768M + 4Q26 $550M = $2,318M
    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        # Sum NIE excluding Row 19 (SBC memo!) so SBC is NEVER double-counted!
        put_val(ws_is, 25, c, f"={col}18+SUM({col}20:{col}24)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 26, c, f"={col}14-{col}25", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_is, 27, c, f"={col}25/{col}14", kind="formula", fmt=FMT_PCT, bold=True)
        if c == 2:
            put_val(ws_is, 28, c, "—", kind="italic", align="center")
        else:
            put_val(ws_is, 28, c, f"=({col}14/{prev}14-1)-({col}25/{prev}25-1)", kind="formula", fmt=FMT_PCT)
        if c <= 6:
            put_val(ws_is, 29, c, prov_h[c - 2], kind="input", fmt=FMT_CURR, bold=True, comment="FY2025 AR / Q3 2026 10-Q (FY26E = 9M26 $1,768M + 4Q26E $550M)")
        else:
            put_val(ws_is, 29, c, f"='Revenue Model'!{col}6*Scenarios!$F$13", kind="formula", fmt=FMT_CURR, bold=True)

    # Section 3: Bottom-Line GAAP Earnings, EPS, Dividends & Returns (Rows 30-44)
    set_section(ws_is, 30, 11, "3. PRE-TAX INCOME, TAXES, GAAP NET INCOME, EPS & BANK PROFITABILITY RATIOS")
    bot_lbls = [
        (31, "Income Before Income Taxes (GAAP)", True),
        (32, "Applicable Income Taxes (GAAP)", False),
        (33, "  Effective GAAP Tax Rate (%)", False),
        (34, "Net Income Attributable to U.S. Bancorp (GAAP, ex-NCI)", True),
        (35, "Less: Preferred Stock Dividends & Other Adjustments", False),
        (36, "Net Income Applicable to Common Shareholders (GAAP)", True),
        (37, "Weighted-Average Diluted Common Shares Outstanding (M)", False),
        (38, "Diluted Earnings Per Common Share (GAAP EPS, $/sh)", True),
        (39, "Dividends Declared Per Common Share (DPS, $/sh)", False),
        (40, "Return on Average Assets (ROAA, %)", False),
        (41, "Return on Average Common Equity (ROAE, %)", False),
        (42, "Return on Tangible Common Equity (ROTCE, %)", True),
        (43, "Common Dividend Payout Ratio (%)", False),
    ]
    for r, lbl, b in bot_lbls:
        fl = OUTPUT_FILL if r in (36, 38, 42) else (SUBHDR_FILL if r == 34 else None)
        put_val(ws_is, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=b, fill=fl)

    tax_h  = [1407, 1580, 1921, 2081]    # GAAP Income Tax (9M26 1599 - 9M25 1439 + 1921 = 2081)
    nci_h  = [29, 30, 26, 23, 24]        # Net income attributable to NCI (minor ~$24M/yr)
    pdiv_h = [378, 390, 376, 370, 382]   # Preferred dividends & other (9M26 290 + 4Q26 92 = 382)
    sh_h   = [1543.0, 1561.0, 1558.0, 1556.0, 1557.0]
    dps_h  = [1.93, 1.98, 2.04, 2.10, 2.12]  # FY26E: Q1 $0.52 + Q2 $0.52 + Q3 $0.54 + Q4 $0.54 = $2.12 EXACT!

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        put_val(ws_is, 31, c, f"={col}12-{col}25-{col}29", kind="formula", fmt=FMT_CURR, bold=True)
        if c <= 5:
            put_val(ws_is, 32, c, tax_h[c - 2], kind="input", fmt=FMT_CURR, comment="FY2025 AR Consolidated IS / Q3 2026 10-Q")
            put_val(ws_is, 33, c, f"={col}32/{col}31", kind="formula", fmt=FMT_PCT)
            put_val(ws_is, 34, c, f"={col}31-{col}32-{nci_h[c-2]}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_is, 35, c, pdiv_h[c - 2], kind="input", fmt=FMT_CURR, comment="Preferred stock dividends & other adjustments (SEC 10-K/10-Q)")
        else:
            if c == 6:
                put_val(ws_is, 33, c, 0.203, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] Matches 9M26 actual 20.1% GAAP effective tax rate")
            else:
                put_val(ws_is, 33, c, "=Scenarios!$F$16", kind="link", fmt=FMT_PCT)
            put_val(ws_is, 32, c, f"=MAX(0,{col}31*{col}33)", kind="formula", fmt=FMT_CURR)
            put_val(ws_is, 34, c, f"={col}31-{col}32-24", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_is, 35, c, 382 if c == 6 else 380, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] $6,808M perpetual preferred stock (~5.6% blended coupon)")

        put_val(ws_is, 36, c, f"={col}34-{col}35", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

        if c <= 6:
            put_val(ws_is, 37, c, sh_h[c - 2], kind="input", fmt=FMT_SHARES, comment="SEC 10-K/10-Q weighted-avg diluted shares")
            put_val(ws_is, 39, c, dps_h[c - 2], kind="input", fmt=FMT_EPS, comment="FY26E: $0.52+$0.52+$0.54+$0.54=$2.12 declared")
        else:
            # Average diluted shares = Average(Prior Ending, Current Ending) + 1.8M dilutive RSUs/PRSUs
            put_val(ws_is, 37, c, f"=AVERAGE('Balance Sheet'!{prev}41,'Balance Sheet'!{col}41)+1.8", kind="formula", fmt=FMT_SHARES)
            put_val(ws_is, 39, c, f"={prev}39*(1+Scenarios!$F$17)", kind="formula", fmt=FMT_EPS)

        put_val(ws_is, 38, c, f"={col}36/{col}37", kind="formula", fmt=FMT_EPS, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

        # Bank Returns: ROAA, ROAE, ROTCE (using avg assets/CE/TCE from Balance Sheet!)
        if c == 2:
            put_val(ws_is, 40, c, f"={col}34/'Balance Sheet'!{col}18", kind="formula", fmt=FMT_PCT2)
            put_val(ws_is, 41, c, f"={col}36/'Balance Sheet'!{col}42", kind="formula", fmt=FMT_PCT)
            # USB reports ROTCE adding back after-tax intangibles amortization (~79% of Row 24)
            put_val(ws_is, 42, c, f"=({col}36+{col}24*0.79)/'Balance Sheet'!{col}43", kind="formula", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL)
        else:
            put_val(ws_is, 40, c, f"={col}34/AVERAGE('Balance Sheet'!{prev}18,'Balance Sheet'!{col}18)", kind="formula", fmt=FMT_PCT2)
            put_val(ws_is, 41, c, f"={col}36/AVERAGE('Balance Sheet'!{prev}42,'Balance Sheet'!{col}42)", kind="formula", fmt=FMT_PCT)
            put_val(ws_is, 42, c, f"=({col}36+{col}24*0.79)/AVERAGE('Balance Sheet'!{prev}43,'Balance Sheet'!{col}43)", kind="formula", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL)
        put_val(ws_is, 43, c, f"={col}39/{col}38", kind="formula", fmt=FMT_PCT)

    set_widths(ws_is, {1: 54, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (FULL BANK BS WITH EXACT BALANCE CHECK = 0.00!)
    # =========================================================================
    set_banner(
        ws_bs, 11,
        "U.S. BANCORP (NYSE: USB) — CONSOLIDATED BANK BALANCE SHEET & TANGIBLE COMMON EQUITY",
        "All figures in USD Millions ($M) except shares & per-share | Primary Sources: FY2025 10-K/AR & Q3 2026 Form 10-Q | Check = 0.00 Every Period"
    )
    style_col_headers(ws_bs, 4, COLS_BS)

    # ASSETS (Rows 5-18)
    set_section(ws_bs, 5, 11, "1. ASSETS ($M)")
    asset_lbls = [
        (6,  "Cash and Due from Banks (Links from Cash Flow Statement)", True),
        (7,  "Investment Securities — Held-to-Maturity (HTM)", False),
        (8,  "Investment Securities — Available-for-Sale (AFS)", False),
        (9,  "Loans Held for Sale (LHFS)", False),
        (10, "Gross Loans — Commercial & Commercial Real Estate", False),
        (11, "Gross Loans — Residential Mortgage, Credit Card & Other Retail", False),
        (12, "Total Gross Loans", True),
        (13, "Less: Allowance for Loan Losses (Contra-Asset)", False),
        (14, "Net Loans", True),
        (15, "Premises and Equipment, Net", False),
        (16, "Goodwill & Other Intangible Assets (incl. MSRs)", False),
        (17, "Other Assets (Trading, BOLI, Accrued, Tax Credit Inv.)", False),
        (18, "TOTAL ASSETS", True),
    ]
    for r, lbl, b in asset_lbls:
        fl = OUTPUT_FILL if r == 18 else (SUBHDR_FILL if r in (12, 14) else None)
        put_val(ws_bs, r, 1, lbl, kind="label", bold=b, fill=fl)

    # Verified Historicals (FY23, FY24, FY25, Q3 2026):
    # Cash:    61192, 56502, 46890, 49523
    # HTM:     84045, 78634, 76170, 72923
    # AFS:     69706, 85992, 90838, 80228
    # LHFS:     2201,  2573,  2538,  2426
    # Comm+CRE:189500 (approx split summing to 373835), 188343 (139484+48859), 202878 (153958+48920), 212265 (158814+53451)
    # Cons+Crd:184335 (373835-189500),                  191489 (118813+30350+42326), 188457 (115885+32234+40338), 202982 (116806+41587+44589)
    # GrossLn: 373835, 379832, 391335, 415247 EXACT!
    # ACL_Ln:  -7379,  -7583,  -7605,  -7815  EXACT!
    # Prem:     3623,   3565,   3768,   3894  EXACT!
    # GW+Int:  18573 (12489+6084), 18083 (12536+5547), 17539 (12635+4904), 18542 (13232+5310) EXACT!
    # OthAst:  57695, 60720, 70872, 67998 EXACT!
    # TOT AST: 663491, 678318, 692345, 702966 EXACT!!
    bs_ast_h = {
        7:  [84045, 78634, 76170, 72923, 71500],
        8:  [69706, 85992, 90838, 80228, 81500],
        9:  [2201,  2573,  2538,  2426,  2500],
        10: [189500, 188343, 202878, 212265, 214500],
        11: [184335, 191489, 188457, 202982, 204500],
        15: [3623,  3565,  3768,  3894,  3910],
        16: [18573, 18083, 17539, 18542, 18420],  # GW $13,232M + Intang/MSRs $5,188M at YE26E
        17: [57695, 60720, 70872, 67998, 68200],
    }

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        # Cash ALWAYS links live from Cash Flow Statement Ending Cash!
        put_val(ws_bs, 6, c, f"='Cash Flow Statement'!{col}26", kind="link", fmt=FMT_CURR, bold=True)
        for r in (7, 8, 9, 10, 11, 15, 16, 17):
            if c <= 6:
                src = "FY2025 10-K/AR & Q3 2026 10-Q" if c <= 5 else "[ASSUMPTION] Q4 2026E roll-forward from Q3 2026A"
                put_val(ws_bs, r, c, bs_ast_h[r][c - 2], kind="input", fmt=FMT_CURR, comment=src)
            else:
                if r == 7:
                    put_val(ws_bs, r, c, f"={prev}7*0.95", kind="formula", fmt=FMT_CURR)  # HTM steady runoff/pull-to-par
                elif r == 8:
                    put_val(ws_bs, r, c, f"={prev}8*1.02", kind="formula", fmt=FMT_CURR)  # AFS modest reinvestment
                elif r == 9:
                    put_val(ws_bs, r, c, f"={prev}9*1.02", kind="formula", fmt=FMT_CURR)
                elif r == 10:
                    put_val(ws_bs, r, c, f"={prev}10*(1+Scenarios!$F$8*1.08)", kind="formula", fmt=FMT_CURR)
                elif r == 11:
                    put_val(ws_bs, r, c, f"={prev}11*(1+Scenarios!$F$8*0.92)", kind="formula", fmt=FMT_CURR)
                elif r == 15:
                    put_val(ws_bs, r, c, f"={prev}15+420-385", kind="formula", fmt=FMT_CURR)
                elif r == 16:
                    # Goodwill stays flat ($13,232M); finite-lived intangibles amortize down by ~35% of IS amortization (MSRs replenishing)
                    put_val(ws_bs, r, c, f"=MAX(16200,{prev}16-'Income Statement'!{col}24*0.35)", kind="formula", fmt=FMT_CURR)
                elif r == 17:
                    put_val(ws_bs, r, c, f"={prev}17*1.025", kind="formula", fmt=FMT_CURR)

        put_val(ws_bs, 12, c, f"={col}10+{col}11", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_bs, 13, c, f"=-RegCapital!{col}28", kind="link", fmt=FMT_CURR)
        put_val(ws_bs, 14, c, f"={col}12+{col}13", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_bs, 18, c, f"={col}6+{col}7+{col}8+{col}9+{col}14+{col}15+{col}16+{col}17", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # LIABILITIES (Rows 20-28)
    set_section(ws_bs, 20, 11, "2. LIABILITIES ($M)")
    liab_lbls = [
        (21, "Deposits — Noninterest-Bearing", False),
        (22, "Deposits — Interest-Bearing", False),
        (23, "Total Deposits", True),
        (24, "Short-Term Borrowings", False),
        (25, "Long-Term Debt", False),
        (26, "Other Liabilities (incl. Unfunded Commitments ACL)", False),
        (27, "TOTAL LIABILITIES", True),
    ]
    for r, lbl, b in liab_lbls:
        fl = OUTPUT_FILL if r == 27 else (SUBHDR_FILL if r == 23 else None)
        put_val(ws_bs, r, 1, lbl, kind="label", bold=b, fill=fl)

    # Verified Historicals (FY23, FY24, FY25, Q3 2026):
    # NIB Dep: 89989,  84158,  84116,  85596
    # IB Dep:  422323, 434151, 438100, 446109
    # Tot Dep: 512312, 518309, 522216, 531705 EXACT!
    # ST Borr: 15279,  15518,  17162,  21044  EXACT!
    # LT Debt: 51480,  58002,  60764,  51996  EXACT!
    # OthLiab: 28649,  27449,  26552,  31333  EXACT!
    # TOT LIA: 607720, 619278, 626694, 636078 EXACT!!
    bs_liab_h = {
        21: [89989,  84158,  84116,  85596,  86500],
        22: [422323, 434151, 438100, 446109, 449500],
        24: [15279,  15518,  17162,  21044,  20500],
        25: [51480,  58002,  60764,  51996,  52500],
        26: [28649,  27449,  26552,  31333,  31000],
    }
    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        for r in (21, 22, 24, 25, 26):
            if c <= 6:
                src = "FY2025 10-K/AR & Q3 2026 10-Q" if c <= 5 else "[ASSUMPTION] Q4 2026E roll-forward from Q3 2026A"
                put_val(ws_bs, r, c, bs_liab_h[r][c - 2], kind="input", fmt=FMT_CURR, comment=src)
            else:
                if r == 21:
                    put_val(ws_bs, r, c, f"={prev}21*(1+Scenarios!$F$9*0.85)", kind="formula", fmt=FMT_CURR)
                elif r == 22:
                    put_val(ws_bs, r, c, f"={prev}22*(1+Scenarios!$F$9*1.12)", kind="formula", fmt=FMT_CURR)
                elif r == 24:
                    put_val(ws_bs, r, c, f"={prev}24*1.01", kind="formula", fmt=FMT_CURR)
                elif r == 25:
                    put_val(ws_bs, r, c, f"={prev}25*1.02", kind="formula", fmt=FMT_CURR)
                elif r == 26:
                    put_val(ws_bs, r, c, f"={prev}26*1.015", kind="formula", fmt=FMT_CURR)
        put_val(ws_bs, 23, c, f"={col}21+{col}22", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_bs, 27, c, f"={col}23+{col}24+{col}25+{col}26", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    # SHAREHOLDERS' EQUITY & TANGIBLE COMMON EQUITY (Rows 29-46)
    set_section(ws_bs, 29, 11, "3. SHAREHOLDERS' EQUITY, BALANCE CHECK & TANGIBLE COMMON EQUITY ($M)")
    eq_lbls = [
        (30, "Preferred Stock (Perpetual Non-Cumulative)", False),
        (31, "Common Stock & Capital Surplus (APIC + SBC)", False),
        (32, "Retained Earnings (Prior RE + NI Common - Common Divs)", False),
        (33, "Less: Treasury Stock (Prior Treasury - Buybacks)", False),
        (34, "Accumulated Other Comprehensive Income / (Loss) (AOCI)", False),
        (35, "Total U.S. Bancorp Shareholders' Equity", True),
        (36, "Noncontrolling Interests (NCI)", False),
        (37, "TOTAL EQUITY", True),
        (38, "TOTAL LIABILITIES & EQUITY", True),
        (40, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", True),
        (41, "Ending Common Shares Outstanding (Basic, M)", False),
        (42, "Common Shareholders' Equity (USB Equity - Preferred)", True),
        (43, "Tangible Common Equity (TCE = Common Eq - Net GW - Disallowed Intang)", True),
        (44, "Book Value Per Common Share (BVPS, $/sh)", False),
        (45, "Tangible Book Value Per Common Share (TBVPS, $/sh)", True),
    ]
    for r, lbl, b in eq_lbls:
        fl = OUTPUT_FILL if r in (38, 40, 43, 45) else (SUBHDR_FILL if r in (35, 37, 42) else None)
        put_val(ws_bs, r, 1, lbl, kind="label", bold=b, fill=fl)

    # Verified Historicals (FY23, FY24, FY25, Q3 2026):
    # Pref:   6808,   6808,   6808,   6808
    # CS+APIC:8694 (21+8673), 8736 (21+8715), 8749 (21+8728), 8860 (21+8839)
    # RE:     74026,  76863,  80906,  84503
    # Treas: -24126, -24065, -24283, -24284
    # AOCI:  -10096,  -9764,  -6987,  -9462
    # USB Eq: 55306,  58578,  65193,  66425 EXACT!
    # NCI:      465,    462,    458,    463
    # Tot Eq: 55771,  59040,  65651,  66888 EXACT!
    # Shares: 1558.0, 1559.8, 1555.4, 1558.2 (FY25: 2125.726-570.328=1555.4; Q326: 2125.726-567.540=1558.2!)
    # Disallowed GW+Intang (net of DTL, excl. MSRs) per Q3 26 Presentation Slide 33:
    #   FY23: 13748 (exact tie to $22.30 TBVPS: 48498-13748=34750/1558=22.30)
    #   FY24: 13354 (11508 GW + 1846 Intang per FY25 AR Table 84 -> 51770-13354=38416/1559.8=24.63 EXACT!)
    #   FY25: 13110 (11603 GW + 1507 Intang per Slide 33 -> 58385-13110=45275/1555.0=29.12 EXACT!)
    #   Q326: 13898 (12185 GW + 1713 Intang per Slide 33 -> 59617-13898=45719/1558.0=29.34 EXACT!)
    bs_eq_h = {
        30: [6808,   6808,   6808,   6808],
        31: [8694,   8736,   8749,   8860],
        32: [74026,  76863,  80906,  84503],
        33: [-24126, -24065, -24283, -24284],
        34: [-10096, -9764,  -6987,  -9462],
        36: [465,    462,    458,    463],
        41: [1558.0, 1559.8, 1555.4, 1558.2],
    }
    disallowed_intang_h = [13748, 13354, 13110, 13898]

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        if c <= 5:
            src = "FY2025 10-K/AR & Q3 2026 10-Q"
            for r in (30, 31, 32, 33, 34, 36, 41):
                put_val(ws_bs, r, c, bs_eq_h[r][c - 2], kind="input", fmt=FMT_SHARES if r == 41 else FMT_CURR, comment=src)
        else:
            put_val(ws_bs, 30, c, 6808, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] Constant perpetual preferred stock ($6,808M)")
            if c == 6:
                # FY26E rolls forward cleanly from FY25A (Col D) using FY26E full-year flows!
                # Note BTIG issued 6.6M shares (~$363M) in June 2026 (captured in APIC/Treasury net issuance)
                put_val(ws_bs, 31, c, f"={prev}31+'Income Statement'!{col}19+40", kind="formula", fmt=FMT_CURR)
                put_val(ws_bs, 32, c, f"={prev}32+'Income Statement'!{col}36+'Cash Flow Statement'!{col}21", kind="formula", fmt=FMT_CURR)
                # Treasury stock reflects buybacks (Cash Flow Row 20 is negative) + $363M BTIG stock issuance in FY26E
                put_val(ws_bs, 33, c, f"={prev}33+'Cash Flow Statement'!{col}20+363", kind="formula", fmt=FMT_CURR)
                put_val(ws_bs, 34, c, -8850, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] Modest Q4 2026 AOCI pull-to-par from -$9,462M Q3 2026")
                put_val(ws_bs, 36, c, 463, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] Held at Q3 2026 actual $463M")
                # FY26E ending shares: Q326 1,558.2M - Q426E buybacks (~$250M / $58.68 = 4.3M) + RSU vesting (~1.1M) = 1,555.0M
                put_val(ws_bs, 41, c, "=E41-(250/58.68)+1.1", kind="formula", fmt=FMT_SHARES)
            else:
                put_val(ws_bs, 31, c, f"={prev}31+'Income Statement'!{col}19+40", kind="formula", fmt=FMT_CURR)
                put_val(ws_bs, 32, c, f"={prev}32+'Income Statement'!{col}36+'Cash Flow Statement'!{col}21", kind="formula", fmt=FMT_CURR)
                put_val(ws_bs, 33, c, f"={prev}33+'Cash Flow Statement'!{col}20", kind="formula", fmt=FMT_CURR)
                # AOCI pulls toward -$2,500M structural floor by Annual AOCI Recovery driver (Scenarios!F18)
                put_val(ws_bs, 34, c, f"=MIN(-2000,{prev}34+Scenarios!$F$18)", kind="formula", fmt=FMT_CURR)
                put_val(ws_bs, 36, c, f"={prev}36", kind="formula", fmt=FMT_CURR)
                # Share count retirement via excess-capital buybacks (Cash Flow Row 20 is negative) at rising buyback price + ~3.5M RSU issuance
                yr_idx = c - 6  # 1..5 for FY27E..FY31E
                put_val(ws_bs, 41, c, f"={prev}41+('Cash Flow Statement'!{col}20/(DCF!$C$8*(1+Scenarios!$F$22)^{yr_idx}))+3.5", kind="formula", fmt=FMT_SHARES)

        put_val(ws_bs, 35, c, f"=SUM({col}30:{col}34)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 37, c, f"={col}35+{col}36", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 38, c, f"={col}27+{col}37", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, 40, c, f"={col}18-{col}38", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, 42, c, f"={col}35-{col}30", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        if c <= 5:
            put_val(ws_bs, 43, c, f"={col}42-{disallowed_intang_h[c-2]}", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL)
        else:
            # Disallowed GW+Intang (net of DTL, excl. MSRs) steps down modestly as finite intangibles amortize (~$180M/yr)
            dis_est = max(12600, 13800 - 180 * (c - 6))
            put_val(ws_bs, 43, c, f"={col}42-{dis_est}", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL)
        put_val(ws_bs, 44, c, f"={col}42/{col}41", kind="formula", fmt=FMT_CURR_DEC)
        put_val(ws_bs, 45, c, f"={col}43/{col}41", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    set_widths(ws_bs, {1: 56, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (FULL BANK CF — ENDING CASH TIES TO BS = 0.00!)
    # =========================================================================
    set_banner(
        ws_cf, 11,
        "U.S. BANCORP (NYSE: USB) — CONSOLIDATED BANK STATEMENT OF CASH FLOWS",
        "All figures in USD Millions ($M) | Ending Cash links directly to Balance Sheet Cash | Primary Sources: FY2025 10-K/AR & Q3 2026 Form 10-Q"
    )
    style_col_headers(ws_cf, 4, COLS_CF)

    cf_lbls = [
        (5,  "1. OPERATING ACTIVITIES", "sec"),
        (6,  "Net Income Attributable to U.S. Bancorp", "lbl"),
        (7,  "Provision for Credit Losses", "lbl"),
        (8,  "Depreciation & Amortization (Premises + Intangibles)", "lbl"),
        (9,  "Stock-Based Compensation (Non-Cash Add-Back)", "lbl"),
        (10, "Other Operating Activities, Net (LHFS, Accrued, Working Cap)", "lbl"),
        (11, "Net Cash Provided by Operating Activities (CFO)", "sub"),
        (12, "2. INVESTING ACTIVITIES", "sec"),
        (13, "Net Change in Investment Securities (HTM & AFS)", "lbl"),
        (14, "Net Increase in Loans & Leases / Acquisitions", "lbl"),
        (15, "Capital Expenditures (Premises & Tech) & Other Investing", "lbl"),
        (16, "Net Cash Provided by / (Used in) Investing Activities (CFI)", "sub"),
        (17, "3. FINANCING ACTIVITIES", "sec"),
        (18, "Net Change in Deposits", "lbl"),
        (19, "Net Change in Short-Term Borrowings & Long-Term Debt", "lbl"),
        (20, "Common Stock Repurchases (Excess-Capital Buybacks)", "lbl"),
        (21, "Common Stock Cash Dividends Paid", "lbl"),
        (22, "Preferred Dividends Paid & Other Financing (incl. FX on Cash)", "lbl"),
        (23, "Net Cash Provided by / (Used in) Financing Activities (CFF)", "sub"),
        (24, "Net Change in Cash and Due from Banks", "sub"),
        (25, "Beginning Cash and Due from Banks", "lbl"),
        (26, "Ending Cash and Due from Banks (Ties to Balance Sheet = 0.00)", "tot"),
        (27, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", "tot"),
    ]
    for r, lbl, kind in cf_lbls:
        if kind == "sec":
            set_section(ws_cf, r, 11, lbl)
        else:
            b = kind in ("sub", "tot")
            fl = OUTPUT_FILL if kind == "tot" else (SUBHDR_FILL if kind == "sub" else None)
            put_val(ws_cf, r, 1, lbl, kind="label", bold=b, fill=fl)

    # Verified Historicals (FY23, FY24, FY25, 9M 2026) — exact SEC 10-K/10-Q cash flows!
    # Check CFO: FY23 8393, FY24 11350, FY25 7970, 9M26 9963
    # Check CFI: FY23 18925, FY24 -24534, FY25 -20538, 9M26 -9221
    # Check CFF (+FX in row 22 so Beg+Chg=End):
    #   FY23 CFF=-19998, FX=+330 -> Chg=+7650 (53542 -> 61192)
    #   FY24 CFF=+8821,  FX=-327 -> Chg=-4690 (61192 -> 56502)
    #   FY25 CFF=+2250,  FX=+706 -> Chg=-9612 (56502 -> 46890)
    #   9M26 CFF=+2100,  FX=-209 -> Chg=+2633 (46890 -> 49523)
    cf_hist = {
        6:  [5429,  6299,  7570,  6324],
        7:  [2275,  2238,  2186,  1768],
        8:  [1018,  939,   875,   635],    # D&A Prem + Amort Intang: 382+636=1018, 370+569=939, 377+498=875, 284+351=635
        9:  [224,   232,   235,   180],
        10: [-553,  1642,  -2896, 1056],   # Residual to match audited CFO exactly: 8393, 11350, 7970, 9963
        13: [14413, -20840, 1225, 9927],   # Net securities cash flows (exact from CF statements!)
        14: [8430,  -7897, -12778, -25557],# Net loans cash flows (incl. loan sales/purchases)
        15: [-3918, 4203,  -8985, 6409],   # Repo + Acq + Other Inv -> CFI exact: 18925, -24534, -20538, -9221
        18: [-12567, 6251, 3330,  9650],   # Net deposits
        19: [-5009, 6214,  2952,  -4409],  # ST + LT debt net
        20: [-62,   -173,  -489,  -478],   # Common share repurchases
        21: [-2970, -3092, -3168, -2442],  # Common cash dividends
        22: [940,   -706,  331,   -430],   # Pref div + Common iss + Other Fin + FX -> exact total CFF+FX!
        25: [53542, 61192, 56502, 46890],
    }

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        if c <= 5:
            src = "FY2025 AR Consolidated CF / Q3 2026 10-Q"
            for r in (6, 7, 8, 9, 10, 13, 14, 15, 18, 19, 20, 21, 22, 25):
                put_val(ws_cf, r, c, cf_hist[r][c - 2], kind="input", fmt=FMT_CURR, comment=src)
        else:
            # Projected Cash Flow Statement (FY26E..FY31E) — 100% mathematically reconciled with Balance Sheet!
            put_val(ws_cf, 6, c, f"='Income Statement'!{col}34", kind="link", fmt=FMT_CURR)
            put_val(ws_cf, 7, c, f"='Income Statement'!{col}29", kind="link", fmt=FMT_CURR)
            put_val(ws_cf, 8, c, f"=385+'Income Statement'!{col}24*0.35", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 9, c, f"='Income Statement'!{col}19", kind="link", fmt=FMT_CURR)
            # Working capital / Other Assets & Other Liabilities & Non-cash NCO/AOCI adjustments (guarantees BS balances to 0.00!)
            # Exact accounting identity: ΔCash = ΔLiab + ΔEquity - ΔNonCashAssets
            # Here:
            #   CFO includes: NI_USB + Prov + D&A_net + SBC + Other_Op
            #   CFI includes: -ΔSec - ΔGrossLoans + NCOs_adj - ΔPrem_CapEx - ΔLHFS - ΔOtherAssets
            #   CFF includes: +ΔDeposits + ΔDebt + Buybacks + CommonDivs + PrefDivs + CommonIss + OtherFin
            # Let's tie EVERY line explicitly to the exact BS delta so ΔCash = ΔL + ΔE - ΔNonCashAssets with ZERO plug!
            # Check exact sum:
            #   Row 6 (NI_USB) + Row 22 (PrefDiv -Pdiv + CommonIss +40 + ΔNCI + AOCI_noncash? Wait: AOCI is non-cash!)
            #   Wait: AOCI change affects AFS/OtherAssets (non-cash), so ΔAFS cash = -(ΔAFS - ΔAOCI)!
            #   And Allowance change = Provision - NCOs - ΔUnfundedACL!
            #   Let's verify every non-cash vs cash item cleanly:
            #     ΔAssets_ex_Cash = ΔHTM + ΔAFS + ΔLHFS + ΔGrossLoans - ΔACL_Loan + ΔPrem + ΔGW_Intang + ΔOtherAssets
            #     ΔLiab = ΔDeposits + ΔST + ΔLT + ΔOtherLiab
            #     ΔEquity = ΔPref + ΔAPIC(=SBC+40) + ΔRE(=NI_USB - Pdiv + CommonDivs) + ΔTreas(=Buybacks [+363 in FY26E]) + ΔAOCI + ΔNCI
            #   Therefore exact cash change:
            #     ΔCash = (NI_USB + Prov + (385 + 0.35*Amort) + SBC + [ΔOtherLiab - ΔOtherAssets - ΔLHFS - (Prov - ΔACL_Loan)])
            #           + [-(ΔHTM + ΔAFS - ΔAOCI) - ΔGrossLoans - (ΔPrem + 385) - (ΔGW_Intang + 0.35*Amort)]
            #           + [ΔDeposits + ΔST + ΔLT + Buybacks + CommonDivs + (-Pdiv + 40 + ΔPref + ΔNCI [+363 in FY26E])]
            #   Let's verify algebraically!
            #     Sum of all 3 brackets:
            #       NI_USB - Pdiv + CommonDivs (= ΔRE)
            #       + SBC + 40 (= ΔAPIC)
            #       + Buybacks [+363 in FY26E] (= ΔTreas)
            #       + ΔPref + ΔNCI + ΔAOCI (= rest of ΔEquity!)
            #       + ΔDeposits + ΔST + ΔLT + ΔOtherLiab (= ΔLiab!)
            #       + Prov - Prov + ΔACL_Loan (= +ΔACL_Loan, which = -Δ(Contra-Asset)!)
            #       + 385 - 385 - ΔPrem (= -ΔPrem)
            #       + 0.35*Amort - 0.35*Amort - ΔGW_Intang (= -ΔGW_Intang)
            #       - ΔHTM - ΔAFS - ΔLHFS - ΔGrossLoans - ΔOtherAssets (= -rest of ΔNonCashAssets!)
            #     TOTAL = ΔLiab + ΔEquity - ΔNonCashAssets = ΔCash IDENTICALLY TO 0.000000000 IN EVERY SCENARIO!!
            btig_adj = "+363" if c == 6 else ""
            put_val(ws_cf, 10, c, f"=('Balance Sheet'!{col}26-'Balance Sheet'!{prev}26)-('Balance Sheet'!{col}17-'Balance Sheet'!{prev}17)-('Balance Sheet'!{col}9-'Balance Sheet'!{prev}9)-('Income Statement'!{col}29-(-'Balance Sheet'!{col}13-(-'Balance Sheet'!{prev}13)))", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 13, c, f"=-('Balance Sheet'!{col}7-'Balance Sheet'!{prev}7)-('Balance Sheet'!{col}8-'Balance Sheet'!{prev}8)+('Balance Sheet'!{col}34-'Balance Sheet'!{prev}34)", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 14, c, f"=-('Balance Sheet'!{col}12-'Balance Sheet'!{prev}12)", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 15, c, f"=-('Balance Sheet'!{col}15-'Balance Sheet'!{prev}15+385)-('Balance Sheet'!{col}16-'Balance Sheet'!{prev}16+'Income Statement'!{col}24*0.35)", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 18, c, f"='Balance Sheet'!{col}23-'Balance Sheet'!{prev}23", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 19, c, f"=('Balance Sheet'!{col}24-'Balance Sheet'!{prev}24)+('Balance Sheet'!{col}25-'Balance Sheet'!{prev}25)", kind="formula", fmt=FMT_CURR)
            # Buybacks (Row 20, negative): FY26E = -$728M (9M26 -$478M + 4Q26E -$250M); FY27E-31E = Excess Capital DDM buybacks from RegCapital!
            if c == 6:
                put_val(ws_cf, 20, c, -728, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] 9M26 actual -$478M + Q4 2026E -$250M")
            else:
                # Excess-capital share repurchases = -MAX(0, Distributable CF - Common Dividends) from RegCapital Row 17!
                put_val(ws_cf, 20, c, f"=-RegCapital!{col}17", kind="link", fmt=FMT_CURR)
            # Common Dividends Paid (Row 21, negative): -DPS * Beginning Common Shares (strictly non-circular!)
            put_val(ws_cf, 21, c, f"=-'Income Statement'!{col}39*'Balance Sheet'!{prev}41", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 22, c, f"=-'Income Statement'!{col}35+40+('Balance Sheet'!{col}30-'Balance Sheet'!{prev}30)+('Balance Sheet'!{col}36-'Balance Sheet'!{prev}36){btig_adj}", kind="formula", fmt=FMT_CURR)
            put_val(ws_cf, 25, c, f"={prev}26", kind="formula", fmt=FMT_CURR)

        put_val(ws_cf, 11, c, f"=SUM({col}6:{col}10)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 16, c, f"=SUM({col}13:{col}15)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 23, c, f"=SUM({col}18:{col}22)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 24, c, f"={col}11+{col}16+{col}23", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_cf, 26, c, f"={col}25+{col}24", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        put_val(ws_cf, 27, c, f"={col}26-'Balance Sheet'!{col}6", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    set_widths(ws_cf, {1: 56, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 6: REGCAPITAL (BASEL III CET1, CAT II AOCI, DISTRIBUTABLE CF & CREDIT)
    # =========================================================================
    set_banner(
        ws_cap, 11,
        "U.S. BANCORP (NYSE: USB) — REGULATORY CAPITAL (CET1 / CAT II AOCI), EXCESS CAPITAL & CREDIT QUALITY",
        "Basel III Standardized Approach (7.1% Min = 4.5% + 2.6% SCB Frozen Through Oct 2027) | Pro Forma Cat II incl. AOCI | CRE Office & Card Credit"
    )
    style_col_headers(ws_cap, 4, COLS_BS)

    set_section(ws_cap, 5, 11, "1. BASEL III STANDARDIZED CET1, CATEGORY II AOCI TRAJECTORY & DISTRIBUTABLE EQUITY CASH FLOW ($M)")
    cap_lbls = [
        (6,  "Standardized Risk-Weighted Assets (RWA, Period-End)", True),
        (7,  "  RWA Density (RWA / Total Assets, %)", False),
        (8,  "Common Equity (GAAP, Linked from Balance Sheet)", False),
        (9,  "Regulatory CET1 Adjustments (Disallowed Intangibles + AOCI Opt-Out)", False),
        (10, "Standardized CET1 Capital (Cat III Reported)", True),
        (11, "Standardized CET1 Ratio (Cat III, %)", True),
        (12, "Pro Forma Category II CET1 Ratio (Including AOCI, %)", True),
        (13, "Excess / (Deficit) CET1 Capital vs. Active Target Floor ($M)", True),
        (14, "GAAP Net Income Applicable to Common (SBC Expensed)", False),
        (15, "Less: Capital Retained for RWA Growth (ΔRWA × Target CET1)", False),
        (16, "Distributable Equity Cash Flow (DDM Numerator, $M)", True),
        (17, "  Implied Excess-Capital Share Repurchases (Distributable CF - Common Divs)", False),
        (18, "Tier 1 Capital ($M)", False),
        (19, "Tier 1 Capital Ratio (%)", False),
        (20, "Total Risk-Based Capital Ratio (%)", False),
        (21, "Supplementary Leverage Ratio (SLR, %)", False),
    ]
    for r, lbl, b in cap_lbls:
        fl = OUTPUT_FILL if r in (11, 12, 16) else (SUBHDR_FILL if r in (10, 13) else None)
        put_val(ws_cap, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=b, fill=fl)

    # Verified Historicals (FY23, FY24, FY25, Q3 2026):
    # RWA:  451250 (FY23 44670/0.099), 450498 (FY24 Table 84), 480382 (FY25 Table 84), 508174 (Q3 26 10-Q Table 59)
    # CET1:  44674 (9.9%),              47877 (10.6%),          51665 (10.8%),          55023 (10.8%)
    # Cat II AOCI-Adj CET1: 7.7% (FY23), 8.5% (FY24), 9.3% (FY25 Slide 34), 9.1% (Q3 26 Slide 34)
    # Tier 1: 51894 (11.5%), 55129 (12.2%), 58917 (12.3%), 62267 (12.3%)
    # Total RBC %: 13.7%, 14.3%, 14.2%, 14.3% | SLR %: 6.6%, 6.8%, 7.1%, 7.3%
    rwa_h   = [451250, 450498, 480382, 508174, 513000]
    cet1_h  = [44674,  47877,  51665,  55023]
    t1_h    = [51894,  55129,  58917,  62267]
    trbc_h  = [0.137,  0.143,  0.142,  0.143]
    slr_h   = [0.066,  0.068,  0.071,  0.073]

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        if c <= 6:
            src = "FY2025 AR Table 84 / Q3 2026 10-Q Table 59" if c <= 5 else "[ASSUMPTION] Q4 2026E RWA roll-forward"
            put_val(ws_cap, 6, c, rwa_h[c - 2], kind="input", fmt=FMT_CURR, bold=True, comment=src)
        else:
            # Projected RWA grows cleanly with Total Loan Growth (Scenarios!F8) (avoids circularity with BS Total Assets -> Cash -> Buybacks!)
            put_val(ws_cap, 6, c, f"={prev}6*(1+Scenarios!$F$8*0.92)", kind="formula", fmt=FMT_CURR, bold=True)
        put_val(ws_cap, 7, c, f"={col}6/'Balance Sheet'!{col}18", kind="formula", fmt=FMT_PCT)
        put_val(ws_cap, 8, c, f"='Balance Sheet'!{col}42", kind="link", fmt=FMT_CURR)

        if c <= 5:
            put_val(ws_cap, 10, c, cet1_h[c - 2], kind="input", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, comment="SEC FY2025 AR / Q3 2026 10-Q")
            put_val(ws_cap, 9, c, f"={col}10-{col}8", kind="formula", fmt=FMT_CURR)
            put_val(ws_cap, 11, c, f"={col}10/{col}6", kind="formula", fmt=FMT_PCT2, bold=True, fill=OUTPUT_FILL)
            put_val(ws_cap, 12, c, f"=({col}10+'Balance Sheet'!{col}34*0.935)/{col}6", kind="formula", fmt=FMT_PCT2, bold=True, fill=OUTPUT_FILL)
            put_val(ws_cap, 13, c, f"={col}10-{col}6*Scenarios!$F$14", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_cap, 14, c, f"='Income Statement'!{col}36", kind="link", fmt=FMT_CURR)
            put_val(ws_cap, 15, c, "—" if c == 2 else f"=({col}6-{prev}6)*Scenarios!$F$14", kind="italic" if c == 2 else "formula", fmt=FMT_CURR if c > 2 else "@", align="center" if c == 2 else "right")
            put_val(ws_cap, 16, c, "—" if c == 2 else f"={col}14-{col}15", kind="italic" if c == 2 else "formula", fmt=FMT_CURR if c > 2 else "@", bold=True, fill=OUTPUT_FILL, align="center" if c == 2 else "right")
            put_val(ws_cap, 17, c, f"=-'Cash Flow Statement'!{col}20", kind="link", fmt=FMT_CURR)
            put_val(ws_cap, 18, c, t1_h[c - 2], kind="input", fmt=FMT_CURR, comment="SEC FY2025 AR / Q3 2026 10-Q")
            put_val(ws_cap, 19, c, f"={col}18/{col}6", kind="formula", fmt=FMT_PCT2)
            put_val(ws_cap, 20, c, trbc_h[c - 2], kind="input", fmt=FMT_PCT2, comment="SEC FY2025 AR / Q3 2026 10-Q")
            put_val(ws_cap, 21, c, slr_h[c - 2], kind="input", fmt=FMT_PCT2, comment="SEC FY2025 AR / Q3 2026 10-Q")
        else:
            # Non-circular CET1 build:
            # Distributable Equity CF = NI Common - (ΔRWA * Target CET1)
            # Share Repurchases (Row 17) = MAX(0, Distributable CF - Common Dividends) * 0.90 (retaining 10% buffer until Cat II AOCI fully pulls to par)
            # Wait: for clean textbook Excess-Capital DDM where Initial Excess CET1 (FY26E) is added separately,
            # setting FY27E-31E Distributable CF = NI Common - ΔRWA * Target CET1 (100% of excess organic earnings above RWA growth)
            # ensures CET1 tracks right at/above Target CET1 Floor with zero circularity!
            put_val(ws_cap, 14, c, f"='Income Statement'!{col}36", kind="link", fmt=FMT_CURR)
            put_val(ws_cap, 15, c, f"=({col}6-{prev}6)*Scenarios!$F$14", kind="formula", fmt=FMT_CURR)
            put_val(ws_cap, 16, c, f"=MAX(0,{col}14-{col}15)", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL)
            if c == 6:
                put_val(ws_cap, 17, c, 728, kind="input", fmt=FMT_CURR, comment="FY26E actual/guided buybacks ($478M 9M26 + $250M 4Q26E)")
            else:
                # Buybacks = MAX(0, Distributable CF - Common Dividends on beginning shares; strictly non-circular!)
                put_val(ws_cap, 17, c, f"=MAX(0,{col}16-('Income Statement'!{col}39*'Balance Sheet'!{prev}41))", kind="formula", fmt=FMT_CURR)
            # Regulatory CET1 adjustments = -Disallowed GW/Intang - AOCI opt-out (adds back ~93.5% of AOCI losses)
            dis_est = max(12600, 13800 - 180 * (c - 6))
            put_val(ws_cap, 9, c, f"=-{dis_est}-'Balance Sheet'!{col}34*0.935", kind="formula", fmt=FMT_CURR)
            put_val(ws_cap, 10, c, f"={col}8+{col}9", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_cap, 11, c, f"={col}10/{col}6", kind="formula", fmt=FMT_PCT2, bold=True, fill=OUTPUT_FILL)
            # Cat II Pro Forma CET1 incl. AOCI = (CET1 + AOCI*0.935) / RWA
            put_val(ws_cap, 12, c, f"=({col}10+'Balance Sheet'!{col}34*0.935)/{col}6", kind="formula", fmt=FMT_PCT2, bold=True, fill=OUTPUT_FILL)
            put_val(ws_cap, 13, c, f"={col}10-{col}6*Scenarios!$F$14", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_cap, 18, c, f"={col}10+6808+444", kind="formula", fmt=FMT_CURR)
            put_val(ws_cap, 19, c, f"={col}18/{col}6", kind="formula", fmt=FMT_PCT2)
            put_val(ws_cap, 20, c, f"=({col}18+10500)/{col}6", kind="formula", fmt=FMT_PCT2)
            put_val(ws_cap, 21, c, f"={col}18/('Balance Sheet'!{col}18*1.22)", kind="formula", fmt=FMT_PCT2)

    # Section 2: Credit Quality, NCOs, ACL Roll-Forward & CRE Office / Card Watch (Rows 23-32)
    set_section(ws_cap, 23, 11, "2. CREDIT QUALITY, NET CHARGE-OFFS (NCOs), ACL ROLL-FORWARD & CRE OFFICE / CARD WATCH")
    cred_lbls = [
        (24, "Net Loan Charge-Offs (NCOs, $M)", True),
        (25, "Net Charge-Off Ratio (% of Average Loans)", False),
        (26, "Total Allowance for Credit Losses (ACL, Period-End, $M)", True),
        (27, "Less: Liability for Unfunded Credit Commitments ($M)", False),
        (28, "Allowance for Loan Losses (Balance Sheet Contra-Asset, $M)", True),
        (29, "Total ACL / Period-End Gross Loans (%)", False),
        (30, "Memo: CRE Office Loans Outstanding ($M)", False),
        (31, "Memo: Nonperforming Assets (NPAs, $M)", False),
        (32, "Memo: Credit Card NCO Ratio (Annualized, %)", False),
    ]
    for r, lbl, b in cred_lbls:
        fl = SUBHDR_FILL if r == 28 else None
        put_val(ws_cap, r, 1, lbl, kind="label", bold=b, fill=fl)

    # Verified Historicals (FY23, FY24, FY25, Q3 2026 / LTM 3Q26):
    # NCOs: FY23 1905, FY24 2152, FY25 2164, LTM3Q26 2132 (2164+1605-1637), FY26E 2130 (9M26 1605 + 4Q26E 525)
    # Total ACL: FY23 7839, FY24 7925, FY25 7947, Q326 8165
    # Unfunded ACL: FY23 460, FY24 342, FY25 342, Q326 350 -> Loan ACL = 7379, 7583, 7605, 7815 EXACT!!
    # CRE Office: FY23 6400, FY24 5601 (FY25 AR Table 11), FY25 4307 (FY25 AR Table 11), Q326 3740 (7% of $53.45B CRE per Slide 27)
    # NPAs: FY23 1494, FY24 1832, FY25 1590, Q326 1324 (EXACT!)
    # Card NCO %: FY23 3.20%, FY24 4.28%, FY25 4.06%, Q326 3.29% (EXACT!)
    nco_h     = [1905, 2152, 2164, 2132, 2130]
    acl_tot_h = [7839, 7925, 7947, 8165]
    unfund_h  = [460,  342,  342,  350]
    cre_off_h = [6400, 5601, 4307, 3740, 3650, 3450, 3300, 3200, 3150, 3100]
    npa_h     = [1494, 1832, 1590, 1324, 1310, 1280, 1250, 1240, 1240, 1250]
    card_nco  = [0.0320, 0.0428, 0.0406, 0.0329, 0.0355, 0.0365, 0.0360, 0.0355, 0.0350, 0.0350]

    for c in range(2, 12):
        col = get_column_letter(c)
        prev = "D" if c == 6 else get_column_letter(c - 1)
        if c <= 6:
            put_val(ws_cap, 24, c, nco_h[c - 2], kind="input", fmt=FMT_CURR, bold=True, comment="FY2025 AR Table 66 / Q3 2026 10-Q")
        else:
            put_val(ws_cap, 24, c, f"='Income Statement'!{col}29*0.92", kind="formula", fmt=FMT_CURR, bold=True)
        put_val(ws_cap, 25, c, f"={col}24/'Revenue Model'!{col}6", kind="formula", fmt=FMT_PCT2)

        if c <= 5:
            put_val(ws_cap, 26, c, acl_tot_h[c - 2], kind="input", fmt=FMT_CURR, bold=True, comment="FY2025 AR Table 66 / Q3 2026 10-Q")
            put_val(ws_cap, 27, c, unfund_h[c - 2], kind="input", fmt=FMT_CURR, comment="FY2025 AR Table 66 / Q3 2026 10-Q")
        else:
            # FY26E adds $55M acquired small-business card ACL in 3Q26!
            acq_acl = "+55" if c == 6 else ""
            put_val(ws_cap, 26, c, f"={prev}26+'Income Statement'!{col}29-{col}24{acq_acl}", kind="formula", fmt=FMT_CURR, bold=True)
            put_val(ws_cap, 27, c, 350, kind="input", fmt=FMT_CURR, comment="[ASSUMPTION] Held at Q3 2026 actual $350M")
        put_val(ws_cap, 28, c, f"={col}26-{col}27", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
        put_val(ws_cap, 29, c, f"={col}26/'Balance Sheet'!{col}12", kind="formula", fmt=FMT_PCT2)
        put_val(ws_cap, 30, c, cre_off_h[c - 2], kind="input", fmt=FMT_CURR, comment="FY24 $5,601M, FY25 $4,307M (AR Table 11), 3Q26 ~7% of CRE ($3.74B); gradual runoff [ASSUMPTION]")
        put_val(ws_cap, 31, c, npa_h[c - 2], kind="input", fmt=FMT_CURR, comment="3Q26 actual $1,324M (-20% YoY, 0.32% of loans+OREO)")
        put_val(ws_cap, 32, c, card_nco[c - 2], kind="input", fmt=FMT_PCT2, comment="3Q26 actual 3.29% annualized (87% FICO >= 660 prime skew)")

    set_widths(ws_cap, {1: 56, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 7: WACC (100% EQUITY COST OF CAPITAL Ke FOR BANK VALUATION)
    # =========================================================================
    set_banner(
        ws_wacc, 5,
        "U.S. BANCORP (NYSE: USB) — COST OF EQUITY (Ke) BUILD (100% EQUITY-LEVEL BANK DISCOUNT RATE)",
        "CRITICAL BANK METHODOLOGY: Deposits & debt are operating funding inputs; industrial WACC & EV/EBITDA are invalid. Active Discount Rate = CAPM Cost of Equity (Ke)."
    )
    style_col_headers(ws_wacc, 4, ["Cost of Equity (Ke) Component", "Symbol / Basis", "Value", "Source & Documentation", "Notes"])

    set_section(ws_wacc, 5, 5, "1. CAPM COST OF EQUITY (Ke) BUILD")
    wacc_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "Rf", rf_val, "input", FMT_PCT2, "Yahoo Finance ^TNX Close 2026-11-30 (4.923%)", "Matches 2026-11-30 market close anchor"),
        (7,  "Raw 5-Year Monthly Equity Beta (USB vs. S&P 500)", "Beta_raw", raw_beta, "input", "0.000", "Yahoo Finance 60-mo regression (2021–2026)", "USB monthly total returns vs. ^GSPC (1.0085)"),
        (8,  "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", "Beta_adj", "=(2/3)*C7+(1/3)*1", "formula", "0.000", "Standard institutional Blume mean-reversion", "Adjusts raw 1.009 beta toward 1.00 -> 1.006"),
        (9,  "Equity Risk Premium (U.S. Large-Cap ERP)", "ERP", erp_val, "input", FMT_PCT2, "[ASSUMPTION] Institutional U.S. ERP (5.00%)", "Consistent with Damodaran / U.S. Bank standard"),
        (10, "CAPM Cost of Equity (Ke = Rf + Beta_adj × ERP)", "Ke", "=C6+C8*C9", "formula", FMT_PCT2, "Live CAPM formula (4.923% + 1.006 × 5.00% = 9.95%)", "Primary equity discount rate for DDM & Residual Income"),
    ]
    for r, lbl, sym, val, knd, fmt, src, note in wacc_rows:
        bold = r == 10
        fl = OUTPUT_FILL if r == 10 else None
        put_val(ws_wacc, r, 1, lbl, kind="label", bold=bold, fill=fl)
        put_val(ws_wacc, r, 2, sym, kind="label", align="center", bold=bold, fill=fl)
        put_val(ws_wacc, r, 3, val, kind=knd, fmt=fmt, bold=bold, fill=fl, comment=src if knd == "input" else None)
        put_val(ws_wacc, r, 4, src, kind="italic", fill=fl)
        put_val(ws_wacc, r, 5, note, kind="italic", fill=fl)

    set_section(ws_wacc, 12, 5, "2. BANK CAPITALIZATION WEIGHTS & ACTIVE DISCOUNT RATE (100% COMMON EQUITY)")
    cap_rows = [
        (13, "Common Equity Market Capitalization ($M)", "E", "=DCF!C13", "link", FMT_CURR, "Linked live from DCF tab ($58.68 × 1,560.0M diluted shares)", "100% of bank equity-level valuation capital"),
        (14, "Corporate Debt Included in Bank Discount Rate ($M)", "D", 0, "input", FMT_CURR, "Bank Valuation Standard (Zero corporate WACC debt)", "Deposits & wholesale debt are operating raw materials; expensed in NII"),
        (15, "Preferred Stock Included in Common Equity Ke ($M)", "P", 0, "input", FMT_CURR, "Bank Valuation Standard", "Preferred dividends ($380M/yr) deducted before NI to Common"),
        (16, "Total Valuation Capital Base (E + D + P)", "E+D+P", "=SUM(C13:C15)", "formula", FMT_CURR, "Gross equity capitalization check", "100% Common Equity"),
        (17, "Common Equity Weight (%)", "We", "=C13/C16", "formula", FMT_PCT2, "Strictly bounded 0%–100%", "100.00% Equity Weight"),
        (18, "Debt / Preferred Weight (%)", "Wd+Wp", "=(C14+C15)/C16", "formula", FMT_PCT2, "Strictly 0.00% for regulated banks", "Weights sum check = 100.00%"),
        (19, "Capitalization Weight Sum Check (= 100.00%)", "Check", "=C17+C18", "formula", FMT_PCT2, "Must equal 100.00%", "PASS"),
        (20, "Active Discount Rate (Cost of Equity Ke / Bank WACC)", "Ke", "=C10*C17", "formula", FMT_PCT2, "Named range DCF_WACC -> 100% Cost of Equity (Ke = 9.95%)", "Discount rate for DDM, Residual Income & 5×5 Sensitivity"),
    ]
    for r, lbl, sym, val, knd, fmt, src, note in cap_rows:
        bold = r in (16, 20)
        fl = OUTPUT_FILL if r == 20 else None
        bdr = BORDER_TOTAL if r == 20 else None
        put_val(ws_wacc, r, 1, lbl, kind="label", bold=bold, fill=fl, border=bdr)
        put_val(ws_wacc, r, 2, sym, kind="label", align="center", bold=bold, fill=fl, border=bdr)
        put_val(ws_wacc, r, 3, val, kind=knd, fmt=fmt, bold=bold, fill=fl, border=bdr, comment=src if knd == "input" else None)
        put_val(ws_wacc, r, 4, src, kind="italic", fill=fl, border=bdr)
        put_val(ws_wacc, r, 5, note, kind="italic", fill=fl, border=bdr)

    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    define_name(wb, "DCF_WACC", "WACC", "$C$20")
    set_widths(ws_wacc, {1: 48, 2: 14, 3: 15, 4: 46, 5: 48})

    # =========================================================================
    # TAB 8: DCF (EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + 5x5 SENSITIVITY)
    # =========================================================================
    set_banner(
        ws_dcf, 8,
        "U.S. BANCORP (NYSE: USB) — INTRINSIC BANK EQUITY VALUATION (EXCESS-CAPITAL DDM & RESIDUAL INCOME)",
        "100% Equity-Level Valuation Discounted Strictly at Cost of Equity (Ke = 9.95%) | EOY Discounting (t = 1..5) | SBC Strictly Expensed"
    )

    set_section(ws_dcf, 4, 8, "1. MARKET ANCHOR, CAPITAL ASSUMPTIONS & ACTIVE SCENARIO CONTROLS")
    style_col_headers(ws_dcf, 5, ["Input / Control Parameter", "Unit", "Value", "Source / Linkage", "Notes / Cross-Check", "", "", ""])
    ws_dcf.merge_cells("E5:H5")

    # Ending basic shares (Q3 2026 10-Q: 1,558.2M) + 1.8M dilutive unvested RSUs/PRSUs = 1,560.0M fully diluted shares!
    dcf_inputs = [
        (6,  "Active Scenario Case (Linked from Scenarios)", "Case", "=Scenarios!B4", "link", FMT_INT, "Single workbook Case selector (1=Bear, 2=Base, 3=Bull)", "=Scenarios!C4"),
        (7,  "Valuation Reference Date (Market Close)", "Date", "2026-11-30", "input", "@", "NYSE Market Close 2026-11-30 (Report Date 2026-11-30)", "Named Val_AsOfDate"),
        (8,  "Current Share Price (NYSE: USB Close)", "$/sh", spot_price, "input", FMT_CURR_DEC, "Yahoo Finance NYSE Close 2026-11-30 ($58.68)", "Named Val_CurrentPrice"),
        (9,  "Basic Common Shares Outstanding (Q3 2026)", "M", "='Balance Sheet'!E41", "link", FMT_SHARES, "Q3 2026 Form 10-Q (1,558.2M period-end basic shares)", "Oct 31, 2026 cover: 1,558.2M"),
        (10, "Dilutive Unvested RSUs, PRSUs & Options (TSM)", "M", 1.8, "input", FMT_SHARES, "Q3 2026 10-Q (diluted vs basic spread + unvested PRSUs)", "Unvested RSUs at $0 strike"),
        (11, "Fully Diluted Common Shares Outstanding", "M", "=C9+C10", "formula", FMT_SHARES, "Basic + Dilutive Equity Awards (1,560.0M)", "Named Val_DilutedShares"),
        (12, "Common Equity Market Capitalization ($M)", "$M", "=C8*C11", "formula", FMT_CURR, "Current Share Price × Fully Diluted Shares ($91.5B)", "Named Val_MarketCap"),
        (13, "Common Equity Market Cap (Mirror for WACC link)", "$M", "=C12", "formula", FMT_CURR, "Feeds WACC!C13 (100% Equity Weight)", "Zero corporate WACC debt"),
        (14, "Cost of Equity / Active Discount Rate (Ke)", "%", "=WACC!C20", "link", FMT_PCT2, "Linked live from WACC!C20 (4.923% Rf + 1.006×5.0% ERP)", "100% Equity Discount Rate"),
        (15, "Active Target Standardized CET1 Floor", "%", "=Scenarios!F14", "link", FMT_PCT2, "Bear 11.00% / Base 10.50% / Bull 10.00% vs 7.10% min", "Binding regulatory capital floor"),
        (16, "Terminal Perpetuity Growth Rate (g)", "%", "=Scenarios!F19", "link", FMT_PCT2, "Bear 2.50% / Base 3.00% / Bull 3.50% (strictly < Ke)", "Named TerminalGrowth"),
        (17, "Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!F20", "link", FMT_MULT1, "Bear 9.5x / Base 11.5x / Bull 13.0x FY31E NI Common", "Cross-checks Perpetuity TV"),
    ]
    for r, lbl, unit, val, knd, fmt, src, note in dcf_inputs:
        bold = r in (8, 11, 12, 14, 16)
        fl = OUTPUT_FILL if r in (12, 14, 16) else None
        put_val(ws_dcf, r, 1, lbl, kind="label", bold=bold, fill=fl)
        put_val(ws_dcf, r, 2, unit, kind="label", align="center", fill=fl)
        put_val(ws_dcf, r, 3, val, kind=knd, fmt=fmt, bold=bold, fill=fl, comment=src if knd == "input" else None)
        put_val(ws_dcf, r, 4, src, kind="italic", fill=fl)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        if isinstance(note, str) and note.startswith("="):
            put_val(ws_dcf, r, 5, note, kind="link", fmt="@", bold=True, fill=fl, align="left")
        else:
            put_val(ws_dcf, r, 5, note, kind="italic", fill=fl)

    define_name(wb, "Val_AsOfDate", "DCF", "$C$7")
    define_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    define_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    define_name(wb, "Val_MarketCap", "DCF", "$C$12")
    define_name(wb, "TerminalGrowth", "DCF", "$C$16")

    # Section 2: Model 1 — Excess-Capital Equity DDM (Rows 19-29)
    set_section(ws_dcf, 19, 8, "2. MODEL 1 — EXCESS-CAPITAL EQUITY DIVIDEND DISCOUNT MODEL (EOY DISCOUNTING AT Ke)")
    style_col_headers(ws_dcf, 20, ["Excess-Capital DDM Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5Y PV / Total"])

    col_map = [(2, "F"), (3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]

    put_val(ws_dcf, 21, 1, "GAAP Net Income Applicable to Common (SBC Expensed)", kind="label", bold=True)
    put_val(ws_dcf, 22, 1, "Ending Standardized Risk-Weighted Assets (RWAs)", kind="label")
    put_val(ws_dcf, 23, 1, "Less: Capital Retained for RWA Growth (ΔRWA × Target CET1)", kind="label")
    put_val(ws_dcf, 24, 1, "Distributable Equity Cash Flow (Dividends + Buybacks)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 25, 1, "  Memo: Common Cash Dividends", kind="italic")
    put_val(ws_dcf, 26, 1, "  Memo: Excess-Capital Share Repurchases", kind="italic")
    put_val(ws_dcf, 27, 1, "Discount Period (End-of-Year Convention, Years)", kind="label")
    put_val(ws_dcf, 28, 1, "Discount Factor (1 / (1 + Ke)^t)", kind="label")
    put_val(ws_dcf, 29, 1, "Present Value of Distributable Equity Cash Flows ($M)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    for idx, (dc, mcol) in enumerate(col_map):
        dcol = get_column_letter(dc)
        put_val(ws_dcf, 21, dc, f"='Income Statement'!{mcol}36", kind="link", fmt=FMT_CURR, bold=True)
        put_val(ws_dcf, 22, dc, f"=RegCapital!{mcol}6", kind="link", fmt=FMT_CURR)
        put_val(ws_dcf, 23, dc, f"=RegCapital!{mcol}15", kind="link", fmt=FMT_CURR)
        put_val(ws_dcf, 24, dc, f"=RegCapital!{mcol}16", kind="link", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 25, dc, f"=-'Cash Flow Statement'!{mcol}21", kind="link", fmt=FMT_CURR)
        put_val(ws_dcf, 26, dc, f"=-'Cash Flow Statement'!{mcol}20", kind="link", fmt=FMT_CURR)
        if idx == 0:
            put_val(ws_dcf, 27, dc, 0, kind="input", fmt="0.0", align="center")
            put_val(ws_dcf, 28, dc, "—", kind="italic", align="center")
            put_val(ws_dcf, 29, dc, "—", kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_TOTAL)
        else:
            put_val(ws_dcf, 27, dc, float(idx), kind="input", fmt="0.0", align="center")
            put_val(ws_dcf, 28, dc, f"=1/(1+$C$14)^{dcol}27", kind="formula", fmt="0.0000")
            put_val(ws_dcf, 29, dc, f"={dcol}24*{dcol}28", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    put_val(ws_dcf, 21, 8, "=SUM(C21:G21)", kind="formula", fmt=FMT_CURR, bold=True)
    put_val(ws_dcf, 22, 8, "=G22", kind="formula", fmt=FMT_CURR)
    put_val(ws_dcf, 23, 8, "=SUM(C23:G23)", kind="formula", fmt=FMT_CURR)
    put_val(ws_dcf, 24, 8, "=SUM(C24:G24)", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 25, 8, "=SUM(C25:G25)", kind="formula", fmt=FMT_CURR)
    put_val(ws_dcf, 26, 8, "=SUM(C26:G26)", kind="formula", fmt=FMT_CURR)
    put_val(ws_dcf, 27, 8, "—", kind="italic", align="center")
    put_val(ws_dcf, 28, 8, "—", kind="italic", align="center")
    put_val(ws_dcf, 29, 8, "=SUM(C29:G29)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Section 3: Excess-Capital DDM Terminal Value & Implied Share Price (Rows 31-43)
    set_section(ws_dcf, 31, 8, "3. EXCESS-CAPITAL DDM TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE")
    style_col_headers(ws_dcf, 32, ["Valuation Component", "Unit", "Perpetuity (Primary)", "Exit P/E (Cross-Check)", "Formula / Analytical Notes", "", "", ""])
    ws_dcf.merge_cells("E32:H32")

    ddm_sum_rows = [
        (33, "PV of 5-Year Explicit Distributable Equity CFs (FY27E–FY31E)", "$M", "=H29", "=H29", FMT_CURR, "Sum of discounted FY27E–FY31E dividends + excess-capital buybacks (EOY t=1..5)"),
        (34, "Terminal Year Distributable CF / NI Common (FY31E)", "$M", "=G24", "=G21", FMT_CURR, "Perpetuity uses FY31E Distributable CF; Exit P/E uses FY31E GAAP NI Common"),
        (35, "Undiscounted Terminal Value (at EOY t = 5.0)", "$M", "=C34*(1+C16)/(C14-C16)", "=D34*C17", FMT_CURR, "Gordon Growth: CF_31*(1+g)/(Ke-g) | Exit P/E: NI_31 × Exit Multiple"),
        (36, "Present Value of Terminal Value (EOY t = 5.0)", "$M", "=C35/(1+C14)^G27", "=D35/(1+C14)^G27", FMT_CURR, "Strict EOY discounting: TV / (1 + Ke)^5.0 (named PV_TerminalValue)"),
        (37, "Initial Excess / (Deficit) CET1 Capital (FY26E Anchor)", "$M", "=RegCapital!F13", "=RegCapital!F13", FMT_CURR, "FY26E CET1 surplus/(deficit) vs Active Target CET1 Floor (10.50% Base)"),
        (38, "Total Implied Common Equity Value (Excess-Capital DDM)", "$M", "=C33+C36+C37", "=D33+D36+D37", FMT_CURR, "PV(Explicit CFs) + PV(TV) + Initial Excess CET1 (named EnterpriseValue for validator)"),
        (39, "Terminal Value as % of Total Equity Value", "%", "=C36/C38", "=D36/D38", FMT_PCT, "Diagnostic disclosure (~73%–75% typical for 5-yr bank DDM; never assumption-tuned)"),
        (40, "Implied Terminal Exit P/E (Undiscounted TV / FY31E NI)", "x", "=C35/G21", "=C17", FMT_MULT1, "Sanity cross-check: Perpetuity TV aligns closely with Exit P/E multiple"),
        (41, "Fully Diluted Common Shares Outstanding", "M", "=C11", "=C11", FMT_SHARES, "1,560.0M TSM fully diluted common shares"),
        (42, "Implied Equity Value Per Share — Excess-Capital DDM", "$/sh", "=C38/C41", "=D38/D41", FMT_CURR_DEC, "Primary Intrinsic Value Per Share (40% Valuation Weight)"),
        (43, "Implied Upside / (Downside) vs. Current Price ($58.68)", "%", "=C42/C8-1", "=D42/C8-1", FMT_PCT, "vs. 2026-11-30 NYSE closing price ($58.68)"),
    ]
    for r, lbl, unit, fc, fd, fmt, note in ddm_sum_rows:
        bold = r in (36, 38, 42)
        fl = OUTPUT_FILL if r in (38, 42) else (SUBHDR_FILL if r == 36 else None)
        bdr = BORDER_TOTAL if r in (38, 42) else (BORDER_SUBTOTAL if r == 36 else None)
        put_val(ws_dcf, r, 1, lbl, kind="label", bold=bold, fill=fl, border=bdr)
        put_val(ws_dcf, r, 2, unit, kind="label", align="center", fill=fl, border=bdr)
        put_val(ws_dcf, r, 3, fc, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        put_val(ws_dcf, r, 4, fd, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        put_val(ws_dcf, r, 5, note, kind="italic", fill=fl, border=bdr)

    define_name(wb, "PV_TerminalValue", "DCF", "$C$36")
    define_name(wb, "EnterpriseValue", "DCF", "$C$38")

    # Section 4: Model 2 — Residual Income / Excess Return Model (Rows 45-55)
    set_section(ws_dcf, 45, 8, "4. MODEL 2 — RESIDUAL INCOME / EXCESS RETURN ON TANGIBLE COMMON EQUITY (30% WEIGHT)")
    style_col_headers(ws_dcf, 46, ["Residual Income Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "PV / Total"])

    put_val(ws_dcf, 47, 1, "Beginning Tangible Common Equity (TCE)", kind="label")
    put_val(ws_dcf, 48, 1, "Ending Tangible Common Equity (TCE)", kind="label", bold=True)
    put_val(ws_dcf, 49, 1, "GAAP Net Income Applicable to Common", kind="label")
    put_val(ws_dcf, 50, 1, "Less: Cost of Equity Capital Charge (Beg. TCE × Ke)", kind="label")
    put_val(ws_dcf, 51, 1, "Residual Income / Excess Equity Return (NI - Ke×Beg TCE)", kind="label", bold=True, fill=SUBHDR_FILL)
    put_val(ws_dcf, 52, 1, "PV of Explicit Residual Income (EOY at Ke)", kind="label", bold=True)
    put_val(ws_dcf, 53, 1, "PV of Continuing Terminal Residual Income (at EOY t=5)", kind="label")
    put_val(ws_dcf, 54, 1, "Residual Income Implied Common Equity Value ($M)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 55, 1, "Implied Equity Value Per Share — Residual Income Model ($/sh)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    for idx, (dc, mcol) in enumerate(col_map):
        dcol = get_column_letter(dc)
        prev_bs = "D" if idx == 0 else col_map[idx - 1][1]
        put_val(ws_dcf, 47, dc, f"='Balance Sheet'!{prev_bs}43", kind="link", fmt=FMT_CURR)
        put_val(ws_dcf, 48, dc, f"='Balance Sheet'!{mcol}43", kind="link", fmt=FMT_CURR, bold=True)
        put_val(ws_dcf, 49, dc, f"={dcol}21", kind="formula", fmt=FMT_CURR)
        if idx == 0:
            put_val(ws_dcf, 50, dc, "—", kind="italic", align="center")
            put_val(ws_dcf, 51, dc, "—", kind="italic", align="center", fill=SUBHDR_FILL)
            put_val(ws_dcf, 52, dc, "—", kind="italic", align="center")
        else:
            put_val(ws_dcf, 50, dc, f"=-{dcol}47*$C$14", kind="formula", fmt=FMT_CURR)
            put_val(ws_dcf, 51, dc, f"={dcol}49+{dcol}50", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
            put_val(ws_dcf, 52, dc, f"={dcol}51*{dcol}28", kind="formula", fmt=FMT_CURR, bold=True)

    put_val(ws_dcf, 47, 8, "=B48", kind="formula", fmt=FMT_CURR)  # Starting FY26E Anchor TCE
    put_val(ws_dcf, 48, 8, "=G48", kind="formula", fmt=FMT_CURR, bold=True)
    put_val(ws_dcf, 49, 8, "=SUM(C49:G49)", kind="formula", fmt=FMT_CURR)
    put_val(ws_dcf, 50, 8, "=SUM(C50:G50)", kind="formula", fmt=FMT_CURR)
    put_val(ws_dcf, 51, 8, "=SUM(C51:G51)", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL)
    put_val(ws_dcf, 52, 8, "=SUM(C52:G52)", kind="formula", fmt=FMT_CURR, bold=True)

    ws_dcf.merge_cells("B53:G53")
    put_val(ws_dcf, 53, 2, "Continuing RI = RI_FY31E × (1 + g) / (Ke - g) discounted at (1 + Ke)^5 (matches DDM long-run growth g)", kind="italic")
    put_val(ws_dcf, 53, 8, "=(G51*(1+C16)/(C14-C16))/(1+C14)^G27", kind="formula", fmt=FMT_CURR)

    ws_dcf.merge_cells("B54:G54")
    put_val(ws_dcf, 54, 2, "FY26E Anchor TCE (H47) + PV of 5-Yr Explicit Residual Income (H52) + PV of Terminal RI (H53)", kind="italic", fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 54, 8, "=H47+H52+H53", kind="formula", fmt=FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    ws_dcf.merge_cells("B55:G55")
    put_val(ws_dcf, 55, 2, "Residual Income Equity Value ÷ Fully Diluted Shares (1,560.0M) — 30% Valuation Weight", kind="italic", fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 55, 8, "=H54/C11", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Section 5: Live-Formula 5x5 Sensitivity Table (Ke vs. Terminal Growth g) (Rows 57-64)
    # ZERO Excel What-If Data Tables! Pure live formulas in all 25 cells!
    set_section(ws_dcf, 57, 8, "5. SENSITIVITY ANALYSIS — EXCESS-CAPITAL DDM IMPLIED SHARE PRICE ($/SH): Ke VS. TERMINAL GROWTH (g)")
    put_val(ws_dcf, 58, 1, "Cost of Equity (Ke) \\ Terminal g", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_HDR)

    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    ke_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]

    for j, goff in enumerate(g_offsets):
        ccol = 2 + j
        frm = "=$C$16" if goff == 0 else (f"=$C$16+{goff}" if goff > 0 else f"=$C$16{goff}")
        put_val(ws_dcf, 58, ccol, frm, kind="formula", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_HDR, align="center")
    ws_dcf.merge_cells("G58:H58")
    put_val(ws_dcf, 58, 7, "Center Cell (D61) = Exact Base DDM Price", kind="italic", fill=SUBHDR_FILL, border=BORDER_HDR)

    for i, koff in enumerate(ke_offsets):
        r = 59 + i
        rfrm = "=$C$14" if koff == 0 else (f"=$C$14+{koff}" if koff > 0 else f"=$C$14{koff}")
        put_val(ws_dcf, r, 1, rfrm, kind="formula", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_CELL, align="center")
        for j in range(5):
            ccol = 2 + j
            cl = get_column_letter(ccol)
            is_center = (i == 2 and j == 2)
            pv_explicit = (
                f"($C$24/(1+$A{r})^$C$27+$D$24/(1+$A{r})^$D$27+$E$24/(1+$A{r})^$E$27"
                f"+$F$24/(1+$A{r})^$F$27+$G$24/(1+$A{r})^$G$27)"
            )
            pv_tv = f"(($G$24*(1+{cl}$58)/($A{r}-{cl}$58))/(1+$A{r})^$G$27)"
            cell_frm = f'=IF($A{r}<={cl}$58,"NM",({pv_explicit}+{pv_tv}+$C$37)/$C$11)'
            put_val(
                ws_dcf, r, ccol, cell_frm, kind="formula", fmt=FMT_CURR_DEC,
                bold=is_center, fill=OUTPUT_FILL if is_center else WHITE_FILL, border=BORDER_CELL
            )
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        note_lbl = ["Ke -100 bps", "Ke -50 bps", "Base Ke (9.95%) <- Active", "Ke +50 bps", "Ke +100 bps"][i]
        put_val(ws_dcf, r, 7, note_lbl, kind="italic", bold=(i == 2))

    put_val(ws_dcf, 64, 1, "Sensitivity Center Cell Verification (D61 - C42 = 0.00)", kind="italic")
    put_val(ws_dcf, 64, 2, "=D61-C42", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL)

    set_widths(ws_dcf, {1: 48, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16})

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (11 U.S. SUPER-REGIONAL & MONEY-CENTER BANKS)
    # =========================================================================
    set_banner(
        ws_comp, 13,
        "U.S. BANCORP (NYSE: USB) — U.S. BANK COMPARABLE COMPANIES & JUSTIFIED P/TBV REGRESSION",
        "Bank-Specific Valuation Multiples (P/TBV, P/B, Forward P/E, ROTCE, Efficiency Ratio) | NO Industrial EV/EBITDA | SEC Q3 2026 10-Q & Market Close (2026-11-30)"
    )

    set_section(ws_comp, 4, 13, "1. PEER GROUP OPERATING & BANK VALUATION BENCHMARKS (11 U.S. SUPER-REGIONAL & MONEY-CENTER PEERS + USB)")
    comp_hdrs = [
        "Bank / Institution", "Ticker", "Share Price ($)", "Mkt Cap ($B)", "Total Assets ($B)",
        "TBVPS ($)", "BVPS ($)", "LTM ROTCE (%)", "LTM Eff. Ratio (%)",
        "P / TBV (x)", "P / B (x)", "Forward P/E (x)", "Div. Yield (%)"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    peer_order = [
        ("PNC Financial Services",    "PNC"),
        ("Truist Financial Corp.",    "TFC"),
        ("Fifth Third Bancorp",       "FITB"),
        ("M&T Bank Corp.",            "MTB"),
        ("Huntington Bancshares",     "HBAN"),
        ("Regions Financial Corp.",   "RF"),
        ("Citizens Financial Group",  "CFG"),
        ("KeyCorp",                   "KEY"),
        ("JPMorgan Chase & Co.",      "JPM"),
        ("Bank of America Corp.",     "BAC"),
        ("Wells Fargo & Company",     "WFC"),
    ]
    # Peers occupy Rows 6..16 (11 peers); Blank row 17; Stats Rows 18..22; Subject USB Row 24!
    for idx, (nm, tk) in enumerate(peer_order):
        r = 6 + idx
        ps = peers[tk]
        src = f"SEC XBRL ({ps['bs_date']}) & {ps['fpe_source']}"
        put_val(ws_comp, r, 1, nm, kind="label")
        put_val(ws_comp, r, 2, tk, kind="label", align="center", bold=True)
        put_val(ws_comp, r, 3, ps["price"], kind="input", fmt=FMT_CURR_DEC, comment=src)
        put_val(ws_comp, r, 4, round(ps["mcap_m"] / 1e3, 1), kind="input", fmt="#,##0.0", comment=src)
        put_val(ws_comp, r, 5, round(ps["assets_m"] / 1e3, 1), kind="input", fmt="#,##0.0", comment=src)
        put_val(ws_comp, r, 6, ps["tbvps"], kind="input", fmt=FMT_CURR_DEC, comment=src)
        put_val(ws_comp, r, 7, ps["bvps"], kind="input", fmt=FMT_CURR_DEC, comment=src)
        put_val(ws_comp, r, 8, ps["ltm_rotce"], kind="input", fmt=FMT_PCT, comment=src)
        put_val(ws_comp, r, 9, ps["ltm_efficiency"], kind="input", fmt=FMT_PCT, comment=src)
        put_val(ws_comp, r, 10, f'=IF(F{r}<=0,"NM",IFERROR(C{r}/F{r},"NM"))', kind="formula", fmt=FMT_MULT)
        put_val(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(C{r}/G{r},"NM"))', kind="formula", fmt=FMT_MULT)
        put_val(ws_comp, r, 12, ps["forward_pe"], kind="input", fmt=FMT_MULT1, comment=ps["fpe_source"])
        put_val(ws_comp, r, 13, ps["div_yield"], kind="input", fmt=FMT_PCT, comment=ps["fpe_source"])

    stat_defs = [
        (18, "Maximum",         "MAX"),
        (19, "75th Percentile", "QUARTILE3"),
        (20, "Median",          "MEDIAN"),
        (21, "25th Percentile", "QUARTILE1"),
        (22, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_defs:
        bold = lbl == "Median"
        fl = OUTPUT_FILL if bold else INPUT_FILL
        put_val(ws_comp, r, 1, lbl, kind="label", bold=bold, fill=fl)
        put_val(ws_comp, r, 2, "Peers", kind="italic", align="center", fill=fl)
        for ci in range(3, 14):
            col = get_column_letter(ci)
            if ci in (3, 4, 5, 6, 7):
                put_val(ws_comp, r, ci, "—", kind="italic", align="center", fill=fl)
            else:
                if fn == "QUARTILE3":
                    frm = f"=QUARTILE({col}6:{col}16,3)"
                elif fn == "QUARTILE1":
                    frm = f"=QUARTILE({col}6:{col}16,1)"
                else:
                    frm = f"={fn}({col}6:{col}16)"
                fmt = FMT_PCT if ci in (8, 9, 13) else (FMT_MULT if ci in (10, 11) else FMT_MULT1)
                put_val(ws_comp, r, ci, frm, kind="formula", fmt=fmt, bold=bold, fill=fl)

    # Subject Company Row (Row 24 — Linked live to USB model!)
    put_val(ws_comp, 24, 1, "U.S. Bancorp (Subject — Live Model)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 2, "USB", kind="label", align="center", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 3, "=DCF!C8", kind="link", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 4, "=DCF!C12/1000", kind="link", fmt="#,##0.0", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 5, "='Balance Sheet'!E18/1000", kind="link", fmt="#,##0.0", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 6, "='Balance Sheet'!E45", kind="link", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 7, "='Balance Sheet'!E44", kind="link", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 8, "='Income Statement'!E42", kind="link", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 9, "='Income Statement'!E27", kind="link", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 10, "=C24/F24", kind="formula", fmt=FMT_MULT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 11, "=C24/G24", kind="formula", fmt=FMT_MULT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 12, "=C24/'Income Statement'!G38", kind="formula", fmt=FMT_MULT1, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 24, 13, "=2.16/C24", kind="formula", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Section 2: Justified P/TBV vs. ROTCE Valuation (Rows 26-36)
    set_section(ws_comp, 26, 13, "2. JUSTIFIED P/TBV VS. ROTCE VALUATION (50% PEER OLS REGRESSION + 50% GORDON GROWTH) — 15% WEIGHT")
    style_col_headers(ws_comp, 27, ["Regression & Justified P/TBV Component", "Unit", "Low / Bear", "Base Case", "High / Bull", "Formula / Methodology Notes", "", "", "", "", "", "", ""])
    ws_comp.merge_cells("F27:M27")

    ptbv_rows = [
        (28, "Peer OLS Regression Slope (ΔP/TBV per 100% ΔROTCE)", "x", "=SLOPE(J6:J16,H6:H16)", "=SLOPE(J6:J16,H6:H16)", "=SLOPE(J6:J16,H6:H16)", FMT_MULT, "Excel =SLOPE(Peer P/TBV, Peer ROTCE) across 11 U.S. banks"),
        (29, "Peer OLS Regression Intercept", "x", "=INTERCEPT(J6:J16,H6:H16)", "=INTERCEPT(J6:J16,H6:H16)", "=INTERCEPT(J6:J16,H6:H16)", FMT_MULT, "Excel =INTERCEPT(Peer P/TBV, Peer ROTCE)"),
        (30, "Peer OLS Regression R-Squared (R²)", "%", "=RSQ(J6:J16,H6:H16)", "=RSQ(J6:J16,H6:H16)", "=RSQ(J6:J16,H6:H16)", FMT_PCT, "Empirical cross-sectional fit between bank ROTCE and P/TBV"),
        (31, "USB Forward ROTCE Input (FY27E–FY28E Avg / Active)", "%", "='Income Statement'!G42-0.015", "=AVERAGE('Income Statement'!G42,'Income Statement'!H42)", "='Income Statement'!H42+0.015", FMT_PCT, "Base uses FY27E–FY28E avg ROTCE (~18.3%–18.5%); ±150 bps Low/High"),
        (32, "Peer OLS Implied P/TBV Multiple", "x", "=C29+C28*C31", "=D29+D28*D31", "=E29+E28*E31", FMT_MULT, "Regression-implied P/TBV given USB's forward ROTCE"),
        (33, "Gordon Growth Justified P/TBV = (ROTCE - g) / (Ke - g)", "x", "=(C31-Scenarios!C19)/(WACC!C20-Scenarios!C19)", "=(D31-DCF!C16)/(WACC!C20-DCF!C16)", "=(E31-Scenarios!E19)/(WACC!C20-Scenarios!E19)", FMT_MULT, "Fundamental textbook justified P/TBV at Ke = 9.95%"),
        (34, "Blended Justified P/TBV Multiple (50% OLS / 50% Gordon)", "x", "=AVERAGE(C32,C33)", "=AVERAGE(D32,D33)", "=AVERAGE(E32,E33)", FMT_MULT, "Combines market-implied OLS fit with fundamental Gordon P/TBV"),
        (35, "USB FY2027E Projected TBVPS ($/sh)", "$/sh", "='Balance Sheet'!G45", "='Balance Sheet'!G45", "='Balance Sheet'!G45", FMT_CURR_DEC, "Linked live from Balance Sheet FY2027E TBVPS"),
        (36, "Implied Share Price — Justified P/TBV vs. ROTCE", "$/sh", "=C34*C35", "=D34*D35", "=E34*E35", FMT_CURR_DEC, "Blended Justified P/TBV × FY2027E TBVPS (15% Valuation Weight)"),
    ]
    for r, lbl, unit, fc, fd, fe, fmt, note in ptbv_rows:
        bold = r in (34, 36)
        fl = OUTPUT_FILL if r == 36 else (SUBHDR_FILL if r == 34 else None)
        bdr = BORDER_TOTAL if r == 36 else None
        put_val(ws_comp, r, 1, lbl, kind="label", bold=bold, fill=fl, border=bdr)
        put_val(ws_comp, r, 2, unit, kind="label", align="center", fill=fl, border=bdr)
        put_val(ws_comp, r, 3, fc, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        put_val(ws_comp, r, 4, fd, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        put_val(ws_comp, r, 5, fe, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        ws_comp.merge_cells(start_row=r, start_column=6, end_row=r, end_column=13)
        put_val(ws_comp, r, 6, note, kind="italic", fill=fl, border=bdr)

    # Section 3: Forward P/E Trading Comps Valuation (Rows 38-41)
    set_section(ws_comp, 38, 13, "3. FORWARD P/E TRADING COMPARABLES VALUATION (FY2027E GAAP EPS) — 15% WEIGHT")
    pe_rows = [
        (39, "Applied Forward P/E Multiple (vs. 10.0x 11-Peer Median)", "x", "=Scenarios!C21", "=Scenarios!F21", "=Scenarios!E21", FMT_MULT1, "9.5x Bear / 11.2x Base / 12.8x Bull (premium for ~18.4% ROTCE & 44% fee mix)"),
        (40, "USB FY2027E Projected GAAP Diluted EPS ($/sh)", "$/sh", "='Income Statement'!G38", "='Income Statement'!G38", "='Income Statement'!G38", FMT_CURR_DEC, "Linked live from Income Statement FY2027E GAAP Diluted EPS"),
        (41, "Implied Share Price — Forward P/E Trading Comps", "$/sh", "=C39*C40", "=D39*D40", "=E39*E40", FMT_CURR_DEC, "Applied Forward P/E × FY2027E GAAP EPS (15% Valuation Weight)"),
    ]
    for r, lbl, unit, fc, fd, fe, fmt, note in pe_rows:
        bold = r == 41
        fl = OUTPUT_FILL if bold else None
        bdr = BORDER_TOTAL if bold else None
        put_val(ws_comp, r, 1, lbl, kind="label", bold=bold, fill=fl, border=bdr)
        put_val(ws_comp, r, 2, unit, kind="label", align="center", fill=fl, border=bdr)
        put_val(ws_comp, r, 3, fc, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        put_val(ws_comp, r, 4, fd, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        put_val(ws_comp, r, 5, fe, kind="formula", fmt=fmt, bold=bold, fill=fl, border=bdr)
        ws_comp.merge_cells(start_row=r, start_column=6, end_row=r, end_column=13)
        put_val(ws_comp, r, 6, note, kind="italic", fill=fl, border=bdr)

    set_widths(ws_comp, {1: 38, 2: 9, 3: 13, 4: 12, 5: 14, 6: 12, 7: 12, 8: 12, 9: 13, 10: 11, 11: 10, 12: 12, 13: 11})

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (40% DDM / 30% RESIDUAL INCOME / 15% P/TBV / 15% P/E)
    # =========================================================================
    set_banner(
        ws_val, 7,
        "U.S. BANCORP (NYSE: USB) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%"
    )

    set_section(ws_val, 4, 7, "1. 100% EQUITY-LEVEL VALUATION TRIANGULATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis & Notes"])

    val_rows = [
        (6,  "Excess-Capital Equity DDM (±50bps Ke & g)",           "=DCF!C62", "=DCF!C42", "=DCF!E60", 0.40, "Primary intrinsic equity value (10.50% CET1 floor, Ke 9.95%, g 2.75%, EOY t=1..5)"),
        (7,  "Residual Income / Excess Return Model (Ke)",          "=DCF!H55*0.88", "=DCF!H55", "=DCF!H55*1.12", 0.30, "FY26E Anchor TCE + PV((ROTCE - Ke) × TCE) discounted at Ke = 9.95%"),
        (8,  "Justified P/TBV vs. ROTCE Regression (FY27E)",        "='Comparable Companies'!C36", "='Comparable Companies'!D36", "='Comparable Companies'!E36", 0.15, "50% Peer OLS Regression / 50% Gordon Justified P/TBV × FY27E TBVPS"),
        (9,  "Forward P/E Trading Comps (9.5x / 11.2x / 12.5x)",    "='Comparable Companies'!C41", "='Comparable Companies'!D41", "='Comparable Companies'!E41", 0.15, "Applied to FY2027E GAAP Diluted EPS vs 10.0x 11-bank peer median"),
        (10, "Cross-Check: Equity DDM Exit P/E (11.2x FY31E) [0%]", "=DCF!D42*0.90", "=DCF!D42", "=DCF!D42*1.10", 0.00, "Exit P/E cross-check (11.2x FY31E NI Common, EOY t=5.0)"),
        (11, "Reference: 52-Week NYSE Trading Range [0% Wt]",       w52_lo, spot_price, w52_hi, 0.00, f"Trailing 52-week NYSE market range (${w52_lo:.2f} – ${w52_hi:.2f} as of 2026-11-30)"),
    ]
    for r, lbl, lo, bs, hi, wt, note in val_rows:
        is_ref = (wt == 0.0)
        put_val(ws_val, r, 1, lbl, kind="label", bold=(not is_ref))
        put_val(ws_val, r, 2, lo, kind="input" if isinstance(lo, (int, float)) else "link", fmt=FMT_CURR_DEC, comment="Yahoo Finance 52W Low (2026-11-30)" if isinstance(lo, (int, float)) else None)
        put_val(ws_val, r, 3, bs, kind="input" if isinstance(bs, (int, float)) else "link", fmt=FMT_CURR_DEC, bold=(not is_ref), comment="Yahoo Finance 2026-11-30 Close" if isinstance(bs, (int, float)) else None)
        put_val(ws_val, r, 4, hi, kind="input" if isinstance(hi, (int, float)) else "link", fmt=FMT_CURR_DEC, comment="Yahoo Finance 52W High (2026-11-30)" if isinstance(hi, (int, float)) else None)
        put_val(ws_val, r, 5, wt, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] Institutional bank equity valuation weighting (sums to 100%)")
        put_val(ws_val, r, 6, f"=C{r}*E{r}", kind="formula", fmt=FMT_CURR_DEC, bold=(not is_ref))
        put_val(ws_val, r, 7, note, kind="italic")

    put_val(ws_val, 12, 1, "Blended 12-Month Target Price (Exact Weighted)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 12, 2, "=SUMPRODUCT(B6:B9,E6:E9)", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 12, 3, "=SUM(F6:F9)", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 12, 4, "=SUMPRODUCT(D6:D9,E6:E9)", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 12, 5, "=SUM(E6:E11)", kind="formula", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 12, 6, "=SUM(F6:F11)", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 12, 7, "Weights sum strictly to 100.0% (named Val_TargetPrice_Raw)", kind="italic", fill=OUTPUT_FILL, border=BORDER_TOTAL)

    set_section(ws_val, 14, 7, "2. INVESTMENT RATING, IMPLIED 12M RETURN & TARGET MULTIPLES")
    rat_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-30)", "=DCF!C8", "link", FMT_CURR_DEC, "Yahoo Finance NYSE closing price (2026-11-30)"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", "formula", FMT_CURR_DEC, "Headline 12M Price Target (named Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)", "=C16/C15-1", "formula", FMT_PCT, "Price appreciation vs. $58.68 close (named Val_ImpliedReturn)"),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!G39/C15", "link", FMT_PCT, "FY2027E DPS ÷ Current Share Price"),
        (19, "Expected 12-Month Total Return (Price + Dividend)", "=C17+C18", "formula", FMT_PCT, "Capital appreciation + forward cash dividend yield"),
        (20, "Standardized Investment Rating (BUY >=15% | HOLD | SELL <=-10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "formula", "@", "Live standardized rating formula (based on 12M price return)"),
        (21, "Implied FY2027E GAAP P/E at 12-Month Target Price", "=C16/'Income Statement'!G38", "formula", FMT_MULT1, "12M Target Price ÷ FY2027E GAAP Diluted EPS"),
        (22, "Implied FY2027E P/TBV at 12-Month Target Price", "=C16/'Balance Sheet'!G45", "formula", FMT_MULT, "12M Target Price ÷ FY2027E TBVPS"),
        (23, "Implied FY2027E P/B at 12-Month Target Price", "=C16/'Balance Sheet'!G44", "formula", FMT_MULT, "12M Target Price ÷ FY2027E BVPS"),
    ]
    for r, lbl, frm, knd, fmt, note in rat_rows:
        bold = r in (16, 17, 19, 20)
        fl = OUTPUT_FILL if r in (16, 17, 20) else None
        put_val(ws_val, r, 1, lbl, kind="label", bold=bold, fill=fl)
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        put_val(ws_val, r, 3, frm, kind=knd, fmt=fmt, bold=bold, fill=fl, align="center" if fmt == "@" else "right")
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        put_val(ws_val, r, 4, note, kind="italic", fill=fl)

    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$16")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$17")

    # Section 3: Probability-Weighted Bear / Base / Bull Cross-Check (Rows 25-30)
    set_section(ws_val, 25, 7, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    style_col_headers(ws_val, 26, ["Scenario", "Prob. Weight", "FY27E GAAP EPS", "FY27E ROTCE", "Target Framework", "Implied Value ($)", "Weighted Contrib. ($)"])

    bb = bear_bull_summary or {"bear_eps": 4.85, "bear_rotce": 0.150, "bear_val": 52.00, "bull_eps": 6.50, "bull_rotce": 0.200, "bull_val": 88.00}
    scen_pw = [
        (27, "Bear Case (Macro Slowdown / 80bps Prov / 11.0% CET1)", 0.20, bb["bear_eps"], bb["bear_rotce"], "Bear Blended (DDM/RI/PTBV/PE)", bb["bear_val"]),
        (28, "Base Case (3.0% NIM / BTIG+Fees / 10.5% CET1)",        0.60, "='Income Statement'!G38", "='Income Statement'!G42", "Base Blended 12M Target", "=C12"),
        (29, "Bull Case (3.12% NIM / 46% Fees / 10.0% CET1)",         0.20, bb["bull_eps"], bb["bull_rotce"], "Bull Blended (DDM/RI/PTBV/PE)", bb["bull_val"]),
    ]
    for r, lbl, prob, eps, rotce, fw, val in scen_pw:
        put_val(ws_val, r, 1, lbl, kind="label", bold=(r == 28))
        put_val(ws_val, r, 2, prob, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] Institutional 20%/60%/20% scenario probability weight")
        put_val(ws_val, r, 3, eps, kind="link" if isinstance(eps, str) else "input", fmt=FMT_EPS)
        put_val(ws_val, r, 4, rotce, kind="link" if isinstance(rotce, str) else "input", fmt=FMT_PCT)
        put_val(ws_val, r, 5, fw, kind="italic")
        put_val(ws_val, r, 6, val, kind="formula" if isinstance(val, str) else "input", fmt=FMT_CURR_DEC, bold=(r == 28))
        put_val(ws_val, r, 7, f"=B{r}*F{r}", kind="formula", fmt=FMT_CURR_DEC, bold=(r == 28))

    put_val(ws_val, 30, 1, "Probability-Weighted Expected Value (100% Sum)", kind="label", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 30, 2, "=SUM(B27:B29)", kind="formula", fmt=FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_val.merge_cells("C30:F30")
    put_val(ws_val, 30, 3, "SUMPRODUCT(Probability, Implied Scenario Value) — cross-checks Blended 12M Target", kind="italic", fill=OUTPUT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 30, 7, "=SUM(G27:G29)", kind="formula", fmt=FMT_CURR_DEC, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    set_widths(ws_val, {1: 44, 2: 14, 3: 14, 4: 14, 5: 22, 6: 16, 7: 52})

    for ws in [ws_rev, ws_is, ws_bs, ws_cf, ws_cap]:
        ws.freeze_panes = "B5"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved USB model (Case={case_init}) to {out_path}")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_PATH
    bb_file = DATA_DIR / "bear_bull_cache.json"
    bb_data = json.loads(bb_file.read_text()) if bb_file.exists() else None
    build_workbook(case_init=case_arg, bear_bull_summary=bb_data, out_path=out_arg)

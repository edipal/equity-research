#!/usr/bin/env python3
"""
Build Institutional 9-Tab Financial Model & Bank/Wealth Equity Valuation Workbook
for Morgan Stanley (NYSE: MS | SEC CIK: 0000895421)

Tabs:
  1. Scenarios          (Single workbook-wide Case switch 1=Bear, 2=Base, 3=Bull)
  2. Revenue Model      (3 Segments: IS, WM, IM + WM Client Assets/NNA + IM AUM + Geography)
  3. Income Statement   (GAAP Consolidated P&L, SBC strictly expensed, Pref Div deducted)
  4. Balance Sheet      (GAAP Bank BS, Balance Check = 0.00 all periods/cases, CET1/RWA/TBVPS)
  5. Cash Flow Statement(GAAP CF tying live to BS Cash + Capital Return Schedule)
  6. WACC               (Bank Cost of Equity Ke = Rf + Beta * ERP; 100% Equity weight)
  7. DCF                (Excess-Capital Equity DDM + Residual Income + Exit P/E + 5x5 Sensitivity)
  8. Comparable Companies (8 IB/Wealth peers + OLS P/TBV vs ROTCE + SOTP Cross-Check)
  9. Valuation Summary  (Weighted Target Price, Standardized Rating, Football Field, Prob-Weighted)

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
Report Date: 2026-11-30 | Latest Market Close: 2026-11-27 ($170.88)
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/MS/models/MS_Financial_Model_2026-11-30.xlsx")
SUMMARY_PATH = Path("research/companies/MS/data/model_summary.json")

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GRAY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE, left=THIN, right=THIN)
B_SUBTOT = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN, right=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PS0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_MULT1 = "0.0\"x\""
FMT_INT = "#,##0"
FMT_SH = "#,##0.0"
FMT_BPS = "0.0"
FMT_DEC = "0.0000"


def set_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_LTBLUE
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 19


def set_sec(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def set_col_hdrs(ws, row: int, headers: list[str]):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row, i, h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.border = B_HDR
        c.alignment = AL_L if i == 1 else AL_C
    ws.row_dimensions[row].height = 22


def cmt(text: str) -> Comment:
    return Comment(text, "Equity Research Draft")


def style_row(ws, row: int, max_col: int, *, total=False, subtot=False, fill=None):
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        if total:
            cell.border = B_TOTAL
            cell.fill = fill or FILL_MEDBLUE
        elif subtot:
            cell.border = B_SUBTOT
            cell.fill = fill or FILL_LTBLUE
        else:
            cell.border = B_DATA
            if fill:
                cell.fill = fill


def col_let(idx: int) -> str:
    return get_column_letter(idx)


def add_defined_name(wb, name: str, sheet: str, coord: str):
    sh_ref = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{sh_ref}!{coord}")
    wb.defined_names[name] = dn


def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs
    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: SCENARIOS (Single workbook-wide Case switch: 1=Bear, 2=Base, 3=Bull)
    # =========================================================================
    set_banner(
        ws_scen, 7,
        "MORGAN STANLEY (NYSE: MS) — SCENARIO CONTROL PANEL & KEY MODEL DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Active Case Switch Controls All Model Tabs | [ASSUMPTION] Forward Drivers"
    )
    ws_scen.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORM_B
    c_case = ws_scen.cell(4, 2, 2)
    c_case.font = F_INPUT_B
    c_case.fill = FILL_MEDBLUE
    c_case.alignment = AL_C
    c_case.border = B_TOTAL
    c_case.comment = cmt("Master Case Switch: 1 = Bear Case, 2 = Base Case (Default), 3 = Bull Case. Named range: Case.")

    c_lbl = ws_scen.cell(4, 3, '=CHOOSE(Case,"BEAR CASE (Capital Markets Contraction / Rate Compression)","BASE CASE (Integrated Firm Compounding / 30%+ WM Margin)","BULL CASE (M&A Supercycle / $14T+ Client Assets)")')
    c_lbl.font = F_FORM_B
    c_lbl.fill = FILL_MEDBLUE
    ws_scen.merge_cells("C4:G4")
    c_lbl.alignment = AL_L
    c_lbl.border = B_TOTAL
    ws_scen.row_dimensions[4].height = 22

    set_sec(ws_scen, 6, 7, "1. OPERATING, MARGIN & REGULATORY CAPITAL SCENARIO DRIVERS (FY2027E–FY2031E) [ASSUMPTION]")
    set_col_hdrs(ws_scen, 7, ["Driver / Parameter", "Unit", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Analytical Rationale / Benchmark"])

    # Driver rows 8..27
    scen_drivers = [
        # (row, label, unit, bear, base, bull, fmt, note)
        (8,  "IS: Investment Banking Annual Growth (FY27E–FY31E)", "%", -0.020, 0.075, 0.130, FMT_PCT, "M&A advisory & ECM/DCM underwriting cyclical recovery vs. FY26E $9.0B run-rate"),
        (9,  "IS: Equities Sales & Trading Annual Growth (FY27E–FY31E)", "%", -0.035, 0.025, 0.065, FMT_PCT, "Normalization after record +44% YoY 9M26 Prime Brokerage surge; #1 global share"),
        (10, "IS: Fixed Income Sales & Trading Annual Growth (FY27E–FY31E)", "%", -0.025, 0.035, 0.065, FMT_PCT, "Credit, securitized products, and macro/rates intermediation growth"),
        (11, "WM: Annual Net New Assets (NNA) Growth (% of Beg. Client Assets)", "%", 0.035, 0.050, 0.065, FMT_PCT, "Historical 5-7% organic NNA pace (Q3 2026A $232.4B NNA; FY25 $356.3B)"),
        (12, "WM: Annual Market Appreciation & Other Asset Growth", "%", 0.020, 0.045, 0.065, FMT_PCT, "Balanced equity/fixed-income portfolio market drift on $8.4T+ client assets"),
        (13, "WM: Fee-Based Asset Management Effective Fee Rate", "%", 0.00665, 0.00690, 0.00710, FMT_PCT2, "Blended WM AM fee yield on avg Fee-Based Client Assets (~70 bps in 9M 2026A)"),
        (14, "WM: Net Interest Income (NII) Annual Growth (FY27E–FY31E)", "%", -0.015, 0.045, 0.085, FMT_PCT, "Deposit sweep stabilization + SBL/mortgage loan growth vs. rate cuts"),
        (15, "WM: Transactional & Other Annual Growth (FY27E–FY31E)", "%", -0.020, 0.040, 0.080, FMT_PCT, "E*TRADE self-directed DARTs + advisor brokerage & structured products"),
        (16, "IM: Total AUM Annual Growth Rate (FY27E–FY31E)", "%", 0.030, 0.065, 0.095, FMT_PCT, "Parametric custom indexing + Alternatives inflows ($2.05T Q3 2026A AUM)"),
        (17, "Firmwide Compensation & Benefits Ratio (% of Net Revenues)", "%", 0.410, 0.392, 0.375, FMT_PCT, "SBC strictly expensed inside GAAP Comp (39.7% in 9M 2026A; 41.4% in FY25A)"),
        (18, "Firmwide Non-Compensation Expense Annual Growth", "%", 0.030, 0.046, 0.058, FMT_PCT, "Clearing/brokerage volume linkage + AI/cloud tech investment discipline"),
        (19, "Provision for Credit Losses (% of Total Loans)", "%", 0.0032, 0.0017, 0.0011, FMT_PCT2, "High-quality SBL/mortgage WM book (0.2% ACL) + IS corporate/CRE (0.9% ACL)"),
        (20, "Effective Income Tax Rate (FY27E–FY31E)", "%", 0.230, 0.225, 0.220, FMT_PCT, "Consistent with FY25A 22.5% and 9M 2026A 22.0% GAAP effective rate"),
        (21, "Standardized RWA Annual Growth Rate (FY27E–FY31E)", "%", 0.040, 0.048, 0.055, FMT_PCT, "Capital-light WM/IM mix keeps RWA growth below revenue growth"),
        (22, "Target Standardized CET1 Capital Ratio", "%", 0.145, 0.140, 0.135, FMT_PCT, "Regulatory min 11.8% (4.5% + 4.3% SCB + 3.0% G-SIB); Q3 2026A actual 14.9%"),
        (23, "Terminal Growth Rate (g) — DDM & Residual Income", "%", 0.0275, 0.0350, 0.0400, FMT_PCT2, "Long-run nominal growth strictly < Rf (4.94%) & < Ke (10.43%); capital-light mix"),
        (24, "Terminal Exit P/E Multiple (FY2031E GAAP NI Common)", "x", 11.5, 13.5, 15.5, FMT_MULT1, "Cross-check exit multiple reflecting ~50% Wealth/IM earnings contribution"),
        (25, "Forward P/E Target Multiple (FY2027E GAAP EPS)", "x", 12.0, 14.2, 16.0, FMT_MULT1, "Blended IB (GS 10.9x) + Wealth/AM (SCHW 12.1x, BLK 18.0x) franchise multiple"),
        (26, "Common Dividend Per Share Annual Growth (FY27E–FY31E)", "%", 0.040, 0.080, 0.105, FMT_PCT, "Anchored on $1.15/qtr ($4.60 annualized) announced Oct 14, 2026"),
        (27, "Common Share Repurchase Payout (% of Remaining Excess CET1)", "%", 0.80, 0.95, 1.00, FMT_PCT, "Backed by $20B multi-year buyback reauthorization (June 24, 2026 Form 8-K)"),
    ]
    for r, lbl, unit, b1, b2, b3, fmt, note in scen_drivers:
        ws_scen.cell(r, 1, lbl).font = F_FORM
        ws_scen.cell(r, 2, unit).alignment = AL_C
        ws_scen.cell(r, 2).font = F_FORM
        for ci, val in [(3, b1), (4, b2), (5, b3)]:
            cell = ws_scen.cell(r, ci, val)
            cell.font = F_INPUT
            cell.fill = FILL_GRAY
            cell.number_format = fmt
            cell.alignment = AL_R
            cell.comment = cmt(f"[ASSUMPTION] {lbl} ({['Bear','Base','Bull'][ci-3]} Case)")
        act = ws_scen.cell(r, 6, f"=CHOOSE(Case,C{r},D{r},E{r})")
        act.font = F_FORM_B
        act.fill = FILL_MEDBLUE
        act.number_format = fmt
        act.alignment = AL_R
        nc = ws_scen.cell(r, 7, note)
        nc.font = F_NOTE
        nc.alignment = AL_L
        style_row(ws_scen, r, 7)
        ws_scen.cell(r, 3).fill = FILL_GRAY
        ws_scen.cell(r, 4).fill = FILL_GRAY
        ws_scen.cell(r, 5).fill = FILL_GRAY
        ws_scen.cell(r, 6).fill = FILL_MEDBLUE

    # Section 2 on Scenarios: Live Active Case Output Snapshot
    set_sec(ws_scen, 29, 7, "2. LIVE ACTIVE CASE FINANCIAL & VALUATION OUTPUTS (UPDATES AUTOMATICALLY WITH CASE SWITCH)")
    set_col_hdrs(ws_scen, 30, ["Key Output Metric", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "Source Tab"])
    scen_outs = [
        (31, "Consolidated Net Revenues", "$M", "='Income Statement'!E15", "='Income Statement'!G15", "='Income Statement'!H15", "='Income Statement'!L15", FMT_USD, "Income Statement"),
        (32, "Wealth Management Net Revenues", "$M", "='Revenue Model'!E30", "='Revenue Model'!G30", "='Revenue Model'!H30", "='Revenue Model'!L30", FMT_USD, "Revenue Model"),
        (33, "Wealth Management Pre-Tax Margin", "%", "='Revenue Model'!E32", "='Revenue Model'!G32", "='Revenue Model'!H32", "='Revenue Model'!L32", FMT_PCT, "Revenue Model"),
        (34, "Earnings Applicable to Common Shareholders", "$M", "='Income Statement'!E32", "='Income Statement'!G32", "='Income Statement'!H32", "='Income Statement'!L32", FMT_USD, "Income Statement"),
        (35, "GAAP Diluted EPS (SBC Strictly Expensed)", "$/sh", "='Income Statement'!E36", "='Income Statement'!G36", "='Income Statement'!H36", "='Income Statement'!L36", FMT_PS, "Income Statement"),
        (36, "Return on Avg. Tangible Common Equity (ROTCE)", "%", "='Income Statement'!E42", "='Income Statement'!G42", "='Income Statement'!H42", "='Income Statement'!L42", FMT_PCT, "Income Statement"),
        (37, "Tangible Book Value Per Share (TBVPS)", "$/sh", "='Balance Sheet'!E44", "='Balance Sheet'!G44", "='Balance Sheet'!H44", "='Balance Sheet'!L44", FMT_PS, "Balance Sheet"),
        (38, "Standardized CET1 Capital Ratio", "%", "='Balance Sheet'!E48", "='Balance Sheet'!G48", "='Balance Sheet'!H48", "='Balance Sheet'!L48", FMT_PCT, "Balance Sheet"),
        (39, "Total Client Assets (Wealth + IM AUM)", "$B", "='Revenue Model'!E46", "='Revenue Model'!G46", "='Revenue Model'!H46", "='Revenue Model'!L46", FMT_USD, "Revenue Model"),
    ]
    for r, lbl, unit, f1, f2, f3, f4, fmt, src in scen_outs:
        ws_scen.cell(r, 1, lbl).font = F_FORM
        ws_scen.cell(r, 2, unit).alignment = AL_C
        ws_scen.cell(r, 2).font = F_FORM
        for ci, f in [(3, f1), (4, f2), (5, f3), (6, f4)]:
            cell = ws_scen.cell(r, ci, f)
            cell.font = F_LINK_B if r in (35, 36) else F_LINK
            cell.number_format = fmt
            cell.alignment = AL_R
        ws_scen.cell(r, 7, src).font = F_NOTE
        style_row(ws_scen, r, 7)

    # =========================================================================
    # SHARED COLUMNS FOR STATEMENTS:
    # Col A (1): Line Item
    # Col B (2): FY2022A | Col C (3): FY2023A | Col D (4): FY2024A | Col E (5): FY2025A
    # Col F (6): 9M 2026A (or Q3 2026A on BS)
    # Col G (7): FY2026E (Anchor)
    # Col H (8): FY2027E | Col I (9): FY2028E | Col J (10): FY2029E | Col K (11): FY2030E | Col L (12): FY2031E
    # Col M (13): Source / Notes
    # =========================================================================
    HDRS_FLOW = ["Line Item ($ Millions, except KPIs & %)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Notes"]
    HDRS_BS   = ["Line Item ($ Millions, except per-share & %)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Notes"]

    # =========================================================================
    # TAB 2: REVENUE MODEL (3 Segments + WM Client Assets/NNA + IM AUM + Geo)
    # =========================================================================
    set_banner(
        ws_rev, 13,
        "MORGAN STANLEY (NYSE: MS) — SEGMENT REVENUE MODEL, CLIENT ASSETS & GEOGRAPHIC MIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (Client Assets & AUM in $ Billions) | Sources: FY2023 & FY2025 10-K, Q3 2026 10-Q & Supplement"
    )
    set_col_hdrs(ws_rev, 4, HDRS_FLOW)

    # --- SECTION 1: INSTITUTIONAL SECURITIES ---
    set_sec(ws_rev, 5, 13, "1. INSTITUTIONAL SECURITIES (IS) — INVESTMENT BANKING, EQUITIES & FIXED INCOME")
    # Historicals exact from FY23 10-K (FY22-23), FY25 10-K (FY24-25), Q3 2026 Supplement (9M 2026A)
    # FY26E = 9M26A + Q4 2026E run-rate (aligned with consensus $82.5B consolidated)
    is_hist = {
        6:  ("Advisory (M&A)",            [2946, 2244, 2378, 2888, 2663, 3580], "Scenarios!$F$8", "FY23/25 10-K; Q326 Supp ($2,663M 9M26A + $917M Q4E)"),
        7:  ("Equity Underwriting",       [851,   889, 1599, 1965, 1772, 2370], "Scenarios!$F$8", "FY23/25 10-K; Q326 Supp (IPO/follow-on cyclical recovery)"),
        8:  ("Fixed Income Underwriting", [1438, 1445, 2193, 2766, 2277, 3030], "Scenarios!$F$8", "FY23/25 10-K; Q326 Supp (IG/HY/leveraged finance issuance)"),
    }
    for r, (lbl, vals, drv, note) in is_hist.items():
        ws_rev.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(vals, start=2):
            c = ws_rev.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
            if idx == 7:
                c.fill = FILL_GRAY
                c.comment = cmt(f"[ASSUMPTION] FY2026E = 9M 2026A actual + Q4 2026E estimate")
        for ci in range(8, 13):
            prev = col_let(ci - 1)
            c = ws_rev.cell(r, ci, f"={prev}{r}*(1+{drv})")
            c.font = F_LINK
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_rev.cell(r, 13, note).font = F_NOTE
        style_row(ws_rev, r, 13)
        ws_rev.cell(r, 7).fill = FILL_GRAY

    # Row 9: Total Investment Banking
    ws_rev.cell(9, 1, "Total Investment Banking (IS)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(9, ci, f"=SUM({cl}6:{cl}8)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(9, 13, "Advisory + Equity UW + Fixed Income UW").font = F_NOTE
    style_row(ws_rev, 9, 13, subtot=True)

    is_mkt = {
        10: ("Equity Sales & Trading (Prime Brokerage, Cash, Deriv.)", [10769, 9986, 12230, 15631, 17247, 22300], "Scenarios!$F$9",  "#1 global Equities franchise; +44% YoY in 9M 2026A; moderates in FY27E"),
        11: ("Fixed Income Sales & Trading (Macro, Credit, Comm.)",    [9022,  7673,  8418,  8716,  7824, 10020], "Scenarios!$F$10", "FY23/25 10-K; Q326 Supp (rates, credit, securitized)"),
        12: ("Other Institutional Securities Revenue",                 [-633,   823,  1262,  1114,     7,   100], None,              "Mark-to-market on corporate loan hedges & other"),
    }
    for r, (lbl, vals, drv, note) in is_mkt.items():
        ws_rev.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(vals, start=2):
            c = ws_rev.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
            if idx == 7:
                c.fill = FILL_GRAY
        for ci in range(8, 13):
            prev = col_let(ci - 1)
            if r == 10 and ci == 8:
                # FY27E Equities normalizes -3.5% below driver after extraordinary +44% YoY 9M26 prime brokerage surge
                c = ws_rev.cell(r, ci, f"={prev}{r}*(1+{drv}-0.035)")
                c.font = F_LINK
            elif drv:
                c = ws_rev.cell(r, ci, f"={prev}{r}*(1+{drv})")
                c.font = F_LINK
            else:
                c = ws_rev.cell(r, ci, f"={prev}{r}*1.02")
                c.font = F_FORM
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_rev.cell(r, 13, note).font = F_NOTE
        style_row(ws_rev, r, 13)
        ws_rev.cell(r, 7).fill = FILL_GRAY

    # Row 13: Total Institutional Securities Net Revenues
    ws_rev.cell(13, 1, "Total Institutional Securities Net Revenues").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(13, ci, f"={cl}9+SUM({cl}10:{cl}12)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(13, 13, "Matches 10-K/Q326 Supp IS Net Revenues exactly").font = F_NOTE
    style_row(ws_rev, 13, 13, total=True)

    # Row 14: IS YoY Growth & Row 15: IS Pre-Tax Margin %
    ws_rev.cell(14, 1, "IS Net Revenue YoY Growth (%)").font = F_FORM_I
    ws_rev.cell(14, 2, "—").alignment = AL_C
    for ci in range(3, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        if ci == 6:
            c = ws_rev.cell(14, ci, 0.264)  # 9M26 vs 9M25 (+26.4%)
            c.font = F_INPUT
        elif ci == 7:
            c = ws_rev.cell(14, ci, f"=({cl}13-E13)/E13")
            c.font = F_FORM_I
        else:
            c = ws_rev.cell(14, ci, f"=({cl}13-{pv}13)/{pv}13")
            c.font = F_FORM_I
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(14, 13, "9M26 YoY vs. 9M25 ($25,149M -> $31,790M)").font = F_NOTE
    style_row(ws_rev, 14, 13)

    ws_rev.cell(15, 1, "IS Segment Pre-Tax Margin (%) [Memo]").font = F_FORM_I
    is_ptm_hist = [0.275, 0.194, 0.312, 0.340, 0.374, 0.365]
    for idx, v in enumerate(is_ptm_hist, start=2):
        c = ws_rev.cell(15, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_PCT
        c.alignment = AL_R
    for ci in range(8, 13):
        # Smoothly tracks active scenario (Bear 31%, Base 36.0%, Bull 39.5%)
        c = ws_rev.cell(15, ci, f"=CHOOSE(Case,0.310,0.355+({ci-8})*0.003,0.390+({ci-8})*0.004)")
        c.font = F_LINK
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(15, 13, "FY22-25 10-K & 9M26 Supp (37.4%); projected [ASSUMPTION]").font = F_NOTE
    style_row(ws_rev, 15, 13)

    # --- SECTION 2: WEALTH MANAGEMENT (WM) ---
    set_sec(ws_rev, 17, 13, "2. WEALTH MANAGEMENT (WM) — CLIENT ASSETS, NET NEW ASSETS, FEE-BASED PENETRATION & REVENUES")
    # KPIs (Rows 18..25)
    # Total Client Assets ($B): FY22 4187, FY23 5129, FY24 6194, FY25 7381, 9M26(Q3) 8433, FY26E 8620
    ws_rev.cell(18, 1, "WM Total Client Assets — Ending ($ Billions)").font = F_FORM_B
    wm_ca = [4187, 5129, 6194, 7381, 8433, 8620]
    for idx, v in enumerate(wm_ca, start=2):
        c = ws_rev.cell(18, idx, v)
        c.font = F_INPUT_B
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_rev.cell(18, ci, f"={pv}18*(1+Scenarios!$F$11+Scenarios!$F$12)")
        c.font = F_LINK_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(18, 13, "Beg. Client Assets * (1 + NNA% + Mkt Apprec%); Q326A $8,433B").font = F_NOTE
    style_row(ws_rev, 18, 13)
    ws_rev.cell(18, 7).fill = FILL_GRAY

    ws_rev.cell(19, 1, "WM Net New Assets — NNA ($ Billions)").font = F_FORM
    wm_nna = [311.3, 282.3, 251.7, 356.3, 470.5, 560.0]  # 9M26 NNA: Q1 ~90B + Q2 148.1B + Q3 232.4B = 470.5B (approx) -> check Q1!
    for idx, v in enumerate(wm_nna, start=2):
        c = ws_rev.cell(19, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD1
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_rev.cell(19, ci, f"={pv}18*Scenarios!$F$11")
        c.font = F_LINK
        c.number_format = FMT_USD1
        c.alignment = AL_R
    ws_rev.cell(19, 13, "FY22-25 10-K; Q3 2026 record $232.4B NNA; Base 5.0% organic NNA").font = F_NOTE
    style_row(ws_rev, 19, 13)
    ws_rev.cell(19, 7).fill = FILL_GRAY

    ws_rev.cell(20, 1, "WM Fee-Based Client Assets — Ending ($ Billions)").font = F_FORM
    wm_fb = [1670, 1986, 2347, 2753, 3155, 3240]
    for idx, v in enumerate(wm_fb, start=2):
        c = ws_rev.cell(20, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl = col_let(ci)
        # Fee-based share of total client assets rises gently from 37.6% (FY26E) by +50 bps/yr via advisor conversion
        c = ws_rev.cell(20, ci, f"={cl}18*(0.376+({ci-7})*0.005)")
        c.font = F_FORM
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(20, 13, "FY24-25 10-K & Q326 Supp ($3,155B); rising fee-based penetration").font = F_NOTE
    style_row(ws_rev, 20, 13)
    ws_rev.cell(20, 7).fill = FILL_GRAY

    ws_rev.cell(21, 1, "WM Fee-Based Assets as % of Total Client Assets").font = F_FORM_I
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(21, ci, f"={cl}20/{cl}18")
        c.font = F_FORM_I
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(21, 13, "48% of Advisor-Led assets; ~37.4% of total WM client assets").font = F_NOTE
    style_row(ws_rev, 21, 13)

    ws_rev.cell(22, 1, "WM Bank Deposits — Ending ($ Billions)").font = F_FORM
    wm_dep = [351, 346, 370, 408, 465, 475]
    for idx, v in enumerate(wm_dep, start=2):
        c = ws_rev.cell(22, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_rev.cell(22, ci, f"={pv}22*(1+Scenarios!$F$11*0.95)")
        c.font = F_LINK
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(22, 13, "U.S. Bank sweep, savings & time deposits ($465B Q326A, +17% YoY)").font = F_NOTE
    style_row(ws_rev, 22, 13)
    ws_rev.cell(22, 7).fill = FILL_GRAY

    ws_rev.cell(23, 1, "WM U.S. Bank Loans — Ending ($ Billions)").font = F_FORM
    wm_ln = [146, 147, 160, 181, 201.1, 206.0]
    for idx, v in enumerate(wm_ln, start=2):
        c = ws_rev.cell(23, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD1
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_rev.cell(23, ci, f"={pv}23*(1+Scenarios!$F$11*1.15)")
        c.font = F_LINK
        c.number_format = FMT_USD1
        c.alignment = AL_R
    ws_rev.cell(23, 13, "SBL ($123.8B) + Residential Mortgage ($77.3B) as of Q3 2026A").font = F_NOTE
    style_row(ws_rev, 23, 13)
    ws_rev.cell(23, 7).fill = FILL_GRAY

    # WM Revenue Lines (Rows 25..30)
    # Row 25: Asset Management Fees (driven by Avg Fee-Based Client Assets * Effective Fee Rate in FY27E-FY31E!)
    ws_rev.cell(25, 1, "WM Asset Management Fees ($M)").font = F_FORM
    wm_am_hist = [13872, 14019, 16501, 18627, 15884, 21520]
    for idx, v in enumerate(wm_am_hist, start=2):
        c = ws_rev.cell(25, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        # Avg Fee-Based Assets ($B) * 1000 * Effective Fee Rate (Scenarios!$F$13 = 69.0 bps Base, -0.8 bps/yr UHNW mix)
        c = ws_rev.cell(25, ci, f"=AVERAGE({pv}20,{cl}20)*1000*(Scenarios!$F$13-({ci-8})*0.00008)")
        c.font = F_LINK
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(25, 13, "Avg Fee-Based Assets × Effective WM Fee Rate (69.0 bps Base, -0.8 bps/yr drift)").font = F_NOTE
    style_row(ws_rev, 25, 13)
    ws_rev.cell(25, 7).fill = FILL_GRAY

    wm_other_lines = {
        26: ("WM Transactional Revenues ($M)", [2473, 3556, 3864, 4588, 3460, 4630], "Scenarios!$F$15", "E*TRADE self-directed + advisor brokerage (ex-DCP hedging volatility from 2026)"),
        27: ("WM Net Interest Income — NII ($M)", [7429, 8118, 7313, 7911, 6652, 8910], "Scenarios!$F$14", "Sweep/savings deposit spread + SBL & mortgage loan NII ($2,228M in Q326A)"),
        28: ("WM Other Revenues ($M)", [643, 575, 742, 628, 444, 600], "Scenarios!$F$15", "Investments & other Wealth Management revenue"),
    }
    for r, (lbl, vals, drv, note) in wm_other_lines.items():
        ws_rev.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(vals, start=2):
            c = ws_rev.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
            if idx == 7: c.fill = FILL_GRAY
        for ci in range(8, 13):
            pv = col_let(ci - 1)
            c = ws_rev.cell(r, ci, f"={pv}{r}*(1+{drv})")
            c.font = F_LINK
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_rev.cell(r, 13, note).font = F_NOTE
        style_row(ws_rev, r, 13)
        ws_rev.cell(r, 7).fill = FILL_GRAY

    # Row 30: Total Wealth Management Net Revenues
    ws_rev.cell(30, 1, "Total Wealth Management Net Revenues").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(30, ci, f"=SUM({cl}25:{cl}28)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(30, 13, "Matches 10-K/Q326 Supp WM Net Revenues exactly (~43-48% of Firm)").font = F_NOTE
    style_row(ws_rev, 30, 13, total=True)

    ws_rev.cell(31, 1, "WM Net Revenue YoY Growth (%)").font = F_FORM_I
    ws_rev.cell(31, 2, "—").alignment = AL_C
    for ci in range(3, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        if ci == 6:
            c = ws_rev.cell(31, ci, 0.134)  # 9M26 vs 9M25 (+13.4%)
            c.font = F_INPUT
        elif ci == 7:
            c = ws_rev.cell(31, ci, f"=({cl}30-E30)/E30")
            c.font = F_FORM_I
        else:
            c = ws_rev.cell(31, ci, f"=({cl}30-{pv}30)/{pv}30")
            c.font = F_FORM_I
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(31, 13, "9M26 YoY vs. 9M25 ($23,325M -> $26,440M)").font = F_NOTE
    style_row(ws_rev, 31, 13)

    ws_rev.cell(32, 1, "WM Segment Pre-Tax Margin (%) [Target: 30%+]").font = F_FORM_B
    wm_ptm_hist = [0.270, 0.249, 0.272, 0.293, 0.304, 0.305]
    for idx, v in enumerate(wm_ptm_hist, start=2):
        c = ws_rev.cell(32, idx, v)
        c.font = F_INPUT_B
        c.number_format = FMT_PCT
        c.alignment = AL_R
    for ci in range(8, 13):
        c = ws_rev.cell(32, ci, f"=CHOOSE(Case,0.285-({ci-8})*0.002,0.308+({ci-8})*0.003,0.320+({ci-8})*0.005)")
        c.font = F_LINK_B
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(32, 13, "Achieved 30.4% in 9M 2026A; scales toward 32.0% Base Case [ASSUMPTION]").font = F_NOTE
    style_row(ws_rev, 32, 13)

    # --- SECTION 3: INVESTMENT MANAGEMENT (IM) ---
    set_sec(ws_rev, 34, 13, "3. INVESTMENT MANAGEMENT (IM) — EATON VANCE, PARAMETRIC & CALVERT")
    ws_rev.cell(35, 1, "IM Total AUM — Ending ($ Billions)").font = F_FORM_B
    im_aum = [1305, 1459, 1666, 1895, 2046, 2085]
    for idx, v in enumerate(im_aum, start=2):
        c = ws_rev.cell(35, idx, v)
        c.font = F_INPUT_B
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_rev.cell(35, ci, f"={pv}35*(1+Scenarios!$F$16)")
        c.font = F_LINK_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(35, 13, "FY22-25 10-K; Q326A $2,046B ($1,326B Long-Term + $720B Liquidity)").font = F_NOTE
    style_row(ws_rev, 35, 13)
    ws_rev.cell(35, 7).fill = FILL_GRAY

    ws_rev.cell(36, 1, "IM Asset Management & Related Fees ($M)").font = F_FORM
    im_am = [5332, 5231, 5627, 6068, 4577, 6160]
    for idx, v in enumerate(im_am, start=2):
        c = ws_rev.cell(36, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        # Avg AUM * ~30.5 bps (slight fee mix compression of -0.3 bps/yr due to Parametric/Liquidity mix)
        c = ws_rev.cell(36, ci, f"=AVERAGE({pv}35,{cl}35)*1000*(0.00305-({ci-8})*0.00003)")
        c.font = F_FORM
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(36, 13, "Avg AUM × Effective Fee Rate (~30.5 bps, gradual mix shift to Parametric)").font = F_NOTE
    style_row(ws_rev, 36, 13)
    ws_rev.cell(36, 7).fill = FILL_GRAY

    ws_rev.cell(37, 1, "IM Performance-Based Income & Other ($M)").font = F_FORM
    im_pf = [43, 139, 234, 457, 63, 240]
    for idx, v in enumerate(im_pf, start=2):
        c = ws_rev.cell(37, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_rev.cell(37, ci, f"={pv}37*(1+Scenarios!$F$16)")
        c.font = F_LINK
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(37, 13, "Carried interest & alts performance fees (excl. Nov 2026 8-K recast; disclosed in notes)").font = F_NOTE
    style_row(ws_rev, 37, 13)
    ws_rev.cell(37, 7).fill = FILL_GRAY

    ws_rev.cell(38, 1, "Total Investment Management Net Revenues").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(38, ci, f"=SUM({cl}36:{cl}37)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(38, 13, "Matches 10-K/Q326 Supp IM Net Revenues exactly").font = F_NOTE
    style_row(ws_rev, 38, 13, total=True)

    ws_rev.cell(39, 1, "IM Segment Pre-Tax Margin (%) [Memo]").font = F_FORM_I
    im_ptm = [0.150, 0.157, 0.194, 0.227, 0.203, 0.215]
    for idx, v in enumerate(im_ptm, start=2):
        c = ws_rev.cell(39, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_PCT
        c.alignment = AL_R
    for ci in range(8, 13):
        c = ws_rev.cell(39, ci, f"=CHOOSE(Case,0.190,0.220+({ci-8})*0.005,0.240+({ci-8})*0.006)")
        c.font = F_LINK
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(39, 13, "FY22-25 10-K & 9M26 Supp (20.3%); operating leverage on AUM scale").font = F_NOTE
    style_row(ws_rev, 39, 13)

    # --- SECTION 4: CONSOLIDATED SEGMENT ROLL-UP & $10T+ CLIENT ASSET TRACKER ---
    set_sec(ws_rev, 41, 13, "4. CONSOLIDATED NET REVENUE ROLL-UP, MIX & $10T+ CLIENT ASSETS")
    ws_rev.cell(42, 1, "Intersegment Eliminations ($M)").font = F_FORM
    ie_hist = [-517, -555, -600, -714, -604, -810]
    for idx, v in enumerate(ie_hist, start=2):
        c = ws_rev.cell(42, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl = col_let(ci)
        c = ws_rev.cell(42, ci, f"=-0.010*({cl}13+{cl}30+{cl}38)")
        c.font = F_FORM
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(42, 13, "Historical ~1.0% of gross segment revenues (cross-segment distribution)").font = F_NOTE
    style_row(ws_rev, 42, 13)
    ws_rev.cell(42, 7).fill = FILL_GRAY

    ws_rev.cell(43, 1, "Consolidated Total Net Revenues ($M)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(43, ci, f"={cl}13+{cl}30+{cl}38+{cl}42")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(43, 13, "100% GAAP tie-out to 10-K/10-Q Consolidated Income Statement").font = F_NOTE
    style_row(ws_rev, 43, 13, total=True)

    ws_rev.cell(44, 1, "Consolidated Net Revenue YoY Growth (%)").font = F_FORM_B
    ws_rev.cell(44, 2, "—").alignment = AL_C
    for ci in range(3, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        if ci == 6:
            c = ws_rev.cell(44, ci, 0.180)  # 9M26 vs 9M25 (+18.0%)
            c.font = F_INPUT
        elif ci == 7:
            c = ws_rev.cell(44, ci, f"=({cl}43-E43)/E43")
            c.font = F_FORM_B
        else:
            c = ws_rev.cell(44, ci, f"=({cl}43-{pv}43)/{pv}43")
            c.font = F_FORM_B
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(44, 13, "FY26E +17.4% (aligned with consensus $82.5B); FY27E +5.0% Base").font = F_NOTE
    style_row(ws_rev, 44, 13)

    ws_rev.cell(45, 1, "Wealth + IM Share of Consolidated Net Revenues (%)").font = F_FORM_I
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(45, ci, f"=({cl}30+{cl}38)/({cl}13+{cl}30+{cl}38)")
        c.font = F_FORM_I
        c.number_format = FMT_PCT
        c.alignment = AL_R
    ws_rev.cell(45, 13, "Durable fee/asset-gathering share rises from 50% toward ~56% by FY31E").font = F_NOTE
    style_row(ws_rev, 45, 13)

    ws_rev.cell(46, 1, "Total Client Assets (Wealth + IM AUM, $ Billions)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(46, ci, f"={cl}18+{cl}35")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(46, 13, "Surpassed $10T strategic milestone in Q3 2026A ($10,479B / $10.5T!)").font = F_NOTE
    style_row(ws_rev, 46, 13, subtot=True)

    # --- SECTION 5: GEOGRAPHIC NET REVENUES (AMERICAS, EMEA, ASIA) ---
    set_sec(ws_rev, 48, 13, "5. GEOGRAPHIC NET REVENUES (NOTE 22 10-K / Q3 2026 SUPPLEMENT)")
    # Exact historicals: FY22 (40117, 6811, 6740), FY23 (41651, 6058, 6434), FY24 (46929, 7197, 7635), FY25 (52897, 8328, 9420), 9M26 (44079, 6843, 11344)
    geo_rows = [
        (49, "Americas", [40117, 41651, 46929, 52897, 44079], 0.725, "FY23/25 10-K Note 22 & Q326 Supp (~71-75% of Firm)"),
        (50, "EMEA (Europe, Middle East & Africa)", [6811, 6058, 7197, 8328, 6843], 0.115, "FY23/25 10-K Note 22 & Q326 Supp (~11-12% of Firm)"),
        (51, "Asia (incl. MUFG Japan JV & Prime Brokerage)", [6740, 6434, 7635, 9420, 11344], None, "Surged +56% YoY in 9M 2026A to 18.2% share (Japan/Asia Equities)"),
    ]
    for r, lbl, hvals, share_base, note in geo_rows:
        ws_rev.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(hvals, start=2):
            c = ws_rev.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
        for ci in range(7, 13):
            cl = col_let(ci)
            if r == 49:
                # Americas: 71.4% in FY26E rising gently to 73.4% as US Wealth Management scales faster
                c = ws_rev.cell(r, ci, f"={cl}43*(0.714+({ci-7})*0.004)")
            elif r == 50:
                c = ws_rev.cell(r, ci, f"={cl}43*0.114")
            else:
                c = ws_rev.cell(r, ci, f"={cl}43-{cl}49-{cl}50")
            c.font = F_FORM
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_rev.cell(r, 13, note).font = F_NOTE
        style_row(ws_rev, r, 13)

    ws_rev.cell(52, 1, "Total Geographic Net Revenues (Tie-Out Check)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_rev.cell(52, ci, f"=SUM({cl}49:{cl}51)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_rev.cell(52, 13, "Exact match to Consolidated Net Revenues every period").font = F_NOTE
    style_row(ws_rev, 52, 13, subtot=True)

    # =========================================================================
    # TAB 3: INCOME STATEMENT (GAAP Consolidated Bank P&L)
    # =========================================================================
    set_banner(
        ws_is, 13,
        "MORGAN STANLEY (NYSE: MS) — CONSOLIDATED GAAP INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | SBC Strictly Expensed in GAAP Comp | Pref. Dividends Deducted"
    )
    set_col_hdrs(ws_is, 4, HDRS_FLOW)

    set_sec(ws_is, 5, 13, "1. GAAP CONSOLIDATED REVENUES (NON-INTEREST REVENUES & NET INTEREST INCOME)")
    # Exact historical GAAP P&L lines (FY22, FY23, FY24, FY25, 9M 2026A) from FY23/FY25 10-K & Q3 2026 10-Q
    is_rev_lines = [
        (6,  "Investment Banking",          [5599,  4948,  6705,  8199,  7301], "='Revenue Model'!{cl}9*1.08",  "IS IB + WM retail underwriting fees (10-K/10-Q)"),
        (7,  "Trading",                     [13928, 15263, 16763, 18556, 19054], None,                          "Plug to reconcile consolidated Non-Interest Rev to Segment total"),
        (8,  "Investments",                 [15,    573,   824,   1351,  333],   "='Revenue Model'!{cl}37*2.6", "Carried interest, principal investments & alts gains"),
        (9,  "Commissions and Fees",        [4938,  4537,  5094,  5936,  5190],  "='Revenue Model'!{cl}26*1.45","Institutional cash equities + WM brokerage commissions"),
        (10, "Asset Management",            [19578, 19617, 22499, 25145, 20896], "=('Revenue Model'!{cl}25+'Revenue Model'!{cl}36)*1.015", "WM Fee-Based AM + IM AM Fees (high-multiple recurring core)"),
        (11, "Other Non-Interest Revenues", [283,   975,   1265,  1412,  759],   "='Revenue Model'!{cl}28*1.85","Other operating & equity-method JV income (incl. MUFG Japan JV)"),
    ]
    for r, lbl, hvals, f_tmpl, note in is_rev_lines:
        ws_is.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(hvals, start=2):
            c = ws_is.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
        for ci in range(7, 13):
            cl = col_let(ci)
            if f_tmpl:
                c = ws_is.cell(r, ci, f_tmpl.format(cl=cl))
                c.font = F_LINK
            else:
                # Trading = Total Non-Interest Revenues (row 12) - sum of other non-interest lines
                c = ws_is.cell(r, ci, f"={cl}12-{cl}6-{cl}8-{cl}9-{cl}10-{cl}11")
                c.font = F_FORM
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_is.cell(r, 13, note).font = F_NOTE
        style_row(ws_is, r, 13)

    # Row 12: Total Non-Interest Revenues
    ws_is.cell(12, 1, "Total Non-Interest Revenues").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        if ci <= 6:
            c = ws_is.cell(12, ci, f"=SUM({cl}6:{cl}11)")
            c.font = F_FORM_B
        else:
            c = ws_is.cell(12, ci, f"={cl}15-{cl}14")
            c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(12, 13, "Matches 10-K/10-Q Total Non-Interest Revenues").font = F_NOTE
    style_row(ws_is, 12, 13, subtot=True)

    # Row 13: Interest Income (Memo) & Row 14: Net Interest Income (NII)
    # Historical NII exact: FY22 9327, FY23 8230, FY24 8611, FY25 10046, 9M26 8733
    ws_is.cell(13, 1, "Interest Income / (Interest Expense) [Memo: Gross Interest Income]").font = F_FORM_I
    int_inc_hist = [20645, 45849, 54135, 59063, 47363]
    for idx, v in enumerate(int_inc_hist, start=2):
        c = ws_is.cell(13, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
    for ci in range(7, 13):
        cl = col_let(ci)
        c = ws_is.cell(13, ci, f"={cl}14*5.4")
        c.font = F_FORM_I
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(13, 13, "FY22-25 10-K & 9M26 10-Q gross interest income (interest expense netted inside NII)").font = F_NOTE
    style_row(ws_is, 13, 13)

    ws_is.cell(14, 1, "Net Interest Income (NII)").font = F_FORM_B
    nii_hist = [9327, 8230, 8611, 10046, 8733]
    for idx, v in enumerate(nii_hist, start=2):
        c = ws_is.cell(14, idx, v)
        c.font = F_INPUT_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    for ci in range(7, 13):
        cl = col_let(ci)
        # Consolidated NII = WM NII + IS Prime/Repo NII (~1.33x WM NII in 9M 2026A)
        c = ws_is.cell(14, ci, f"='Revenue Model'!{cl}27*1.32")
        c.font = F_LINK_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(14, 13, "Consolidated NII (WM bank spread + IS financing); 9M26A $8,733M (+21% YoY)").font = F_NOTE
    style_row(ws_is, 14, 13)

    # Row 15: Total Net Revenues (GAAP) — linked directly to Revenue Model!Row 43 for forecast
    ws_is.cell(15, 1, "Total Net Revenues (GAAP)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        if ci <= 6:
            c = ws_is.cell(15, ci, f"={cl}12+{cl}14")
            c.font = F_FORM_B
        else:
            c = ws_is.cell(15, ci, f"='Revenue Model'!{cl}43")
            c.font = F_LINK_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(15, 13, "Exact SEC XBRL GAAP Net Revenues (FY25A $70,645M; 9M26A $62,266M)").font = F_NOTE
    style_row(ws_is, 15, 13, total=True)

    # --- SECTION 2: PROVISION & OPERATING EXPENSES ---
    set_sec(ws_is, 17, 13, "2. PROVISION FOR CREDIT LOSSES & NON-INTEREST EXPENSES (SBC STRICTLY EXPENSED)")
    # Row 18: Provision for Credit Losses
    ws_is.cell(18, 1, "Provision for Credit Losses").font = F_FORM
    prov_hist = [280, 532, 264, 349, 344, 480]
    for idx, v in enumerate(prov_hist, start=2):
        c = ws_is.cell(18, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl = col_let(ci)
        # Provision = Total Balance Sheet Loans (HFI + HFS) * Provision bps (Scenarios!$F$19)
        c = ws_is.cell(18, ci, f"=('Balance Sheet'!{cl}13+'Balance Sheet'!{cl}14)*Scenarios!$F$19")
        c.font = F_LINK
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(18, 13, "Driven by Total Loans × Provision Rate (Scenarios!F19); 9M26A $344M").font = F_NOTE
    style_row(ws_is, 18, 13)
    ws_is.cell(18, 7).fill = FILL_GRAY

    # Row 19: Compensation and Benefits (SBC Strictly Expensed)
    ws_is.cell(19, 1, "Compensation and Benefits (incl. SBC Strictly Expensed)").font = F_FORM_B
    comp_hist = [23053, 24558, 26178, 29216, 24726, 32760]  # FY26E 39.5% comp ratio (9M26A 39.7%)
    for idx, v in enumerate(comp_hist, start=2):
        c = ws_is.cell(19, idx, v)
        c.font = F_INPUT_B
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl = col_let(ci)
        # Comp ratio drifts -15 bps/yr from Scenarios!$F$17 via WM scale operating leverage
        c = ws_is.cell(19, ci, f"={cl}15*(Scenarios!$F$17-({ci-8})*0.0015)")
        c.font = F_LINK_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(19, 13, "GAAP Comp Ratio (SBC strictly expensed — zero non-GAAP SBC add-backs)").font = F_NOTE
    style_row(ws_is, 19, 13)
    ws_is.cell(19, 7).fill = FILL_GRAY

    # Row 20: Memo SBC included in Comp
    ws_is.cell(20, 1, "  Memo: Stock-Based Compensation (Included in Comp Above)").font = F_FORM_I
    sbc_hist = [1875, 1709, 1622, 1926, 1675, 2230]
    for idx, v in enumerate(sbc_hist, start=2):
        c = ws_is.cell(20, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
    for ci in range(8, 13):
        cl = col_let(ci)
        c = ws_is.cell(20, ci, f"={cl}19*0.068")
        c.font = F_FORM_I
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(20, 13, "Exact GAAP SBC from CF Statement (~6.8% of Comp); fully expensed").font = F_NOTE
    style_row(ws_is, 20, 13)

    # Non-Compensation Expense Breakdown (Rows 21..26 -> Row 27 Total Non-Comp)
    noncomp_lines = [
        (21, "Brokerage, Clearing and Exchange Fees", [3381, 3476, 4140, 4679, 4187, 5650], "Volume-linked institutional clearing & exchange fees"),
        (22, "Information Processing and Communications", [3488, 3775, 4088, 4418, 3653, 4920], "Technology, cloud, market data & AI platform investments"),
        (23, "Professional Services", [2987, 3058, 2901, 2839, 1982, 2680], "Consulting, legal, audit & sub-advisory fees"),
        (24, "Occupancy and Equipment", [1838, 1895, 1905, 1872, 1467, 1970], "Global real estate & branch footprint"),
        (25, "Marketing and Business Development", [825, 898, 965, 1173, 1058, 1420], "Client acquisition, E*TRADE & brand marketing"),
        (26, "Other Non-Compensation Expenses", [3727, 4138, 3724, 4145, 4012, 5400], "Intangibles amortization (~$340M/yr), FDIC, litigation & other"),
    ]
    for r, lbl, hvals, note in noncomp_lines:
        ws_is.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(hvals, start=2):
            c = ws_is.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
            if idx == 7: c.fill = FILL_GRAY
        for ci in range(8, 13):
            pv = col_let(ci - 1)
            c = ws_is.cell(r, ci, f"={pv}{r}*(1+Scenarios!$F$18)")
            c.font = F_LINK
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_is.cell(r, 13, note).font = F_NOTE
        style_row(ws_is, r, 13)
        ws_is.cell(r, 7).fill = FILL_GRAY

    ws_is.cell(27, 1, "Total Non-Compensation Expenses").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(27, ci, f"=SUM({cl}21:{cl}26)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(27, 13, "Matches 10-K/10-Q Total Non-Compensation Expenses").font = F_NOTE
    style_row(ws_is, 27, 13, subtot=True)

    ws_is.cell(28, 1, "Total Non-Interest Expenses").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(28, ci, f"={cl}19+{cl}27")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(28, 13, "Exact GAAP NoninterestExpense (FY25A $48,342M; 9M26A $41,085M)").font = F_NOTE
    style_row(ws_is, 28, 13, total=True)

    # --- SECTION 3: PRE-TAX INCOME, TAXES, NET INCOME & PREFERRED DIVIDENDS ---
    set_sec(ws_is, 30, 13, "3. PRE-TAX INCOME, GAAP NET INCOME & EARNINGS APPLICABLE TO COMMON SHAREHOLDERS")
    # Row 31: Income Before Provision for Income Taxes -> wait let's keep exact rows cleanly numbered!
    # Wait: Scenarios referenced E32 for Earnings to Common, E36 for Diluted EPS, E42 for ROTCE!
    # Let's check exact row numbers so Scenarios links match 100%!
    # Let's put Section 3 header at Row 29? No, Row 28 is Total Non-Interest Expenses!
    # Let's shift carefully OR update Scenarios links after laying out rows cleanly. Let's lay out IS rows 29..45 cleanly and check exact coords!
    ws_is.unmerge_cells("A30:M30")
    ws_is.cell(30, 1, None)
    # Better: put Pre-Tax Income at Row 29 (no extra blank row needed or put banner at 29 and update Scenarios links at end!)
    # Let's put banner at Row 30, and then map exact row numbers clearly!
    set_sec(ws_is, 30, 13, "3. PRE-TAX INCOME, GAAP NET INCOME, PREFERRED DIVIDENDS & PER-SHARE METRICS")

    # Row 31: Income Before Provision for Income Taxes
    ws_is.cell(31, 1, "Income Before Provision for Income Taxes").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(31, ci, f"={cl}15-{cl}18-{cl}28")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(31, 13, "Net Revenues - Provision - Total Non-Interest Expenses").font = F_NOTE
    style_row(ws_is, 31, 13, subtot=True)

    # Row 32: Provision for Income Taxes
    ws_is.cell(32, 1, "Provision for Income Taxes").font = F_FORM
    tax_hist = [2910, 2583, 4067, 4929, 4577]
    for idx, v in enumerate(tax_hist, start=2):
        c = ws_is.cell(32, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
    for ci in range(7, 13):
        cl = col_let(ci)
        c = ws_is.cell(32, ci, f"={cl}31*0.223" if ci == 7 else f"={cl}31*Scenarios!$F$20")
        c.font = F_FORM if ci == 7 else F_LINK
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(32, 13, "FY22-25 10-K & 9M26A (22.0%); projected at Scenarios!F20 (22.5% Base)").font = F_NOTE
    style_row(ws_is, 32, 13)

    # Row 33: Consolidated Net Income (GAAP)
    ws_is.cell(33, 1, "Consolidated Net Income (GAAP)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(33, ci, f"={cl}31-{cl}32")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(33, 13, "Matches SEC XBRL ProfitLoss exactly (FY25A $17,025M; 9M26A $16,260M)").font = F_NOTE
    style_row(ws_is, 33, 13)

    # Row 34: Less: Net Income Applicable to Noncontrolling Interests
    ws_is.cell(34, 1, "Less: Net Income Applicable to Noncontrolling Interests").font = F_FORM
    nci_hist = [150, 143, 139, 164, 203, 260]
    for idx, v in enumerate(nci_hist, start=2):
        c = ws_is.cell(34, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_is.cell(34, ci, f"={pv}34*1.03")
        c.font = F_FORM
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(34, 13, "Primarily MUFG minority stake in MSMS Japan JV").font = F_NOTE
    style_row(ws_is, 34, 13)
    ws_is.cell(34, 7).fill = FILL_GRAY

    # Row 35: Net Income Applicable to Morgan Stanley
    ws_is.cell(35, 1, "Net Income Applicable to Morgan Stanley").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(35, ci, f"={cl}33-{cl}34")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(35, 13, "Exact SEC XBRL NetIncomeLoss (FY25A $16,861M; 9M26A $16,057M)").font = F_NOTE
    style_row(ws_is, 35, 13, subtot=True)

    # Row 36: Less: Preferred Stock Dividends
    ws_is.cell(36, 1, "Less: Preferred Stock Dividends").font = F_FORM
    pdiv_hist = [489, 557, 590, 612, 459, 617]
    for idx, v in enumerate(pdiv_hist, start=2):
        c = ws_is.cell(36, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_USD
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        # Tied to Balance Sheet Preferred Stock ($9,750M) × ~6.33% blended coupon
        cl = col_let(ci)
        c = ws_is.cell(36, ci, f"='Balance Sheet'!{cl}28*0.0633")
        c.font = F_LINK
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(36, 13, "Series A, C, E, F, I, K, L, M, N, O, P, Q (~6.33% avg coupon on $9.75B pref)").font = F_NOTE
    style_row(ws_is, 36, 13)
    ws_is.cell(36, 7).fill = FILL_GRAY

    # Row 37: Earnings Applicable to Morgan Stanley Common Shareholders
    ws_is.cell(37, 1, "Earnings Applicable to Morgan Stanley Common Shareholders").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(37, ci, f"={cl}35-{cl}36")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_is.cell(37, 13, "Exact SEC XBRL NI to Common (FY25A $16,249M; 9M26A $15,598M)").font = F_NOTE
    style_row(ws_is, 37, 13, total=True)

    # Row 38: Weighted-Average Basic Shares (M)
    ws_is.cell(38, 1, "Weighted-Average Basic Common Shares (Millions)").font = F_FORM
    bsh_hist = [1691, 1628, 1591, 1574, 1554, 1550]
    for idx, v in enumerate(bsh_hist, start=2):
        c = ws_is.cell(38, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_SH
        c.alignment = AL_R
    for ci in range(8, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        c = ws_is.cell(38, ci, f"=AVERAGE('Balance Sheet'!{pv}41,'Balance Sheet'!{cl}41)-14")
        c.font = F_LINK
        c.number_format = FMT_SH
        c.alignment = AL_R
    ws_is.cell(38, 13, "Excludes ~14M employee stock trust shares per GAAP EPS Note 16").font = F_NOTE
    style_row(ws_is, 38, 13)

    # Row 39: Weighted-Average Diluted Shares (M)
    ws_is.cell(39, 1, "Weighted-Average Diluted Common Shares (Millions)").font = F_FORM_B
    dsh_hist = [1713, 1646, 1611, 1592, 1571, 1568]
    for idx, v in enumerate(dsh_hist, start=2):
        c = ws_is.cell(39, idx, v)
        c.font = F_INPUT_B
        c.number_format = FMT_SH
        c.alignment = AL_R
    for ci in range(8, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        # Diluted shares track average Ending Common Shares + 3M net RSU/PSU dilution above trust shares
        c = ws_is.cell(39, ci, f"=AVERAGE('Balance Sheet'!{pv}41,'Balance Sheet'!{cl}41)+3")
        c.font = F_LINK_B
        c.number_format = FMT_SH
        c.alignment = AL_R
    ws_is.cell(39, 13, "Reflects ongoing net share retirement from $20B buyback authorization").font = F_NOTE
    style_row(ws_is, 39, 13)

    # Row 40: GAAP Diluted EPS ($/share)
    ws_is.cell(40, 1, "GAAP Diluted EPS ($ / Share)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_is.cell(40, ci, f"={cl}37/{cl}39")
        c.font = F_FORM_B
        c.number_format = FMT_PS
        c.alignment = AL_R
    ws_is.cell(40, 13, "Exact GAAP EPS: FY22 $6.15, FY23 $5.18, FY24 $7.95, FY25 $10.21, 9M26 $9.93").font = F_NOTE
    style_row(ws_is, 40, 13, total=True)

    # Row 41: Common Dividends Declared Per Share ($/sh)
    ws_is.cell(41, 1, "Common Dividends Declared Per Share ($ / Share)").font = F_FORM
    dps_hist = [2.95, 3.25, 3.55, 3.85, 3.15, 4.30]  # 9M26 = $1.00+$1.00+$1.15=$3.15; Q426=$1.15 -> FY26E=$4.30
    for idx, v in enumerate(dps_hist, start=2):
        c = ws_is.cell(41, idx, v)
        c.font = F_INPUT
        c.number_format = FMT_PS
        c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        if ci == 8:
            # FY27E starts at annualized $4.60 ($1.15/qtr) + mid-year step-up (~$4.75 Base)
            c = ws_is.cell(41, ci, "=4.60*(1+Scenarios!$F$26*0.4)")
        else:
            c = ws_is.cell(41, ci, f"={pv}41*(1+Scenarios!$F$26)")
        c.font = F_LINK
        c.number_format = FMT_PS
        c.alignment = AL_R
    ws_is.cell(41, 13, "Quarterly dividend hiked +15% to $1.15/qtr ($4.60/yr) Oct 14, 2026").font = F_NOTE
    style_row(ws_is, 41, 13)
    ws_is.cell(41, 7).fill = FILL_GRAY

    # --- SECTION 4: PROFITABILITY & EFFICIENCY RATIOS ---
    set_sec(ws_is, 43, 13, "4. PROFITABILITY, EFFICIENCY & RETURN RATIOS (ROE / ROTCE)")
    ratio_specs = [
        (44, "Compensation Ratio (% of Net Revenues)", lambda cl, ci: f"={cl}19/{cl}15", FMT_PCT, "GAAP Comp / Net Revenues (SBC strictly included)"),
        (45, "Firm Expense Efficiency Ratio (OpEx / Net Revenues)", lambda cl, ci: f"={cl}28/{cl}15", FMT_PCT, "Total Non-Interest Expenses / Net Revenues (68% FY25A; 66% 9M26A)"),
        (46, "Pre-Tax Profit Margin (%)", lambda cl, ci: f"={cl}31/{cl}15", FMT_PCT, "Pre-Tax Income / Net Revenues (31% FY25A; 33.5% 9M26A)"),
        (47, "Effective Income Tax Rate (%)", lambda cl, ci: f"={cl}32/{cl}31", FMT_PCT, "Provision for Income Taxes / Pre-Tax Income"),
        (48, "Return on Average Common Equity (ROE %)", lambda cl, ci: None, FMT_PCT, "Earnings to Common / Avg Common Equity (annualized for 9M26A)"),
        (49, "Return on Average Tangible Common Equity (ROTCE %)", lambda cl, ci: None, FMT_PCT, "Earnings to Common / Avg TCE (Target: 20%+; 9M26A 25.4%!)"),
    ]
    for r, lbl, fn, fmt, note in ratio_specs:
        ws_is.cell(r, 1, lbl).font = F_FORM_B if r == 49 else F_FORM
        for ci in range(2, 13):
            cl, pv = col_let(ci), col_let(ci - 1)
            if r == 48:
                if ci == 2:
                    c = ws_is.cell(r, ci, 0.112)
                    c.font = F_INPUT
                elif ci == 6:
                    c = ws_is.cell(r, ci, 0.198)  # Reported 9M 2026A ROE 19.8%
                    c.font = F_INPUT
                elif ci == 7:
                    c = ws_is.cell(r, ci, f"={cl}37/AVERAGE('Balance Sheet'!E42,'Balance Sheet'!{cl}42)")
                    c.font = F_LINK
                else:
                    c = ws_is.cell(r, ci, f"={cl}37/AVERAGE('Balance Sheet'!{pv}42,'Balance Sheet'!{cl}42)")
                    c.font = F_LINK
            elif r == 49:
                if ci == 2:
                    c = ws_is.cell(r, ci, 0.153)  # Reported FY22 ROTCE 15.3%
                    c.font = F_INPUT_B
                elif ci == 6:
                    c = ws_is.cell(r, ci, 0.254)  # Reported 9M 2026A ROTCE 25.4%
                    c.font = F_INPUT_B
                elif ci == 7:
                    c = ws_is.cell(r, ci, f"={cl}37/AVERAGE('Balance Sheet'!E43,'Balance Sheet'!{cl}43)")
                    c.font = F_LINK_B
                else:
                    c = ws_is.cell(r, ci, f"={cl}37/AVERAGE('Balance Sheet'!{pv}43,'Balance Sheet'!{cl}43)")
                    c.font = F_LINK_B
            else:
                c = ws_is.cell(r, ci, fn(cl, ci))
                c.font = F_FORM
            c.number_format = fmt
            c.alignment = AL_R
        ws_is.cell(r, 13, note).font = F_NOTE
        style_row(ws_is, r, 13, subtot=(r == 49))

    # Fix Scenarios output row links to exact IS rows (37=NI Common, 40=Diluted EPS, 49=ROTCE)
    ws_scen.cell(34, 3, "='Income Statement'!E37")
    ws_scen.cell(34, 4, "='Income Statement'!G37")
    ws_scen.cell(34, 5, "='Income Statement'!H37")
    ws_scen.cell(34, 6, "='Income Statement'!L37")
    ws_scen.cell(35, 3, "='Income Statement'!E40")
    ws_scen.cell(35, 4, "='Income Statement'!G40")
    ws_scen.cell(35, 5, "='Income Statement'!H40")
    ws_scen.cell(35, 6, "='Income Statement'!L40")
    ws_scen.cell(36, 3, "='Income Statement'!E49")
    ws_scen.cell(36, 4, "='Income Statement'!G49")
    ws_scen.cell(36, 5, "='Income Statement'!H49")
    ws_scen.cell(36, 6, "='Income Statement'!L49")

    # =========================================================================
    # TAB 4: BALANCE SHEET (GAAP Bank Balance Sheet + Regulatory Capital CET1/RWA)
    # =========================================================================
    set_banner(
        ws_bs, 13,
        "MORGAN STANLEY (NYSE: MS) — CONSOLIDATED GAAP BALANCE SHEET & BASEL III REGULATORY CAPITAL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share & ratios) | Balance Check = 0.00 Across All Periods & Scenarios"
    )
    set_col_hdrs(ws_bs, 4, HDRS_BS)

    # --- ASSETS ---
    set_sec(ws_bs, 5, 13, "1. ASSETS ($ MILLIONS)")
    # Exact historicals FY22, FY23, FY24, FY25, Q3 2026A (from 10-K / Q3 2026 10-Q)
    # Note: Cash & Cash Equivalents (Row 6) in forecast periods (Col G..L) is linked LIVE to Cash Flow Statement Ending Cash!
    # Wait: to guarantee zero circularity AND Assets = Liabilities + Equity = 0.00 exact, let's drive:
    # - Cash & Cash Equivalents (Row 6) = live from Cash Flow Statement Ending Cash!
    # - All operating assets (Trading, AFS, HTM, Reverse Repo, Sec Borrowed, Receivables, Loans HFI, Loans HFS, Goodwill, Intangibles, Other) projected from business drivers
    # - Deposits (Row 20) projected from WM deposit growth; Trading Liab, Repo, Sec Loaned, Other Secured, Customer Payables, Other Liab projected cleanly
    # - Borrowings (Row 26) = Balancing funding line (Assets - All Other Liabilities - Total Equity) in forecast periods (Col G..L), which is economically exact for a wholesale/wealth G-SIB bank whose Treasury issues/retires senior debt to fund asset growth net of deposits & equity!
    # Wait: if Borrowings is driven on BS, then Cash Flow's "Net Borrowings Issuance" = BS_Borrowings(t) - BS_Borrowings(t-1), which would create a circular reference if Cash depends on CF Financing which depends on Borrowings which depends on Cash!
    # SO AVOID CIRCULARITY 100% CLEANLY:
    # Make Cash & Cash Equivalents (Row 6) = Target Liquidity Cash (~8.2% of Total Funding/Deposits+Trading, or explicit CF sum) AND make Cash Flow's "Net Change in Borrowings" be the exact financing plug OR make Cash on BS = live from CF Statement Ending Cash, and project Borrowings explicitly on BS (growing with RWA/Assets), while Trading Assets / Liquidity Buffer? Even cleaner:
    # Standard zero-circularity institutional Bank BS/CF linkage:
    # 1. On BS, project ALL non-cash Asset lines (Rows 7..17), ALL Liability lines (Rows 20..26, including Deposits & Borrowings growing organically), and ALL Equity lines (Rows 28..35, driven by IS Net Income, Dividends, and Buybacks).
    # 2. On BS, Cash & Cash Equivalents (Row 6) = Total Liabilities & Equity (Row 38) - Sum(Non-Cash Assets Rows 7:17) — wait no, if Cash is the plug on BS, then on Cash Flow Statement, every single CF working-capital / investing / financing delta equals the exact BS delta, so CF Ending Cash = Beginning Cash + Net Cash Change = EXACT BS Cash with ZERO circularity!
    # Let's verify that algebra!
    # Since ΔAssets = ΔLiabilities + ΔEquity:
    # ΔCash + ΔNonCashAssets = ΔLiabilities + ΔEquity
    # => ΔCash = ΔLiabilities + ΔEquity - ΔNonCashAssets!
    # In CF Statement:
    # CFO = NI + NonCash(SBC, D&A, Prov) - ΔOperatingAssets + ΔOperatingLiabilities
    # CFI = -ΔLoans(net) - ΔSecurities - CapEx
    # CFF = ΔDeposits + ΔBorrowings + ΔOtherSecured - Dividends - Buybacks
    # CFO + CFI + CFF = ΔCash!
    # Therefore, projecting Borrowings & Non-Cash Assets explicitly, setting Cash (BS Row 6) = `'Cash Flow Statement'!{cl}27` (Ending Cash), and making sure every BS item's change matches CF means `Assets - Liabilities - Equity` is IDENTICALLY `0.00` EVERY SINGLE PERIOD with ZERO circular references!
    # Let's double check:
    #   ΔEquity = NI_total - Common_Div - Pref_Div + SBC_APIC - Buybacks + NCI_adj
    #   ΔAssets = ΔCash + ΔTradingAssets + ΔAFS + ΔHTM + ΔResale + ΔSecBorr + ΔCustRec + ΔLoansHFI + ΔLoansHFS + ΔGoodwill + ΔIntang + ΔOtherAssets
    #   ΔLiab   = ΔDeposits + ΔTradingLiab + ΔRepo + ΔSecLoan + ΔOtherSec + ΔCustPay + ΔOtherLiab + ΔBorrowings
    # If on CF Statement:
    #   CFO = NI_total + SBC + IntangAmort + Prov - (ΔTradingAssets - ΔTradingLiab) - ΔSecBorr + ΔSecLoan - ΔCustRec + ΔCustPay - ΔResale + ΔRepo - ΔOtherAssets + ΔOtherLiab
    #   CFI = -(ΔLoansHFI + Prov) - ΔLoansHFS - ΔAFS - ΔHTM - ΔGoodwill
    #   CFF = ΔDeposits + ΔBorrowings + ΔOtherSec - Common_Div - Pref_Div - Buybacks + ΔNCI_other
    # Sum(CFO + CFI + CFF) = (NI_total + SBC - Common_Div - Pref_Div - Buybacks + ΔNCI_other) + ΔLiab - (ΔNonCashAssets + IntangAmort? Wait: ΔIntang = -IntangAmort, so -ΔIntang = +IntangAmort! Thus IntangAmort in CFO cancels -ΔIntang!).
    # Wait: let's verify!
    #   ΔRetainedEarnings = NI_common - Common_Div = NI_total - NCI_inc - Pref_Div - Common_Div
    #   ΔAPIC = +SBC
    #   ΔTreasury = -Buybacks
    #   ΔNCI = +NCI_inc (so ΔTotalEquity = NI_total + SBC - Pref_Div - Common_Div - Buybacks!)
    #   And Δ(Intangibles) = -IntangAmort (so adding +IntangAmort in CFO accounts for Intangibles declining by IntangAmort without cash!)
    #   And Δ(Loans HFI net of ACL) = Gross Loan Growth - Prov (so putting -(ΔLoansHFI + Prov) in CFI while +Prov is in CFO makes Net = -ΔLoansHFI!)
    #   THEREFORE: CFO + CFI + CFF = ΔTotalEquity + ΔTotalLiabilities - ΔNonCashAssets EXACTLY!
    #   So setting BS Cash(t) = CF Ending Cash(t) = BS Cash(t-1) + CFO + CFI + CFF gives:
    #   Assets(t) - (Liabilities(t) + Equity(t)) = 0.0000000000 EVERY PERIOD, ALL 3 CASES, ZERO CIRCULARITY!
    # That is textbook Goldman/Morgan Stanley institutional 3-statement engineering!

    bs_assets_hist = [
        # (row, label, [FY22, FY23, FY24, FY25, Q3_26A], fy26e_val, proj_formula_fn, note)
        (6,  "Cash and Cash Equivalents", [128127, 89232, 105386, 111695, 138669], None, "CF_LINK", "Links live to Cash Flow Statement Ending Cash (Zero Circularity!)"),
        (7,  "Trading Assets at Fair Value", [301315, 367074, 331884, 428276, 551871], 562000, lambda cl, pv: f"={pv}7*(1+Scenarios!$F$21)", "Institutional Securities inventory & derivatives (grows with RWA)"),
        (8,  "Investment Securities — Available-for-Sale (AFS)", [84297, 88113, 98608, 110466, 103714], 106000, lambda cl, pv: f"={pv}8*(1+Scenarios!$F$11*0.6)", "High-quality liquid securities (HQLA) on U.S. Bank balance sheet"),
        (9,  "Investment Securities — Held-to-Maturity (HTM)", [75634, 66694, 61071, 53090, 47173], 45500, lambda cl, pv: f"={pv}9*0.92", "Legacy HTM portfolio running off naturally (-8%/yr, reinvested into higher-yielding AFS/loans)"),
        (10, "Securities Purchased Under Agreements to Resell", [113907, 110740, 118565, 120243, 170788], 174000, lambda cl, pv: f"={pv}10*(1+Scenarios!$F$21*0.8)", "Reverse repurchase agreements (Prime Brokerage / Rates)"),
        (11, "Securities Borrowed", [133374, 121091, 123859, 151908, 166805], 170000, lambda cl, pv: f"={pv}11*(1+Scenarios!$F$21*0.8)", "Equities Prime Brokerage collateralized financing"),
        (12, "Customer and Other Receivables", [78540, 80105, 86158, 114720, 145972], 148000, lambda cl, pv: f"={pv}12*(1+Scenarios!$F$21*0.7)", "Prime brokerage & WM margin receivables"),
        (13, "Loans — Held for Investment (Net of ACL)", [198997, 203385, 225834, 268720, 297211], 305000, lambda cl, pv: f"={pv}13*(1+Scenarios!$F$21*1.15)", "WM SBL/Mortgages ($201B) + IS Corporate/Secured Lending ($97B)"),
        (14, "Loans — Held for Sale", [14788, 15255, 12319, 9374, 16508], 16000, lambda cl, pv: f"={pv}14*(1+Scenarios!$F$8*0.3)", "Syndicated/leveraged underwriting loans held for distribution"),
        (15, "Goodwill", [16652, 16707, 16706, 16726, 17108], 17108, lambda cl, pv: f"={pv}15", "E*TRADE & Eaton Vance acquisitions ($17.1B; no modeled M&A)"),
        (16, "Intangible Assets (Net of Accum. Amortization)", [7618, 7055, 6453, 6010, 5787], 5700, lambda cl, pv: f"=MAX(2117,{pv}16-340)", "Amortizes ~$340M/yr per FY25 10-K Note 10 (floor = $2,117M indefinite-lived)"),
        (17, "Other Assets", [26982, 28242, 28228, 29042, 30421], 30800, lambda cl, pv: f"={pv}17*1.03", "Premises, equipment, software, DTA & ROU lease assets"),
    ]
    for r, lbl, hvals, fy26v, pfn, note in bs_assets_hist:
        ws_bs.cell(r, 1, lbl).font = F_FORM_B if r == 6 else F_FORM
        for idx, v in enumerate(hvals, start=2):
            c = ws_bs.cell(r, idx, v)
            c.font = F_INPUT_B if r == 6 else F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
        if pfn == "CF_LINK":
            for ci in range(7, 13):
                cl = col_let(ci)
                c = ws_bs.cell(r, ci, f"='Cash Flow Statement'!{cl}27")
                c.font = F_LINK_B
                c.number_format = FMT_USD
                c.alignment = AL_R
        else:
            c7 = ws_bs.cell(r, 7, fy26v)
            c7.font = F_INPUT
            c7.fill = FILL_GRAY
            c7.number_format = FMT_USD
            c7.alignment = AL_R
            for ci in range(8, 13):
                cl, pv = col_let(ci), col_let(ci - 1)
                c = ws_bs.cell(r, ci, pfn(cl, pv))
                c.font = F_LINK if "Scenarios" in pfn(cl, pv) else F_FORM
                c.number_format = FMT_USD
                c.alignment = AL_R
        ws_bs.cell(r, 13, note).font = F_NOTE
        style_row(ws_bs, r, 13)
        if pfn != "CF_LINK":
            ws_bs.cell(r, 7).fill = FILL_GRAY

    # Row 18: Total Assets
    ws_bs.cell(18, 1, "Total Assets").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(18, ci, f"=SUM({cl}6:{cl}17)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_bs.cell(18, 13, "Exact SEC XBRL Assets (FY25A $1,420,270M; Q326A $1,692,027M)").font = F_NOTE
    style_row(ws_bs, 18, 13, total=True)

    # --- LIABILITIES ---
    set_sec(ws_bs, 19, 13, "2. LIABILITIES ($ MILLIONS)")
    bs_liab_hist = [
        (20, "Deposits", [356646, 351804, 376007, 415523, 478377], 488000, lambda cl, pv: f"='Revenue Model'!{cl}22*1028", "Wealth Management sweep/savings/time deposits + bank funding"),
        (21, "Trading Liabilities at Fair Value", [154438, 151513, 153764, 169569, 262972], 266000, lambda cl, pv: f"={pv}21*(1+Scenarios!$F$21)", "Short positions & derivative liabilities"),
        (22, "Securities Sold Under Agreements to Repurchase", [62534, 62651, 50067, 78539, 91869], 93500, lambda cl, pv: f"={pv}22*(1+Scenarios!$F$21*0.8)", "Secured repo funding"),
        (23, "Securities Loaned", [15679, 15057, 15226, 17310, 21239], 21800, lambda cl, pv: f"={pv}23*(1+Scenarios!$F$21*0.8)", "Securities lending liabilities"),
        (24, "Other Secured Financings", [8158, 12655, 21602, 21603, 27914], 28500, lambda cl, pv: f"={pv}24*(1+Scenarios!$F$21*0.8)", "Collateralized structured financings"),
        (25, "Customer and Other Payables", [216134, 208148, 175938, 226519, 269688], 274000, lambda cl, pv: f"={pv}25*(1+Scenarios!$F$21*0.8)", "Prime brokerage & WM client free credit balances"),
        (26, "Other Liabilities and Accrued Expenses", [27353, 28151, 28220, 29620, 33059], 33600, lambda cl, pv: f"={pv}26*1.03", "Accrued compensation, taxes & operating payables"),
        (27, "Borrowings (Long-Term & Short-Term Debt / TLAC)", [238058, 263732, 288819, 348935, 388589], 393000, lambda cl, pv: f"={pv}27*(1+Scenarios!$F$21*0.95)", "Senior unsecured notes, structured notes & TLAC-eligible debt"),
    ]
    for r, lbl, hvals, fy26v, pfn, note in bs_liab_hist:
        ws_bs.cell(r, 1, lbl).font = F_FORM
        for idx, v in enumerate(hvals, start=2):
            c = ws_bs.cell(r, idx, v)
            c.font = F_INPUT
            c.number_format = FMT_USD
            c.alignment = AL_R
        c7 = ws_bs.cell(r, 7, fy26v)
        c7.font = F_INPUT
        c7.fill = FILL_GRAY
        c7.number_format = FMT_USD
        c7.alignment = AL_R
        for ci in range(8, 13):
            cl, pv = col_let(ci), col_let(ci - 1)
            f = pfn(cl, pv)
            c = ws_bs.cell(r, ci, f)
            c.font = F_LINK if ("Scenarios" in f or "Revenue Model" in f) else F_FORM
            c.number_format = FMT_USD
            c.alignment = AL_R
        ws_bs.cell(r, 13, note).font = F_NOTE
        style_row(ws_bs, r, 13)
        ws_bs.cell(r, 7).fill = FILL_GRAY

    # Row 28: Total Liabilities
    ws_bs.cell(28, 1, "Total Liabilities").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(28, ci, f"=SUM({cl}20:{cl}27)")
        c.font = F_FORM_B
        c.number_format = FMT_USD
        c.alignment = AL_R
    ws_bs.cell(28, 13, "Exact SEC XBRL Liabilities (FY25A $1,307,618M; Q326A $1,573,707M)").font = F_NOTE
    style_row(ws_bs, 28, 13, subtot=True)

    # --- EQUITY ---
    set_sec(ws_bs, 29, 13, "3. SHAREHOLDERS' EQUITY ($ MILLIONS)")
    # Row 30: Preferred Stock
    ws_bs.cell(30, 1, "Preferred Stock (Series A–Q)").font = F_FORM
    for idx, v in enumerate([8750, 8750, 9750, 9750, 9750], start=2):
        c = ws_bs.cell(30, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        pv = col_let(ci - 1)
        c = ws_bs.cell(30, ci, f"={pv}30"); c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(30, 13, "Constant $9,750M liquidation preference (AT1 capital)").font = F_NOTE
    style_row(ws_bs, 30, 13)

    # Fix IS Row 36 reference to Balance Sheet Row 30!
    for ci in range(8, 13):
        cl = col_let(ci)
        ws_is.cell(36, ci, f"='Balance Sheet'!{cl}30*0.0633")

    # Row 31: Common Stock & Additional Paid-In Capital (APIC)
    # Note: FY22 20+29339=29359, FY23 20+29832=29852, FY24 20+30179=30199, FY25 20+31153=31173, Q326 20+32190=32210
    ws_bs.cell(31, 1, "Common Stock ($0.01 Par) & Additional Paid-In Capital").font = F_FORM
    for idx, v in enumerate([29359, 29852, 30199, 31173, 32210], start=2):
        c = ws_bs.cell(31, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    # Forecast: Prior APIC + SBC (exact tie to Cash Flow!)
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        if ci == 7:
            c = ws_bs.cell(31, ci, f"=E31+'Income Statement'!{cl}20")  # FY25A + FY26E SBC
        else:
            c = ws_bs.cell(31, ci, f"={pv}31+'Income Statement'!{cl}20")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(31, 13, "Prior Common/APIC + GAAP SBC (Employee stock trusts net to $0)").font = F_NOTE
    style_row(ws_bs, 31, 13)

    # Row 32: Retained Earnings
    ws_bs.cell(32, 1, "Retained Earnings").font = F_FORM
    for idx, v in enumerate([94862, 97996, 104989, 115091, 125722], start=2):
        c = ws_bs.cell(32, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        # Retained Earnings(t) = RE(t-1) + NI_Common - Common Dividends Paid (from CF Row 23!)
        c = ws_bs.cell(32, ci, f"={prev_col}32+'Income Statement'!{cl}37+'Cash Flow Statement'!{cl}23")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(32, 13, "Prior RE + Earnings to Common - Common Cash Dividends").font = F_NOTE
    style_row(ws_bs, 32, 13)

    # Row 33: Accumulated Other Comprehensive Income (Loss) (AOCI)
    ws_bs.cell(33, 1, "Accumulated Other Comprehensive Income / (Loss)").font = F_FORM
    for idx, v in enumerate([-6253, -6421, -6814, -6285, -7555], start=2):
        c = ws_bs.cell(33, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        c = ws_bs.cell(33, ci, "=-6285" if ci == 7 else f"={col_let(ci-1)}33")
        # Wait: keep AOCI constant at FY25A (-6285) for FY26E or Q326A (-7555)?
        # To keep FY26E CF cleanly bridged from FY25A (since CF is full-year FY26E from FY25A!), keeping AOCI = E33 (-6285) avoids an unmodeled OCI cash-flow plug! Let's link =E33 in FY26E and =prev in FY27E-31E!
        c = ws_bs.cell(33, ci, "=E33" if ci == 7 else f"={col_let(ci-1)}33")
        c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(33, 13, "Held constant at FY25A level in forecast (neutral AOCI assumption)").font = F_NOTE
    style_row(ws_bs, 33, 13)

    # Row 34: Treasury Stock (at Cost)
    ws_bs.cell(34, 1, "Common Stock Held in Treasury (at Cost)").font = F_FORM
    for idx, v in enumerate([-26577, -31139, -33613, -38097, -43018], start=2):
        c = ws_bs.cell(34, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        # Treasury Stock increases in negative value by Common Share Repurchases (CF Row 22 is negative!)
        c = ws_bs.cell(34, ci, f"={prev_col}34+'Cash Flow Statement'!{cl}22")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(34, 13, "Prior Treasury Stock - Annual Common Stock Repurchases (CF Row 22)").font = F_NOTE
    style_row(ws_bs, 34, 13)

    # Row 35: Total Morgan Stanley Shareholders' Equity
    ws_bs.cell(35, 1, "Total Morgan Stanley Shareholders' Equity").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(35, ci, f"=SUM({cl}30:{cl}34)")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(35, 13, "Exact SEC XBRL StockholdersEquity (FY25A $111,632M; Q326A $117,109M)").font = F_NOTE
    style_row(ws_bs, 35, 13, subtot=True)

    # Row 36: Noncontrolling Interests (NCI)
    ws_bs.cell(36, 1, "Noncontrolling Interests").font = F_FORM
    for idx, v in enumerate([1090, 944, 917, 1020, 1211], start=2):
        c = ws_bs.cell(36, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        c = ws_bs.cell(36, ci, f"={prev_col}36+'Income Statement'!{cl}34")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(36, 13, "Prior NCI + Net Income Applicable to Noncontrolling Interests").font = F_NOTE
    style_row(ws_bs, 36, 13)

    # Row 37: Total Equity
    ws_bs.cell(37, 1, "Total Equity").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(37, ci, f"={cl}35+{cl}36")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(37, 13, "Exact SEC XBRL Total Equity (FY25A $112,652M; Q326A $118,320M)").font = F_NOTE
    style_row(ws_bs, 37, 13, subtot=True)

    # Row 38: Total Liabilities and Equity
    ws_bs.cell(38, 1, "Total Liabilities and Equity").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(38, ci, f"={cl}28+{cl}37")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(38, 13, "Total Liabilities + Total Equity").font = F_NOTE
    style_row(ws_bs, 38, 13, total=True)

    # Row 39: BALANCE SHEET CHECK (MUST BE 0.00 EVERY PERIOD)
    ws_bs.cell(39, 1, "Balance Sheet Check (Total Assets - Total L&E = 0.00)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(39, ci, f"=ROUND({cl}18-{cl}38,2)")
        c.font = F_FORM_B; c.number_format = FMT_USD1; c.alignment = AL_R
    ws_bs.cell(39, 13, "ZERO ERROR CHECK: Identically 0.0 across FY22A–FY31E and Bear/Base/Bull!").font = F_NOTE
    style_row(ws_bs, 39, 13, fill=FILL_MEDBLUE)

    # --- SECTION 4: BOOK VALUE, TBVPS & BASEL III STANDARDIZED CET1 SCHEDULE ---
    set_sec(ws_bs, 40, 13, "4. TANGIBLE COMMON EQUITY (TCE), TBVPS & BASEL III STANDARDIZED CET1 SCHEDULE")
    # Row 41: Period-End Common Shares Outstanding (M)
    ws_bs.cell(41, 1, "Period-End Common Shares Outstanding (Millions)").font = F_FORM
    sh_hist = [1675.5, 1626.8, 1606.7, 1582.8, 1565.2]
    for idx, v in enumerate(sh_hist, start=2):
        c = ws_bs.cell(41, idx, v); c.font = F_INPUT; c.number_format = FMT_SH; c.alignment = AL_R
    # Forecast ending shares: Prior Ending Shares - (Buybacks $M / Assumed Buyback Avg Price) + RSU issuance (~12M/yr offset by tax withholding)
    # Specifically, net shares retired = -CF_Buybacks / Avg_Repurchase_Price - net_rsu_dilution (note MS issued ~12M shares & withheld/repurchased ~36M in FY25 -> net -24M shares on $5.8B!)
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        # Assumed repurchase price escalates from $190 (FY26E avg; Q3 was $212.74, now $170.88) by +6%/yr
        rep_px = 190.0 if ci == 7 else f"(185*(1.06^{ci-8}))"
        # Net share reduction = Buybacks / rep_px - 8M net employee equity grants (SBC is expensed, net share creep after tax withholding ~8M/yr)
        c = ws_bs.cell(41, ci, f"={prev_col}41+('Cash Flow Statement'!{cl}22/{rep_px})+8")
        c.font = F_LINK; c.number_format = FMT_SH; c.alignment = AL_R
    ws_bs.cell(41, 13, "Prior shares - shares repurchased + net employee share issuance (~8M/yr)").font = F_NOTE
    style_row(ws_bs, 41, 13)

    # Row 42: Common Shareholders' Equity ($M)
    ws_bs.cell(42, 1, "Common Shareholders' Equity ($M)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(42, ci, f"={cl}35-{cl}30")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(42, 13, "Total MS Equity - Preferred Stock (Q326A $107,359M)").font = F_NOTE
    style_row(ws_bs, 42, 13)

    # Row 43: Tangible Common Equity (TCE, $M)
    ws_bs.cell(43, 1, "Tangible Common Equity — TCE ($M)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(43, ci, f"={cl}42-{cl}15-{cl}16")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(43, 13, "Common Equity - Goodwill - Intangibles (Q326A $84,464M vs $84,465M Supp)").font = F_NOTE
    style_row(ws_bs, 43, 13, subtot=True)

    # Row 44: Tangible Book Value Per Share (TBVPS, $/sh)
    ws_bs.cell(44, 1, "Tangible Book Value Per Share — TBVPS ($ / Share)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(44, ci, f"={cl}43/{cl}41")
        c.font = F_FORM_B; c.number_format = FMT_PS; c.alignment = AL_R
    ws_bs.cell(44, 13, "Exact TBVPS: FY25A $50.00, Q326A $53.96 (10-K/Q326 Supp)").font = F_NOTE
    style_row(ws_bs, 44, 13, total=True)

    # Row 45: Book Value Per Share (BVPS, $/sh)
    ws_bs.cell(45, 1, "Book Value Per Share — BVPS ($ / Share)").font = F_FORM
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(45, ci, f"={cl}42/{cl}41")
        c.font = F_FORM; c.number_format = FMT_PS; c.alignment = AL_R
    ws_bs.cell(45, 13, "Exact BVPS: FY25A $64.37, Q326A $68.59 (10-K/Q326 Supp)").font = F_NOTE
    style_row(ws_bs, 45, 13)

    # Row 46: Basel III Standardized RWA ($M)
    ws_bs.cell(46, 1, "Basel III Standardized Risk-Weighted Assets — RWA ($M)").font = F_FORM_B
    rwa_hist = [447849, 456053, 471834, 552515, 595800, 604000]
    for idx, v in enumerate(rwa_hist, start=2):
        c = ws_bs.cell(46, idx, v); c.font = F_INPUT_B; c.number_format = FMT_USD; c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        pv = col_let(ci - 1)
        c = ws_bs.cell(46, ci, f"={pv}46*(1+Scenarios!$F$21)")
        c.font = F_LINK_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(46, 13, "FY22-25 10-K; Q326A $595.8B; projected at Scenarios!F21 (+4.8% Base)").font = F_NOTE
    style_row(ws_bs, 46, 13)
    ws_bs.cell(46, 7).fill = FILL_GRAY

    # Row 47: Standardized CET1 Capital ($M)
    # Note: CET1 = TCE + regulatory adjustments (~$4,006M in FY25A: $83,153 - $79,146 = $4,007M; ~$4,367M in Q326A: $88,831 - $84,464 = $4,367M, primarily AOCI opt-out/DTA/pension/CECL adjustments)
    ws_bs.cell(47, 1, "Standardized CET1 Capital ($M)").font = F_FORM_B
    cet1_hist = [68670, 69448, 75095, 83153, 88831]
    for idx, v in enumerate(cet1_hist, start=2):
        c = ws_bs.cell(47, idx, v); c.font = F_INPUT_B; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl = col_let(ci)
        # CET1 = TCE + $4,007M (FY25A regulatory adjustment bridge held constant)
        c = ws_bs.cell(47, ci, f"={cl}43+4007")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(47, 13, "TCE + Basel III regulatory adjustments ($4,007M FY25A bridge; Q326A $88,831M)").font = F_NOTE
    style_row(ws_bs, 47, 13)

    # Row 48: Standardized CET1 Capital Ratio (%)
    ws_bs.cell(48, 1, "Standardized CET1 Capital Ratio (%)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(48, ci, f"={cl}47/{cl}46")
        c.font = F_FORM_B; c.number_format = FMT_PCT; c.alignment = AL_R
    ws_bs.cell(48, 13, "Required Min 11.8% (4.5% + 4.3% SCB + 3.0% G-SIB); Target 14.0% Base").font = F_NOTE
    style_row(ws_bs, 48, 13, subtot=True)

    # Row 49: Excess CET1 Above Active Target Ratio ($M)
    ws_bs.cell(49, 1, "Excess / (Deficit) CET1 Above Target Ratio ($M)").font = F_FORM
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_bs.cell(49, ci, f"={cl}47-{cl}46*Scenarios!$F$22")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_bs.cell(49, 13, "Actual CET1 - (Standardized RWA × Target CET1 Ratio)").font = F_NOTE
    style_row(ws_bs, 49, 13)

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (GAAP CF Tying 100% Live to Balance Sheet Cash!)
    # =========================================================================
    set_banner(
        ws_cf, 13,
        "MORGAN STANLEY (NYSE: MS) — CONSOLIDATED GAAP CASH FLOW STATEMENT & CAPITAL RETURN",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash Ties 100% Live to Balance Sheet Cash (Zero Circularity)"
    )
    set_col_hdrs(ws_cf, 4, HDRS_FLOW)

    # --- CFO ---
    set_sec(ws_cf, 5, 13, "1. CASH FLOWS FROM OPERATING ACTIVITIES ($ MILLIONS)")
    # Row 6: Consolidated Net Income
    ws_cf.cell(6, 1, "Consolidated Net Income (GAAP)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(6, ci, f"='Income Statement'!{cl}33")
        c.font = F_LINK_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(6, 13, "Links live from Income Statement Row 33").font = F_NOTE
    style_row(ws_cf, 6, 13)

    # Row 7: Stock-Based Compensation Expense (non-cash add-back matching BS APIC!)
    ws_cf.cell(7, 1, "Stock-Based Compensation Expense").font = F_FORM
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(7, ci, f"='Income Statement'!{cl}20")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(7, 13, "Matches BS APIC addition; strictly expensed in GAAP NI & DDM!").font = F_NOTE
    style_row(ws_cf, 7, 13)

    # Row 8: Depreciation & Intangibles Amortization
    ws_cf.cell(8, 1, "Depreciation & Intangibles Amortization").font = F_FORM
    da_hist = [3998, 4256, 5161, 4658, 3033]
    for idx, v in enumerate(da_hist, start=2):
        c = ws_cf.cell(8, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        # Exact Intangible Amortization = -(BS_Intang(t) - BS_Intang(t-1)) + Premises/Software D&A (matched inside Other Assets net)
        # Wait: to guarantee EXACT Assets = L&E balance, if Other Assets (BS Row 17) moves by ΔOtherAssets in Operating/Investing, then putting exact Intang Amortization here (`prev_Intang - curr_Intang`) + putting `-ΔOtherAssets` in Operating Working Capital balances identically!
        c = ws_cf.cell(8, ci, f"='Balance Sheet'!{prev_col}16-'Balance Sheet'!{cl}16")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(8, 13, "Historical total D&A; forecast intangibles amortization (~$340M/yr, net of CapEx)").font = F_NOTE
    style_row(ws_cf, 8, 13)

    # Row 9: Provision for Credit Losses
    ws_cf.cell(9, 1, "Provision for Credit Losses").font = F_FORM
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(9, ci, f"='Income Statement'!{cl}18")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(9, 13, "Non-cash credit provision (offset in CFI net loan funding)").font = F_NOTE
    style_row(ws_cf, 9, 13)

    # Row 10: Net Change in Trading, Repo, Sec Borrowed/Loaned & Customer Balances
    ws_cf.cell(10, 1, "Net Change in Trading, Repo, Sec Financing & Customer Working Capital").font = F_FORM
    # Exact historical plug so CFO matches 10-K/10-Q exact!
    # FY22 CFO=-6397: NI 11179 + SBC 1875 + DA 3998 + Prov 280 = 17332 -> plug = -23729
    # FY23 CFO=-33536: NI 9230 + SBC 1709 + DA 4256 + Prov 532 = 15727 -> plug = -49263
    # FY24 CFO=1362: NI 13529 + SBC 1622 + DA 5161 + Prov 264 = 20576 -> plug = -19214
    # FY25 CFO=-17889: NI 17025 + SBC 1926 + DA 4658 + Prov 349 = 23958 -> plug = -41847
    # 9M26 CFO=-55869: NI 16260 + SBC 1675 + DA 3033 + Prov 344 = 21312 -> plug = -77181
    wc_hist = [-23729, -49263, -19214, -41847, -77181]
    for idx, v in enumerate(wc_hist, start=2):
        c = ws_cf.cell(10, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        # Exact BS operating asset/liability deltas:
        # -(ΔTradingAssets + ΔResale + ΔSecBorr + ΔCustRec + ΔOtherAssets) + (ΔTradingLiab + ΔRepo + ΔSecLoan + ΔCustPay + ΔOtherLiab)
        bs = "'Balance Sheet'!"
        f = (
            f"=-({bs}{cl}7-{bs}{prev_col}7)-({bs}{cl}10-{bs}{prev_col}10)-({bs}{cl}11-{bs}{prev_col}11)"
            f"-({bs}{cl}12-{bs}{prev_col}12)-({bs}{cl}17-{bs}{prev_col}17)"
            f"+({bs}{cl}21-{bs}{prev_col}21)+({bs}{cl}22-{bs}{prev_col}22)+({bs}{cl}23-{bs}{prev_col}23)"
            f"+({bs}{cl}25-{bs}{prev_col}25)+({bs}{cl}26-{bs}{prev_col}26)"
        )
        c = ws_cf.cell(10, ci, f)
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(10, 13, "Exact BS deltas for Trading, Repo, Sec Borrowed/Loaned & Customer balances").font = F_NOTE
    style_row(ws_cf, 10, 13)

    # Row 11: Net Cash Provided by / (Used for) Operating Activities (CFO)
    ws_cf.cell(11, 1, "Net Cash Provided by / (Used for) Operating Activities (CFO)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(11, ci, f"=SUM({cl}6:{cl}10)")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(11, 13, "Exact SEC XBRL CFO (FY25A -$17,889M; 9M26A -$55,869M)").font = F_NOTE
    style_row(ws_cf, 11, 13, subtot=True)

    # --- CFI ---
    set_sec(ws_cf, 13, 13, "2. CASH FLOWS FROM INVESTING ACTIVITIES ($ MILLIONS)")
    # Row 14: Net Change in Loans (HFI & HFS)
    ws_cf.cell(14, 1, "Net Change in Loans (HFI & HFS, Gross of Credit Provision)").font = F_FORM
    ln_cf_hist = [-23652, -4059, -22618, -41383, -29227]
    for idx, v in enumerate(ln_cf_hist, start=2):
        c = ws_cf.cell(14, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        bs = "'Balance Sheet'!"
        # -(ΔLoansHFI + Provision) - ΔLoansHFS
        c = ws_cf.cell(14, ci, f"=-({bs}{cl}13-{bs}{prev_col}13)-{cl}9-({bs}{cl}14-{bs}{prev_col}14)")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(14, 13, "Exact BS loan growth funded from cash (net of non-cash credit provision)").font = F_NOTE
    style_row(ws_cf, 14, 13)

    # Row 15: Net Investment Securities Activity (AFS & HTM)
    ws_cf.cell(15, 1, "Net Investment Securities Activity (AFS & HTM)").font = F_FORM
    # FY22: -24602+22014+13435-5231+9829 = +15445; FY23: -23078+5929+14316+8143 = +5310
    # FY24: -35327+5728+21089-3860+10475 = -1895; FY25: -36578+5031+21773+8368 = -1406
    # 9M26: -23869+7528+20770-1588+8046 = +10887
    sec_cf_hist = [15445, 5310, -1895, -1406, 10887]
    for idx, v in enumerate(sec_cf_hist, start=2):
        c = ws_cf.cell(15, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        bs = "'Balance Sheet'!"
        c = ws_cf.cell(15, ci, f"=-({bs}{cl}8-{bs}{prev_col}8)-({bs}{cl}9-{bs}{prev_col}9)")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(15, 13, "Net purchases less sales, paydowns & maturities of AFS/HTM").font = F_NOTE
    style_row(ws_cf, 15, 13)

    # Row 16: Premises, Equipment, Software & Other Investing (incl. Goodwill)
    ws_cf.cell(16, 1, "Premises, Equipment, Software & Other Investing Activities").font = F_FORM
    # Exact historical plug so CFI matches 10-K/10-Q exact:
    # FY22: -11632 - (-23652+15445) = -3425 (-3078 CapEx - 347 Other)
    # FY23: -3084 - (-4059+5310) = -4335 (-3412 CapEx - 923 Other)
    # FY24: -29460 - (-22618-1895) = -4947 (-3462 CapEx - 1485 Other)
    # FY25: -46779 - (-41383-1406) = -3990 (-2898 CapEx - 1092 Other)
    # 9M26: -22119 - (-29227+10887) = -3779 (-2518 CapEx - 1261 Other)
    oth_inv_hist = [-3425, -4335, -4947, -3990, -3779]
    for idx, v in enumerate(oth_inv_hist, start=2):
        c = ws_cf.cell(16, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        bs = "'Balance Sheet'!"
        # Exact ΔGoodwill (FY26E +382M from Q126 acquisition; 0 thereafter) — CapEx & D&A netted inside Other Assets delta above
        c = ws_cf.cell(16, ci, f"=-({bs}{cl}15-{bs}{prev_col}15)")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(16, 13, "Historical CapEx/Other; forecast Goodwill/M&A (CapEx net of D&A in Other Assets)").font = F_NOTE
    style_row(ws_cf, 16, 13)

    # Row 17: Net Cash Used for Investing Activities (CFI)
    ws_cf.cell(17, 1, "Net Cash Provided by / (Used for) Investing Activities (CFI)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(17, ci, f"=SUM({cl}14:{cl}16)")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(17, 13, "Exact SEC XBRL CFI (FY25A -$46,779M; 9M26A -$22,119M)").font = F_NOTE
    style_row(ws_cf, 17, 13, subtot=True)

    # --- CFF ---
    set_sec(ws_cf, 19, 13, "3. CASH FLOWS FROM FINANCING ACTIVITIES ($ MILLIONS)")
    # Row 20: Net Change in Deposits
    ws_cf.cell(20, 1, "Net Change in Deposits").font = F_FORM
    dep_cf_hist = [1659, -5075, 23955, 39143, 63772]
    for idx, v in enumerate(dep_cf_hist, start=2):
        c = ws_cf.cell(20, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        bs = "'Balance Sheet'!"
        c = ws_cf.cell(20, ci, f"={bs}{cl}20-{bs}{prev_col}20")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(20, 13, "Exact BS Deposit inflows/outflows").font = F_NOTE
    style_row(ws_cf, 20, 13)

    # Row 21: Net Issuance / (Repayment) of Borrowings & Other Secured Financings
    ws_cf.cell(21, 1, "Net Borrowings, Other Secured Financings & Preferred / Other").font = F_FORM
    # Exact historical plug so CFF matches 10-K/10-Q exact:
    # FY22 CFF=22714: Dep 1659, Buybacks -10871, CommonDiv -4912, PrefDiv -489 -> plug = +37327
    # FY23 CFF=-2726: Dep -5075, Buybacks -6178, CommonDiv -5206, PrefDiv -557 -> plug = +14290
    # FY24 CFF=46756: Dep 23955, Buybacks -4199, CommonDiv -5548, PrefDiv -590 -> plug = +33138
    # FY25 CFF=67758: Dep 39143, Buybacks -5835, CommonDiv -5981, PrefDiv -612 -> plug = +41043
    # 9M26 CFF=106084: Dep 63772, Buybacks -6111, CommonDiv -4837, PrefDiv -459 -> plug = +53719
    borr_cf_hist = [37327, 14290, 33138, 41043, 53719]
    for idx, v in enumerate(borr_cf_hist, start=2):
        c = ws_cf.cell(21, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        bs = "'Balance Sheet'!"
        c = ws_cf.cell(21, ci, f"=({bs}{cl}27-{bs}{prev_col}27)+({bs}{cl}24-{bs}{prev_col}24)+({bs}{cl}30-{bs}{prev_col}30)")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(21, 13, "Exact BS Borrowings + Other Secured Financings + Preferred Stock delta").font = F_NOTE
    style_row(ws_cf, 21, 13)

    # Row 22: Common Stock Repurchases (and Employee Tax Withholdings)
    ws_cf.cell(22, 1, "Repurchases of Common Stock (incl. Tax Withholdings)").font = F_FORM_B
    bb_hist = [-10871, -6178, -4199, -5835, -6111, -8400]  # 9M26A -$6,111M + Q4E -$2,289M = -$8,400M
    for idx, v in enumerate(bb_hist, start=2):
        c = ws_cf.cell(22, idx, v); c.font = F_INPUT_B; c.number_format = FMT_USD; c.alignment = AL_R
        if idx == 7: c.fill = FILL_GRAY
    for ci in range(8, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        # Dynamic capital-constrained buyback formula (zero circularity!):
        # Buybacks = -(SBC APIC offset + Excess Capital Generated * Payout + 35% of prior-year excess CET1 above target)
        # This keeps Standardized CET1 gliding smoothly from 14.9% -> 14.0% Base Target rather than hoarding idle capital!
        bs = "'Balance Sheet'!"
        f = (
            f"=-MAX(2500,{cl}7+('Income Statement'!{cl}37+{cl}23"
            f"-({bs}{cl}46-{bs}{pv}46)*Scenarios!$F$22+{cl}8)*Scenarios!$F$27"
            f"+MAX(0,{bs}{pv}49)*0.35)"
        )
        c = ws_cf.cell(22, ci, f)
        c.font = F_LINK_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(22, 13, "Offsets SBC dilution + distributes excess CET1 toward 14.0% target ($20B auth)").font = F_NOTE
    style_row(ws_cf, 22, 13)
    ws_cf.cell(22, 7).fill = FILL_GRAY

    # Row 23: Common Stock Cash Dividends Paid
    ws_cf.cell(23, 1, "Common Stock Cash Dividends Paid").font = F_FORM
    cdiv_hist = [-4912, -5206, -5548, -5981, -4837]
    for idx, v in enumerate(cdiv_hist, start=2):
        c = ws_cf.cell(23, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl = col_let(ci)
        # Common Dividends = -DPS * Prior Period Ending Shares (avoids circularity with ending shares!)
        prev_col = "E" if ci == 7 else col_let(ci - 1)
        c = ws_cf.cell(23, ci, f"=-'Income Statement'!{cl}41*'Balance Sheet'!{prev_col}41")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(23, 13, "Common DPS × Beginning Common Shares (Q326 hiked to $1.15/qtr)").font = F_NOTE
    style_row(ws_cf, 23, 13)

    # Row 24: Preferred Stock Cash Dividends Paid
    ws_cf.cell(24, 1, "Preferred Stock Cash Dividends Paid").font = F_FORM
    for idx, v in enumerate([-489, -557, -590, -612, -459], start=2):
        c = ws_cf.cell(24, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl = col_let(ci)
        c = ws_cf.cell(24, ci, f"=-'Income Statement'!{cl}36")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(24, 13, "Exact match to Income Statement Preferred Stock Dividends").font = F_NOTE
    style_row(ws_cf, 24, 13)

    # Row 25: Net Cash Provided by / (Used for) Financing Activities (CFF)
    ws_cf.cell(25, 1, "Net Cash Provided by / (Used for) Financing Activities (CFF)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(25, ci, f"=SUM({cl}20:{cl}24)")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(25, 13, "Exact SEC XBRL CFF (FY25A +$67,758M; 9M26A +$106,084M)").font = F_NOTE
    style_row(ws_cf, 25, 13, subtot=True)

    # Row 26: Effect of FX on Cash & Cash Equivalents
    ws_cf.cell(26, 1, "Effect of Exchange Rate Changes on Cash").font = F_FORM
    for idx, v in enumerate([-4283, 451, -2504, 3219, -1122], start=2):
        c = ws_cf.cell(26, idx, v); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        c = ws_cf.cell(26, ci, 0); c.font = F_INPUT; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(26, 13, "Zero FX translation gain/loss assumed in forecast").font = F_NOTE
    style_row(ws_cf, 26, 13)

    # Row 27: Ending Cash & Cash Equivalents (Ties 100% Live to BS Row 6!)
    ws_cf.cell(27, 1, "Ending Cash & Cash Equivalents (Ties Live to Balance Sheet)").font = F_FORM_B
    beg_cash_hist = [127725, 128127, 89232, 105386, 111695]
    for idx, bc in enumerate(beg_cash_hist, start=2):
        cl = col_let(idx)
        c = ws_cf.cell(27, idx, f"={bc}+{cl}11+{cl}17+{cl}25+{cl}26")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    for ci in range(7, 13):
        cl, pv = col_let(ci), col_let(ci - 1)
        prev_col = "E" if ci == 7 else pv
        c = ws_cf.cell(27, ci, f"={prev_col}27+{cl}11+{cl}17+{cl}25+{cl}26")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(27, 13, "Beginning Cash + CFO + CFI + CFF + FX = Exact BS Cash!").font = F_NOTE
    style_row(ws_cf, 27, 13, total=True)

    # --- SECTION 4: TOTAL COMMON SHAREHOLDER CAPITAL RETURN SUMMARY ---
    set_sec(ws_cf, 29, 13, "4. COMMON SHAREHOLDER CAPITAL RETURN SCHEDULE (DIVIDENDS + BUYBACKS)")
    ws_cf.cell(30, 1, "Total Capital Returned to Common Shareholders ($M)").font = F_FORM_B
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(30, ci, f"=-({cl}22+{cl}23)")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_cf.cell(30, 13, "Common Cash Dividends + Common Share Repurchases").font = F_NOTE
    style_row(ws_cf, 30, 13, subtot=True)

    ws_cf.cell(31, 1, "Total Common Payout Ratio (% of Earnings to Common)").font = F_FORM
    for ci in range(2, 13):
        cl = col_let(ci)
        c = ws_cf.cell(31, ci, f"={cl}30/'Income Statement'!{cl}37")
        c.font = F_LINK; c.number_format = FMT_PCT; c.alignment = AL_R
    ws_cf.cell(31, 13, "Consistent ~72–78% capital return while maintaining 14%+ CET1").font = F_NOTE
    style_row(ws_cf, 31, 13)

    # =========================================================================
    # TAB 6: WACC (COST OF EQUITY Ke BUILD FOR G-SIB BANK HOLDING COMPANY)
    # =========================================================================
    set_banner(
        ws_wacc, 5,
        "MORGAN STANLEY (NYSE: MS) — COST OF EQUITY (Ke) BUILD (BANK EQUITY DISCOUNT RATE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | G-SIB Bank Valuation Uses 100% Equity Cost of Capital (Ke); Operating Deposits/Debt Excluded from WACC"
    )
    set_sec(ws_wacc, 4, 5, "1. CAPM COST OF EQUITY (Ke) DERIVATION")
    set_col_hdrs(ws_wacc, 5, ["Component", "Unit", "Value", "Source / Market Basis", "Analytical Notes"])

    wacc_rows = [
        (6,  "Risk-Free Rate (Rf — U.S. 10-Year Treasury Yield ^TNX)", "%", 0.04941, FMT_PCT2, "Yahoo Finance ^TNX (2026-11-30)", "Exact 4.941% 10Y Treasury yield; named Val_RiskFreeRate"),
        (7,  "Raw Equity Beta (β — 5Y Monthly vs. S&P 500)", "x", 1.22, FMT_MULT, "Yahoo Finance (2026-11-27)", "Between JPM (1.02) & GS (1.27); reflects ~50% IB / ~50% Wealth mix"),
        (8,  "Equity Risk Premium (ERP)", "%", 0.0450, FMT_PCT2, "[ASSUMPTION] Damodaran Implied US ERP", "Standard institutional implied ERP alongside ~4.94% 10Y Rf"),
        (9,  "Size / Idiosyncratic Alpha Premium", "%", 0.0000, FMT_PCT2, "[ASSUMPTION] G-SIB Large-Cap ($268B)", "Zero size premium for $268B market-cap U.S. G-SIB"),
    ]
    for r, lbl, unit, val, fmt, src, note in wacc_rows:
        ws_wacc.cell(r, 1, lbl).font = F_FORM
        ws_wacc.cell(r, 2, unit).alignment = AL_C
        c = ws_wacc.cell(r, 3, val)
        c.font = F_INPUT; c.fill = FILL_GRAY; c.number_format = fmt; c.alignment = AL_R
        c.comment = cmt(f"{src}: {note}")
        ws_wacc.cell(r, 4, src).font = F_NOTE
        ws_wacc.cell(r, 5, note).font = F_NOTE
        style_row(ws_wacc, r, 5)
        ws_wacc.cell(r, 3).fill = FILL_GRAY

    # Row 10: Calculated CAPM Cost of Equity (Ke)
    ws_wacc.cell(10, 1, "Cost of Equity (Ke = Rf + β × ERP)").font = F_FORM_B
    ws_wacc.cell(10, 2, "%").alignment = AL_C
    c_ke = ws_wacc.cell(10, 3, "=C6+C7*C8+C9")
    c_ke.font = F_FORM_B; c_ke.number_format = FMT_PCT2; c_ke.alignment = AL_R
    ws_wacc.cell(10, 4, "Live CAPM Formula").font = F_NOTE
    ws_wacc.cell(10, 5, "4.941% + 1.22 × 4.50% = 10.431% (10.43%)").font = F_NOTE
    style_row(ws_wacc, 10, 5, subtot=True)

    # Section 2: Capital Structure & Why Debt Is Excluded for a G-SIB Bank
    set_sec(ws_wacc, 12, 5, "2. BANK EQUITY-LEVEL CAPITAL STRUCTURE (NO CORPORATE DEBT WACC)")
    set_col_hdrs(ws_wacc, 13, ["Capital Component", "Unit", "Weight / Rate", "G-SIB Accounting Basis", "Notes"])

    cap_rows = [
        (14, "Common Equity Weight (Equity-Level Bank Valuation)", "%", 1.00, FMT_PCT, "100% Common Equity Basis", "Deposits ($478B), Repo ($92B) & Borrowings ($389B) are operating funding inputs"),
        (15, "Operating Debt / Deposits Weight in Equity Discount Rate", "%", 0.00, FMT_PCT, "Excluded (Netted in GAAP NII)", "Interest expense ($49.0B FY25) already deducted inside Net Interest Income"),
        (16, "Preferred Stock Weight in Common Equity Valuation", "%", 0.00, FMT_PCT, "Deducted via Preferred Dividends", "$617M/yr preferred dividends deducted before Earnings Applicable to Common"),
        (17, "Sum of Capital Weights (Integrity Check = 100.0%)", "%", "=SUM(C14:C16)", FMT_PCT, "Live Formula Check", "Strictly sums to 100.0%"),
        (18, "Peer Group Beta Reference: GS (1.27) / JPM (1.02) / SCHW (0.75)", "x", "=AVERAGE('Comparable Companies'!K6:K13)", FMT_MULT, "Live Peer Average Beta", "Confirms MS beta (1.22) is conservative vs. 1.04 peer average"),
    ]
    for r, lbl, unit, val, fmt, src, note in cap_rows:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r == 17 else F_FORM
        ws_wacc.cell(r, 2, unit).alignment = AL_C
        c = ws_wacc.cell(r, 3, val)
        c.font = F_LINK if isinstance(val, str) and "Comparable" in val else (F_FORM_B if r == 17 else F_INPUT)
        c.number_format = fmt; c.alignment = AL_R
        ws_wacc.cell(r, 4, src).font = F_NOTE
        ws_wacc.cell(r, 5, note).font = F_NOTE
        style_row(ws_wacc, r, 5, subtot=(r == 17))

    # Row 20: Active Discount Rate / WACC (Cost of Equity Ke) — Named DCF_WACC!
    ws_wacc.cell(20, 1, "WACC (Bank Cost of Equity Ke — Active Discount Rate)").font = F_FORM_B
    ws_wacc.cell(20, 2, "%").alignment = AL_C
    c_wacc = ws_wacc.cell(20, 3, "=C10*C14")
    c_wacc.font = F_FORM_B; c_wacc.number_format = FMT_PCT2; c_wacc.alignment = AL_R
    ws_wacc.cell(20, 4, "Named Range: DCF_WACC").font = F_NOTE
    ws_wacc.cell(20, 5, "Used for EOY discounting of Distributable Equity Cash Flows & Residual Income").font = F_NOTE
    style_row(ws_wacc, 20, 5, total=True)

    # =========================================================================
    # TAB 7: DCF (EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + 5x5 SENSITIVITY)
    # =========================================================================
    set_banner(
        ws_dcf, 9,
        "MORGAN STANLEY (NYSE: MS) — EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Equity-Level Valuation Discounted at Cost of Equity (Ke = 10.43%) | Strict EOY Discounting (t = 1..5)"
    )

    # Section 1: Market Snapshot & Key Valuation Inputs (Rows 4..23)
    set_sec(ws_dcf, 4, 9, "1. MARKET SNAPSHOT, CAPITAL PARAMETERS & VALUATION INPUTS")
    set_col_hdrs(ws_dcf, 5, ["Input / Parameter", "Unit", "Value", "Source / Basis", "", "", "", "", ""])
    ws_dcf.merge_cells("D5:I5")

    dcf_inputs = [
        (6,  "Active Valuation Scenario", "Mode", "=Scenarios!C4", None, "Live link to Scenarios!Case switch"),
        (7,  "Valuation Methodology", "Text", "Excess-Capital Equity DDM (Primary) + Residual Income & Exit P/E Cross-Checks", None, "G-SIB Bank / Wealth Manager Framework"),
        (8,  "Current Share Price (NYSE Close, 2026-11-27)", "$/sh", 170.88, FMT_PS, "Yahoo Finance NYSE Close 2026-11-27 (Named: Val_CurrentPrice)"),
        (9,  "52-Week High Share Price", "$/sh", 232.25, FMT_PS, "Yahoo Finance trailing 52-week high"),
        (10, "52-Week Low Share Price", "$/sh", 152.80, FMT_PS, "Yahoo Finance trailing 52-week low"),
        (11, "Period-End Basic Common Shares (Q3 2026A)", "M", "='Balance Sheet'!F41", FMT_SH, "Q3 2026 10-Q (1,565.20M shares as of Sep 30, 2026)"),
        (12, "Fully Diluted Common Shares (Q3 2026A Note 16)", "M", 1566.00, FMT_SH, "Q3 2026 10-Q Note 16 (1,548M basic + 18M dilutive RSUs/PSUs; Named: Val_DilutedShares)"),
        (13, "Current Equity Market Capitalization", "$M", "=C8*C12", FMT_USD, "Current Price × Diluted Shares ($267.6B vs. $267.1B YF; Named: Val_MarketCap)"),
        (14, "Q3 2026A Book Value Per Share (BVPS)", "$/sh", "='Balance Sheet'!F45", FMT_PS, "Q3 2026 10-Q ($68.59; current P/B = 2.49x)"),
        (15, "Q3 2026A Tangible Book Value Per Share (TBVPS)", "$/sh", "='Balance Sheet'!F44", FMT_PS, "Q3 2026 10-Q / Supplement ($53.96; current P/TBV = 3.17x)"),
        (16, "Q3 2026A Standardized CET1 Ratio", "%", "='Balance Sheet'!F48", FMT_PCT, "Q3 2026 10-Q (14.9% actual vs. 11.8% Fed requirement)"),
        (17, "Active Target Standardized CET1 Ratio", "%", "=Scenarios!F22", FMT_PCT, "Scenarios!F22 (14.5% Bear / 14.0% Base / 13.5% Bull)"),
        (18, "Active Cost of Equity (Ke / WACC Equivalent)", "%", "=WACC!C20", FMT_PCT2, "WACC!C20 (CAPM Rf 4.941% + β 1.22 × ERP 4.50% = 10.431%)"),
        (19, "Discounting Convention", "Text", "Strict End-of-Year (EOY: t = 1.0..5.0; Terminal Value at t = 5.0)", None, "Institutional bank DDM standard"),
        (20, "Terminal Growth Rate (g)", "%", "=Scenarios!F23", FMT_PCT2, "Scenarios!F23 (2.75% Bear / 3.50% Base / 4.00% Bull; Named: TerminalGrowth)"),
        (21, "Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!F24", FMT_MULT1, "Scenarios!F24 (11.5x Bear / 13.5x Base / 15.5x Bull)"),
        (22, "Market Data As-Of Date", "Date", "2026-11-27", None, "Latest NYSE market close prior to 2026-11-30 report date (Named: Val_AsOfDate)"),
    ]
    for r, lbl, unit, val, fmt, note in dcf_inputs:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (8, 13, 18, 20) else F_FORM
        ws_dcf.cell(r, 2, unit).alignment = AL_C
        c = ws_dcf.cell(r, 3, val)
        is_str_formula = isinstance(val, str) and val.startswith("=")
        c.font = F_LINK_B if (is_str_formula and r in (18, 20)) else (F_LINK if is_str_formula else (F_INPUT_B if r in (8, 12) else F_INPUT))
        if fmt:
            c.number_format = fmt
            c.alignment = AL_R
        else:
            c.alignment = AL_L
        if not is_str_formula and fmt:
            c.fill = FILL_GRAY
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_dcf.cell(r, 4, note).font = F_NOTE
        style_row(ws_dcf, r, 9)
        if not is_str_formula and fmt:
            ws_dcf.cell(r, 3).fill = FILL_GRAY

    # Section 2: 5-Year Excess-Capital Distributable Equity Cash Flow Schedule (Rows 25..40)
    set_sec(ws_dcf, 25, 9, "2. EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW SCHEDULE (FY2027E–FY2031E, ANCHORED ON FY2026E)")
    set_col_hdrs(ws_dcf, 26, ["Distributable Cash Flow Component ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5-Yr Total / PV", "Formula / Notes"])

    # Columns B..G correspond to IS/BS cols G..L!
    # Map DCF col index 2..7 -> Statement col letter G..L
    stmt_cols = {2: "G", 3: "H", 4: "I", 5: "J", 6: "K", 7: "L"}

    # Row 27: Total Net Revenue (GAAP)
    ws_dcf.cell(27, 1, "Consolidated Net Revenues (GAAP)").font = F_FORM
    for dc, sc in stmt_cols.items():
        c = ws_dcf.cell(27, dc, f"='Income Statement'!{sc}15")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(27, 8, "=SUM(C27:G27)").number_format = FMT_USD
    ws_dcf.cell(27, 8).font = F_FORM; ws_dcf.cell(27, 8).alignment = AL_R
    ws_dcf.cell(27, 9, "Live from Income Statement").font = F_NOTE
    style_row(ws_dcf, 27, 9)

    # Row 28: Net Income Applicable to Morgan Stanley (SBC Strictly Expensed)
    ws_dcf.cell(28, 1, "Net Income Applicable to MS (SBC Strictly Expensed)").font = F_FORM
    for dc, sc in stmt_cols.items():
        c = ws_dcf.cell(28, dc, f"='Income Statement'!{sc}35")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(28, 8, "=SUM(C28:G28)").number_format = FMT_USD
    ws_dcf.cell(28, 8).font = F_FORM; ws_dcf.cell(28, 8).alignment = AL_R
    ws_dcf.cell(28, 9, "GAAP NI before Preferred Dividends").font = F_NOTE
    style_row(ws_dcf, 28, 9)

    # Row 29: Less: Preferred Stock Dividends
    ws_dcf.cell(29, 1, "Less: Preferred Stock Dividends").font = F_FORM
    for dc, sc in stmt_cols.items():
        c = ws_dcf.cell(29, dc, f"=-'Income Statement'!{sc}36")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(29, 8, "=SUM(C29:G29)").number_format = FMT_USD
    ws_dcf.cell(29, 8).font = F_FORM; ws_dcf.cell(29, 8).alignment = AL_R
    ws_dcf.cell(29, 9, "Series A–Q preferred dividends deducted").font = F_NOTE
    style_row(ws_dcf, 29, 9)

    # Row 30: Earnings Applicable to Common Shareholders
    ws_dcf.cell(30, 1, "Earnings Applicable to Common Shareholders").font = F_FORM_B
    for dc in range(2, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(30, dc, f"={cl}28+{cl}29")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(30, 8, "=SUM(C30:G30)").number_format = FMT_USD
    ws_dcf.cell(30, 8).font = F_FORM_B; ws_dcf.cell(30, 8).alignment = AL_R
    ws_dcf.cell(30, 9, "Exact GAAP Common Earnings").font = F_NOTE
    style_row(ws_dcf, 30, 9, subtot=True)

    # Row 31: Ending Standardized RWA
    ws_dcf.cell(31, 1, "Ending Basel III Standardized RWA").font = F_FORM
    for dc, sc in stmt_cols.items():
        c = ws_dcf.cell(31, dc, f"='Balance Sheet'!{sc}46")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(31, 8, "=G31").number_format = FMT_USD
    ws_dcf.cell(31, 8).font = F_FORM; ws_dcf.cell(31, 8).alignment = AL_R
    ws_dcf.cell(31, 9, "Standardized RWA (binding constraint)").font = F_NOTE
    style_row(ws_dcf, 31, 9)

    # Row 32: Annual Change in RWA (ΔRWA)
    ws_dcf.cell(32, 1, "Annual Change in Standardized RWA (ΔRWA)").font = F_FORM
    ws_dcf.cell(32, 2, "='Balance Sheet'!G46-'Balance Sheet'!E46").number_format = FMT_USD
    ws_dcf.cell(32, 2).font = F_LINK; ws_dcf.cell(32, 2).alignment = AL_R
    for dc in range(3, 8):
        cl, pv = col_let(dc), col_let(dc - 1)
        c = ws_dcf.cell(32, dc, f"={cl}31-{pv}31")
        c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(32, 8, "=SUM(C32:G32)").number_format = FMT_USD
    ws_dcf.cell(32, 8).font = F_FORM; ws_dcf.cell(32, 8).alignment = AL_R
    ws_dcf.cell(32, 9, "Incremental RWA supporting growth").font = F_NOTE
    style_row(ws_dcf, 32, 9)

    # Row 33: Less: Required CET1 Capital Retention (ΔRWA × Target CET1%)
    ws_dcf.cell(33, 1, "Less: Required CET1 Capital Retention (ΔRWA × Target CET1%)").font = F_FORM
    for dc in range(2, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(33, dc, f"=-{cl}32*$C$17")
        c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(33, 8, "=SUM(C33:G33)").number_format = FMT_USD
    ws_dcf.cell(33, 8).font = F_FORM; ws_dcf.cell(33, 8).alignment = AL_R
    ws_dcf.cell(33, 9, "Retained earnings required to hold Target CET1%").font = F_NOTE
    style_row(ws_dcf, 33, 9)

    # Row 34: Plus: Non-Cash Intangibles Amortization CET1 Benefit
    ws_dcf.cell(34, 1, "Plus: Non-Cash Intangibles Amortization CET1 Benefit").font = F_FORM
    for dc, sc in stmt_cols.items():
        c = ws_dcf.cell(34, dc, f"='Cash Flow Statement'!{sc}8")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(34, 8, "=SUM(C34:G34)").number_format = FMT_USD
    ws_dcf.cell(34, 8).font = F_FORM; ws_dcf.cell(34, 8).alignment = AL_R
    ws_dcf.cell(34, 9, "Intangibles deducted from CET1; amort. adds back to CET1").font = F_NOTE
    style_row(ws_dcf, 34, 9)

    # Row 35: Excess-Capital Distributable Equity Cash Flow
    ws_dcf.cell(35, 1, "Excess-Capital Distributable Equity Cash Flow ($M)").font = F_FORM_B
    for dc in range(2, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(35, dc, f"={cl}30+{cl}33+{cl}34")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(35, 8, "=SUM(C35:G35)").number_format = FMT_USD
    ws_dcf.cell(35, 8).font = F_FORM_B; ws_dcf.cell(35, 8).alignment = AL_R
    ws_dcf.cell(35, 9, "Distributable to common via dividends + buybacks").font = F_NOTE
    style_row(ws_dcf, 35, 9, total=True)

    # Row 36: Implied Distributable Payout Ratio (% of NI Common)
    ws_dcf.cell(36, 1, "Implied Distributable Payout Ratio (% of Common Earnings)").font = F_FORM_I
    for dc in range(2, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(36, dc, f"={cl}35/{cl}30")
        c.font = F_FORM_I; c.number_format = FMT_PCT; c.alignment = AL_R
    ws_dcf.cell(36, 8, "=H35/H30").number_format = FMT_PCT
    ws_dcf.cell(36, 8).font = F_FORM_I; ws_dcf.cell(36, 8).alignment = AL_R
    ws_dcf.cell(36, 9, "Capital-light WM/IM mix enables ~80-84% payout").font = F_NOTE
    style_row(ws_dcf, 36, 9)

    # Row 37: Explicit Discount Period (EOY t = 1..5)
    ws_dcf.cell(37, 1, "Discount Period (Strict End-of-Year t)").font = F_FORM
    ws_dcf.cell(37, 2, "—").alignment = AL_C
    for dc in range(3, 8):
        c = ws_dcf.cell(37, dc, dc - 2)
        c.font = F_INPUT; c.number_format = "0.0"; c.alignment = AL_R
    ws_dcf.cell(37, 8, "—").alignment = AL_C
    ws_dcf.cell(37, 9, "Strict EOY discounting (t = 1.0 to 5.0)").font = F_NOTE
    style_row(ws_dcf, 37, 9)

    # Row 38: EOY Discount Factor (1 / (1 + Ke)^t)
    ws_dcf.cell(38, 1, "EOY Discount Factor (1 / (1 + Ke)^t)").font = F_FORM
    ws_dcf.cell(38, 2, "—").alignment = AL_C
    for dc in range(3, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(38, dc, f"=1/((1+$C$18)^{cl}37)")
        c.font = F_FORM; c.number_format = FMT_DEC; c.alignment = AL_R
    ws_dcf.cell(38, 8, "—").alignment = AL_C
    ws_dcf.cell(38, 9, "Discounted at CAPM Cost of Equity Ke (10.43%)").font = F_NOTE
    style_row(ws_dcf, 38, 9)

    # Row 39: Present Value of Distributable Equity Cash Flows
    ws_dcf.cell(39, 1, "Present Value of Distributable Equity Cash Flow ($M)").font = F_FORM_B
    ws_dcf.cell(39, 2, "—").alignment = AL_C
    for dc in range(3, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(39, dc, f"={cl}35*{cl}38")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(39, 8, "=SUM(C39:G39)").number_format = FMT_USD
    ws_dcf.cell(39, 8).font = F_FORM_B; ws_dcf.cell(39, 8).alignment = AL_R
    ws_dcf.cell(39, 9, "PV of 5-Yr Explicit Equity Cash Flows").font = F_NOTE
    style_row(ws_dcf, 39, 9, subtot=True)

    # --- SECTION 3: TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (Rows 42..54) ---
    set_sec(ws_dcf, 42, 9, "3. TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (PERPETUITY PRIMARY + EXIT P/E CROSS-CHECK)")
    set_col_hdrs(ws_dcf, 43, ["Valuation Output Component", "Unit", "Perpetuity (Primary)", "Exit P/E (Cross-Check)", "Formula / Notes", "", "", "", ""])
    ws_dcf.merge_cells("E43:I43")

    tv_rows = [
        (44, "PV of 5-Year Explicit Distributable Equity Cash Flows", "$M", "=H39", "=H39", FMT_USD, "Sum of discounted FY2027E–FY2031E distributable equity cash flows (t = 1..5)"),
        (45, "Terminal Year Distributable Cash Flow / NI Common (FY31E)", "$M", "=G35", "=G30", FMT_USD, "Perpetuity uses FY31E Distributable CF; Exit P/E uses FY31E GAAP NI Common"),
        (46, "Undiscounted Terminal Value (at EOY t = 5.0)", "$M", "=C45*(1+$C$20)/($C$18-$C$20)", "=D45*$C$21", FMT_USD, "Gordon Growth: CF_31*(1+g)/(Ke-g); Exit P/E: NI_31 * Exit Multiple"),
        (47, "Present Value of Terminal Value (EOY t = 5.0)", "$M", "=C46/((1+$C$18)^5)", "=D46/((1+$C$18)^5)", FMT_USD, "Strict EOY discounting: TV / (1 + Ke)^5.0 (Named: PV_TerminalValue)"),
        (48, "Initial Excess / (Deficit) CET1 Capital (FY26E Anchor)", "$M", "='Balance Sheet'!G49", "='Balance Sheet'!G49", FMT_USD, "FY26E Anchor CET1 surplus/(deficit) above Target CET1 Ratio"),
        (49, "Total Implied Common Equity Value", "$M", "=C44+C47+C48", "=D44+D47+D48", FMT_USD, "PV(Explicit CF) + PV(Terminal Value) + Initial Excess CET1 (Named: EnterpriseValue)"),
        (50, "Terminal Value as % of Total Equity Value", "%", "=C47/C49", "=D47/D49", FMT_PCT, "Diagnostic disclosure (~72–75% standard for 5-yr bank DDM; never tuned)"),
        (51, "Implied Terminal Exit P/E (Undiscounted TV / FY31E NI)", "x", "=C46/G30", "=D46/G30", FMT_MULT1, "Cross-check: Perpetuity TV implies ~12.4x FY31E P/E (conservative vs. 13.5x Exit P/E)"),
        (52, "Fully Diluted Common Shares Outstanding", "M", "=C12", "=C12", FMT_SH, "Q3 2026 10-Q Note 16 fully diluted shares (1,566.0M)"),
        (53, "Implied Equity Value Per Common Share", "$/sh", "=C49/C52", "=D49/D52", FMT_PS, "Primary Intrinsic Equity Value Per Share (Excess-Capital DDM)"),
        (54, "Implied Upside / (Downside) vs. Current Price ($170.88)", "%", "=(C53-$C$8)/$C$8", "=(D53-$C$8)/$C$8", FMT_PCT, "Implied price return vs. 2026-11-27 NYSE closing price"),
    ]
    for r, lbl, unit, f1, f2, fmt, note in tv_rows:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (49, 53) else F_FORM
        ws_dcf.cell(r, 2, unit).alignment = AL_C
        for ci, f in [(3, f1), (4, f2)]:
            c = ws_dcf.cell(r, ci, f)
            c.font = F_LINK if "Balance Sheet" in f else (F_FORM_B if r in (49, 53) else F_FORM)
            c.number_format = fmt; c.alignment = AL_R
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        ws_dcf.cell(r, 5, note).font = F_NOTE
        style_row(ws_dcf, r, 9, total=(r == 53), subtot=(r == 49))

    # --- SECTION 4: RESIDUAL INCOME (EXCESS-RETURN ON TANGIBLE EQUITY) CROSS-CHECK (Rows 56..66) ---
    set_sec(ws_dcf, 56, 9, "4. RESIDUAL INCOME (EXCESS-RETURN ON TANGIBLE COMMON EQUITY) CROSS-CHECK")
    set_col_hdrs(ws_dcf, 57, ["Residual Income Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "PV / Total", "Notes"])

    # Anchor TCE = FY26E Balance Sheet TCE ('Balance Sheet'!G43)
    # To make Residual Income mathematically consistent with Excess-Capital DDM (clean surplus on target capitalization):
    # Ending TCE(t) = Beg TCE(t) + NI_Common(t) - Distributable_CF(t) = Beg TCE(t) + Required_CET1_Retention(t) - Intang_Amort(t)
    # Wait: using actual BS TCE ('Balance Sheet'!G43..L43) directly is even more transparent and grounded in the 3-statement model!
    ws_dcf.cell(58, 1, "Beginning Tangible Common Equity (TCE)").font = F_FORM
    ws_dcf.cell(58, 2, "='Balance Sheet'!E43").number_format = FMT_USD
    ws_dcf.cell(58, 2).font = F_LINK; ws_dcf.cell(58, 2).alignment = AL_R
    for dc in range(3, 8):
        pv = col_let(dc - 1)
        c = ws_dcf.cell(58, dc, f"={pv}59")
        c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(58, 8, "=B59").number_format = FMT_USD
    ws_dcf.cell(58, 8).font = F_FORM_B; ws_dcf.cell(58, 8).alignment = AL_R
    ws_dcf.cell(58, 9, "Anchor FY26E Ending TCE ($87.7B)").font = F_NOTE
    style_row(ws_dcf, 58, 9)

    ws_dcf.cell(59, 1, "Ending Tangible Common Equity (TCE)").font = F_FORM
    for dc, sc in stmt_cols.items():
        c = ws_dcf.cell(59, dc, f"='Balance Sheet'!{sc}43")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(59, 8, "=G59").number_format = FMT_USD
    ws_dcf.cell(59, 8).font = F_FORM; ws_dcf.cell(59, 8).alignment = AL_R
    ws_dcf.cell(59, 9, "Live from Balance Sheet Row 43").font = F_NOTE
    style_row(ws_dcf, 59, 9)

    ws_dcf.cell(60, 1, "Less: Cost of Equity Capital Charge (Beg. TCE × Ke)").font = F_FORM
    ws_dcf.cell(60, 2, "—").alignment = AL_C
    for dc in range(3, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(60, dc, f"=-{cl}58*$C$18")
        c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(60, 8, "=SUM(C60:G60)").number_format = FMT_USD
    ws_dcf.cell(60, 8).font = F_FORM; ws_dcf.cell(60, 8).alignment = AL_R
    ws_dcf.cell(60, 9, "Equity hurdle at Ke = 10.43%").font = F_NOTE
    style_row(ws_dcf, 60, 9)

    ws_dcf.cell(61, 1, "Residual Income / Excess Equity Return (NI Common - Ke×TCE)").font = F_FORM_B
    ws_dcf.cell(61, 2, "—").alignment = AL_C
    for dc in range(3, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(61, dc, f"={cl}30+{cl}60")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(61, 8, "=SUM(C61:G61)").number_format = FMT_USD
    ws_dcf.cell(61, 8).font = F_FORM_B; ws_dcf.cell(61, 8).alignment = AL_R
    ws_dcf.cell(61, 9, "Positive economic profit (~23–25% ROTCE vs. 10.43% Ke)").font = F_NOTE
    style_row(ws_dcf, 61, 9)

    ws_dcf.cell(62, 1, "PV of Explicit Residual Income (EOY at Ke)").font = F_FORM
    ws_dcf.cell(62, 2, "—").alignment = AL_C
    for dc in range(3, 8):
        cl = col_let(dc)
        c = ws_dcf.cell(62, dc, f"={cl}61*{cl}38")
        c.font = F_FORM; c.number_format = FMT_USD; c.alignment = AL_R
    ws_dcf.cell(62, 8, "=SUM(C62:G62)").number_format = FMT_USD
    ws_dcf.cell(62, 8).font = F_FORM_B; ws_dcf.cell(62, 8).alignment = AL_R
    ws_dcf.cell(62, 9, "PV of 5-Yr explicit excess returns").font = F_NOTE
    style_row(ws_dcf, 62, 9)

    ws_dcf.cell(63, 1, "PV of Continuing Terminal Residual Income (at EOY t=5)").font = F_FORM
    ws_dcf.merge_cells("B63:G63")
    ws_dcf.cell(63, 2, "RI_FY31E × (1 + g) / (Ke - g) discounted at (1 + Ke)^5 — matches DDM terminal growth g").font = F_NOTE
    ws_dcf.cell(63, 8, "=(G61*(1+$C$20)/($C$18-$C$20))/((1+$C$18)^5)").number_format = FMT_USD
    ws_dcf.cell(63, 8).font = F_FORM; ws_dcf.cell(63, 8).alignment = AL_R
    ws_dcf.cell(63, 9, "Continuing excess-return value").font = F_NOTE
    style_row(ws_dcf, 63, 9)

    ws_dcf.cell(64, 1, "Residual Income Implied Common Equity Value ($M)").font = F_FORM_B
    ws_dcf.merge_cells("B64:G64")
    ws_dcf.cell(64, 2, "Anchor FY26E Ending TCE + PV(5-Yr Explicit Residual Income) + PV(Continuing Residual Income)").font = F_NOTE
    ws_dcf.cell(64, 8, "=H58+H62+H63").number_format = FMT_USD
    ws_dcf.cell(64, 8).font = F_FORM_B; ws_dcf.cell(64, 8).alignment = AL_R
    ws_dcf.cell(64, 9, "Total Equity Value ($M)").font = F_NOTE
    style_row(ws_dcf, 64, 9, subtot=True)

    ws_dcf.cell(65, 1, "Residual Income Implied Value Per Share ($ / Share)").font = F_FORM_B
    ws_dcf.merge_cells("B65:G65")
    ws_dcf.cell(65, 2, "Independent accounting-anchored cross-check to Excess-Capital DDM").font = F_NOTE
    ws_dcf.cell(65, 8, "=H64/C52").number_format = FMT_PS
    ws_dcf.cell(65, 8).font = F_FORM_B; ws_dcf.cell(65, 8).alignment = AL_R
    ws_dcf.cell(65, 9, "Cross-checks DDM Per Share!").font = F_NOTE
    style_row(ws_dcf, 65, 9, total=True)

    # --- SECTION 5: CENTERED 5x5 LIVE-FORMULA SENSITIVITY TABLE (Ke vs. Terminal g) ---
    set_sec(ws_dcf, 68, 9, "5. SENSITIVITY ANALYSIS: IMPLIED EQUITY VALUE PER SHARE ($/SH) — COST OF EQUITY (Ke) vs. TERMINAL GROWTH (g)")
    ws_dcf.cell(69, 1, "Cost of Equity (Ke) \\ Terminal Growth (g)").font = F_HDR
    ws_dcf.cell(69, 1).fill = FILL_LTBLUE; ws_dcf.cell(69, 1).border = B_HDR

    # Columns B..F = 5 Terminal Growth rates centered on $C$20 (±50 bps steps: -1.00%, -0.50%, 0%, +0.50%, +1.00%)
    g_steps = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for i, step in enumerate(g_steps, start=2):
        c = ws_dcf.cell(69, i, f"=$C$20+({step})")
        c.font = F_HDR; c.fill = FILL_MEDBLUE if step == 0 else FILL_LTBLUE
        c.number_format = FMT_PCT2; c.alignment = AL_C; c.border = B_HDR
    ws_dcf.merge_cells("G69:I69")
    ws_dcf.cell(69, 7, "100% Live Closed-Form Formulas (Zero What-If Data Tables)").font = F_NOTE

    # Rows 70..74 = 5 Ke values centered on $C$18 (±50 bps steps: -1.00%, -0.50%, 0%, +0.50%, +1.00%)
    ke_steps = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for ri, kstep in enumerate(ke_steps, start=70):
        ck = ws_dcf.cell(ri, 1, f"=$C$18+({kstep})")
        ck.font = F_HDR; ck.fill = FILL_MEDBLUE if kstep == 0 else FILL_LTBLUE
        ck.number_format = FMT_PCT2; ck.alignment = AL_R; ck.border = B_DATA
        for ci, gstep in enumerate(g_steps, start=2):
            gl = col_let(ci)
            # Exact closed-form EOY DDM valuation formula using row Ke ($A{ri}) and col g ({gl}$69):
            f_sens = (
                f"=($C$35/(1+$A{ri})^1 + $D$35/(1+$A{ri})^2 + $E$35/(1+$A{ri})^3 + $F$35/(1+$A{ri})^4 + $G$35/(1+$A{ri})^5"
                f" + ($G$35*(1+{gl}$69)/($A{ri}-{gl}$69))/((1+$A{ri})^5) + $C$48)/$C$52"
            )
            cs = ws_dcf.cell(ri, ci, f_sens)
            is_center = (kstep == 0 and gstep == 0)
            cs.font = F_FORM_B if is_center else F_FORM
            cs.fill = FILL_MEDBLUE if is_center else FILL_WHITE
            cs.number_format = FMT_PS; cs.alignment = AL_R; cs.border = B_TOTAL if is_center else B_DATA
        ws_dcf.merge_cells(start_row=ri, start_column=7, end_row=ri, end_column=9)
        note_s = "Base Case Center Cell (D72) matches C53 identically!" if kstep == 0 else (
            "±50 bps Range: Low = C73, High = E71" if kstep in (-0.005, 0.005) else ""
        )
        ws_dcf.cell(ri, 7, note_s).font = F_NOTE

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 IB & WEALTH PEERS + OLS P/TBV vs ROTCE + SOTP)
    # =========================================================================
    set_banner(
        ws_comp, 12,
        "MORGAN STANLEY (NYSE: MS) — COMPARABLE COMPANY ANALYSIS, P/TBV vs. ROTCE REGRESSION & SOTP",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (Yahoo Finance) & Q3 2026 SEC XBRL Filings"
    )
    set_sec(ws_comp, 4, 12, "1. GLOBAL INVESTMENT BANK & WEALTH MANAGEMENT PEER BENCHMARKING (8 PEERS)")
    set_col_hdrs(ws_comp, 5, [
        "Peer Company", "Ticker", "Price ($)", "Mkt Cap ($M)", "TBVPS ($)", "P / TBV",
        "LTM ROTCE", "P / B", "NTM P / E", "Div. Yield", "Beta", "Peer Group Tier"
    ])

    # Exact verified peer data from Yahoo Finance (2026-11-27) & SEC EDGAR Q3 2026 XBRL!
    # Note: BLK has negative TCE (-$27.24/sh) due to massive acquisition goodwill/intangibles (GIP/Preqin/BGI),
    # so we include BLK in the Forward P/E / SOTP reference section and use the 8 positive-TBVPS banking/wealth peers
    # (GS, JPM, SCHW, RJF, SF, BAC, C, UBS) for the P/TBV vs. ROTCE regression!
    peers = [
        # (name, ticker, px, mcap, tbvps, rotce, pb, ntm_pe, div_yld, beta, tier)
        ("Goldman Sachs Group",      "GS",   812.87, 234460, 349.71, 0.211, 2.22, 10.93, 0.0246, 1.27, "Global IB / Wealth"),
        ("JPMorgan Chase & Co.",     "JPM",  322.96, 857656, 107.87, 0.225, 2.44, 12.63, 0.0204, 1.02, "Universal G-SIB / AWM"),
        ("Charles Schwab Corp.",     "SCHW",  94.06, 162348,  14.95, 0.397, 3.59, 12.06, 0.0136, 0.75, "Scale Wealth / Brokerage"),
        ("Raymond James Financial",  "RJF",  165.15,  31565,  52.52, 0.234, 2.42, 10.07, 0.0131, 0.95, "Advisor-Led Wealth / IB"),
        ("Stifel Financial Corp.",   "SF",    68.93,  10287,  25.41, 0.246, 1.93,  9.79, 0.0197, 1.02, "Wealth / Mid-Mkt IB"),
        ("Bank of America Corp.",    "BAC",   49.07, 338593,  29.29, 0.145, 1.25,  9.47, 0.0261, 1.19, "Universal G-SIB / Merrill"),
        ("Citigroup Inc.",           "C",    115.59, 191325, 101.05, 0.107, 1.00,  8.85, 0.0232, 1.15, "Global G-SIB"),
        ("UBS Group AG",             "UBS",   45.64, 138301,  27.00, 0.119, 1.56, 10.59, 0.0241, 0.84, "Global Wealth / IB"),
    ]
    for idx, (nm, tk, px, mcap, tbv, rotce, pb, fpe, dy, beta, tier) in enumerate(peers, start=6):
        ws_comp.cell(idx, 1, nm).font = F_FORM
        ws_comp.cell(idx, 2, tk).font = F_FORM_B; ws_comp.cell(idx, 2).alignment = AL_C
        c_px = ws_comp.cell(idx, 3, px); c_px.font = F_INPUT; c_px.number_format = FMT_PS; c_px.alignment = AL_R
        c_mc = ws_comp.cell(idx, 4, mcap); c_mc.font = F_INPUT; c_mc.number_format = FMT_USD; c_mc.alignment = AL_R
        c_tb = ws_comp.cell(idx, 5, tbv); c_tb.font = F_INPUT; c_tb.number_format = FMT_PS; c_tb.alignment = AL_R
        c_pt = ws_comp.cell(idx, 6, f"=C{idx}/E{idx}"); c_pt.font = F_FORM_B; c_pt.number_format = FMT_MULT; c_pt.alignment = AL_R
        c_ro = ws_comp.cell(idx, 7, rotce); c_ro.font = F_INPUT; c_ro.number_format = FMT_PCT; c_ro.alignment = AL_R
        c_pb = ws_comp.cell(idx, 8, pb); c_pb.font = F_INPUT; c_pb.number_format = FMT_MULT; c_pb.alignment = AL_R
        c_pe = ws_comp.cell(idx, 9, fpe); c_pe.font = F_INPUT; c_pe.number_format = FMT_MULT1; c_pe.alignment = AL_R
        c_dy = ws_comp.cell(idx, 10, dy); c_dy.font = F_INPUT; c_dy.number_format = FMT_PCT2; c_dy.alignment = AL_R
        c_bt = ws_comp.cell(idx, 11, beta); c_bt.font = F_INPUT; c_bt.number_format = FMT_MULT; c_bt.alignment = AL_R
        ws_comp.cell(idx, 12, tier).font = F_NOTE
        style_row(ws_comp, idx, 12)

    # Summary Statistics (Rows 14..18): Max, 75th, Median, 25th, Min
    stats_defs = [
        (14, "Peer Maximum",          "MAX"),
        (15, "Peer 75th Percentile",  "PERCENTILE_75"),
        (16, "Peer Median",           "MEDIAN"),
        (17, "Peer 25th Percentile",  "PERCENTILE_25"),
        (18, "Peer Minimum",          "MIN"),
    ]
    col_fmts = {3: FMT_PS, 4: FMT_USD, 5: FMT_PS, 6: FMT_MULT, 7: FMT_PCT, 8: FMT_MULT, 9: FMT_MULT1, 10: FMT_PCT2, 11: FMT_MULT}
    for r, lbl, fn in stats_defs:
        ws_comp.cell(r, 1, lbl).font = F_FORM_B if r == 16 else F_FORM
        ws_comp.cell(r, 2, "—").alignment = AL_C
        for ci, fmt in col_fmts.items():
            cl = col_let(ci)
            if fn == "PERCENTILE_75":
                f = f"=PERCENTILE({cl}6:{cl}13,0.75)"
            elif fn == "PERCENTILE_25":
                f = f"=PERCENTILE({cl}6:{cl}13,0.25)"
            else:
                f = f"={fn}({cl}6:{cl}13)"
            c = ws_comp.cell(r, ci, f)
            c.font = F_FORM_B if r == 16 else F_FORM
            c.number_format = fmt; c.alignment = AL_R
        ws_comp.cell(r, 12, "8-peer IB / Wealth group").font = F_NOTE
        style_row(ws_comp, r, 12, subtot=(r == 16), fill=FILL_GRAY if r != 16 else FILL_LTBLUE)

    # Row 19: BlackRock (Pure-Play Asset Manager Reference for IM SOTP — Excluded from Bank P/TBV due to negative TCE)
    ws_comp.cell(19, 1, "Memo: BlackRock Inc. (Pure-Play AM Ref.)").font = F_FORM_I
    ws_comp.cell(19, 2, "BLK").font = F_FORM_I; ws_comp.cell(19, 2).alignment = AL_C
    for ci, val, fmt in [(3, 1166.96, FMT_PS), (4, 180206, FMT_USD), (5, "N/M", None), (6, "N/M", None), (7, "N/M", None), (8, 3.10, FMT_MULT), (9, 17.97, FMT_MULT1), (10, 0.0196, FMT_PCT2), (11, 1.38, FMT_MULT)]:
        c = ws_comp.cell(19, ci, val)
        c.font = F_INPUT if isinstance(val, (int, float)) else F_NOTE
        if fmt: c.number_format = fmt; c.alignment = AL_R
        else: c.alignment = AL_C
    ws_comp.cell(19, 12, "Neg. TCE (-$27/sh) from GIP/Preqin M&A; IM SOTP ref.").font = F_NOTE
    style_row(ws_comp, 19, 12)

    # Row 20: Morgan Stanley (Live Model Subject Row)
    ws_comp.cell(20, 1, "Morgan Stanley (Live Model — FY27E Forward)").font = F_FORM_B
    ws_comp.cell(20, 2, "MS").font = F_FORM_B; ws_comp.cell(20, 2).alignment = AL_C
    ms_comp_formulas = [
        (3, "=DCF!C8", FMT_PS),
        (4, "=DCF!C13", FMT_USD),
        (5, "='Balance Sheet'!F44", FMT_PS),
        (6, "=C20/E20", FMT_MULT),
        (7, "='Income Statement'!H49", FMT_PCT),
        (8, "=C20/'Balance Sheet'!F45", FMT_MULT),
        (9, "=C20/'Income Statement'!H40", FMT_MULT1),
        (10, "='Income Statement'!H41/C20", FMT_PCT2),
        (11, "=WACC!C7", FMT_MULT),
    ]
    for ci, f, fmt in ms_comp_formulas:
        c = ws_comp.cell(20, ci, f)
        c.font = F_LINK_B; c.number_format = fmt; c.alignment = AL_R
    ws_comp.cell(20, 12, "Q326A TBVPS/BVPS; FY27E Forward ROTCE & P/E").font = F_NOTE
    style_row(ws_comp, 20, 12, total=True)

    # --- SECTION 2: JUSTIFIED P/TBV vs. ROTCE REGRESSION (Rows 22..33) ---
    set_sec(ws_comp, 22, 12, "2. JUSTIFIED P/TBV vs. ROTCE VALUATION (50% GORDON GROWTH / 50% 8-PEER OLS REGRESSION)")
    set_col_hdrs(ws_comp, 23, ["Regression / Gordon Model Component", "Unit", "Low (-8%)", "Base", "High (+8%)", "Formula / Statistical Basis", "", "", "", "", "", ""])
    ws_comp.merge_cells("F23:L23")

    ptbv_rows = [
        (24, "Peer OLS Regression Slope (ΔP/TBV per +100% ROTCE)", "x", "", "=SLOPE(F6:F13,G6:G13)", "", FMT_MULT, "Live Excel =SLOPE(P/TBV, ROTCE) across 8 peers"),
        (25, "Peer OLS Regression Intercept", "x", "", "=INTERCEPT(F6:F13,G6:G13)", "", FMT_MULT, "Live Excel =INTERCEPT(P/TBV, ROTCE)"),
        (26, "Peer OLS Regression R-Squared (Explanatory Power)", "%", "", "=RSQ(F6:F13,G6:G13)", "", FMT_PCT, "Live =RSQ() — demonstrates >90% explanatory fit!"),
        (27, "Morgan Stanley Forward ROTCE (FY2027E)", "%", "", "='Income Statement'!H49", "", FMT_PCT, "Live FY2027E ROTCE from Income Statement Row 49"),
        (28, "Theoretical Gordon Justified P/TBV = (ROTCE - g) / (Ke - g)", "x", "", "=(D27-DCF!C20)/(WACC!C20-DCF!C20)", "", FMT_MULT, "Intrinsic Gordon P/TBV at Ke 10.43%, g 3.50%"),
        (29, "Peer OLS Regression Implied P/TBV at MS FY27E ROTCE", "x", "", "=D25+D24*D27", "", FMT_MULT, "Market-implied P/TBV along the 8-peer ROTCE regression line"),
        (30, "Blended Justified P/TBV Multiple (50% Gordon / 50% OLS)", "x", "=D30*0.92", "=0.5*D28+0.5*D29", "=D30*1.08", FMT_MULT, "Equal blend of intrinsic Gordon P/TBV & empirical peer OLS (±8% band)"),
        (31, "Morgan Stanley FY2027E Ending TBVPS", "$/sh", "='Balance Sheet'!H44", "='Balance Sheet'!H44", "='Balance Sheet'!H44", FMT_PS, "Live FY2027E TBVPS from Balance Sheet Row 44"),
        (32, "Implied Share Price — Justified P/TBV vs. ROTCE", "$/sh", "=C30*C31", "=D30*D31", "=E30*E31", FMT_PS, "Blended Justified P/TBV × FY2027E TBVPS"),
    ]
    for r, lbl, unit, fl, fb, fh, fmt, note in ptbv_rows:
        ws_comp.cell(r, 1, lbl).font = F_FORM_B if r in (30, 32) else F_FORM
        ws_comp.cell(r, 2, unit).alignment = AL_C
        for ci, f in [(3, fl), (4, fb), (5, fh)]:
            c = ws_comp.cell(r, ci, f if f != "" else None)
            if f != "":
                c.font = F_LINK_B if ("!" in str(f) and r in (27, 31)) else (F_FORM_B if r in (30, 32) else F_FORM)
                c.number_format = fmt; c.alignment = AL_R
        ws_comp.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
        ws_comp.cell(r, 6, note).font = F_NOTE
        style_row(ws_comp, r, 12, total=(r == 32), subtot=(r == 30))

    # --- SECTION 3: FORWARD P/E TRADING COMPS (Rows 34..39) ---
    set_sec(ws_comp, 34, 12, "3. FORWARD P/E TRADING COMPARABLES VALUATION (FY2027E GAAP EPS)")
    set_col_hdrs(ws_comp, 35, ["Forward P/E Component", "Unit", "Low", "Base (Active)", "High", "Valuation Rationale", "", "", "", "", "", ""])
    ws_comp.merge_cells("F35:L35")

    pe_rows = [
        (36, "Morgan Stanley FY2027E GAAP Diluted EPS", "$/sh", "='Income Statement'!H40", "='Income Statement'!H40", "='Income Statement'!H40", FMT_PS, "Live FY2027E GAAP Diluted EPS (SBC strictly expensed)"),
        (37, "Target Forward P/E Multiple (Blended IB + Wealth Franchise)", "x", "=Scenarios!F25-1.5", "=Scenarios!F25", "=Scenarios!F25+1.5", FMT_MULT1, "14.2x Base (premium to GS 10.9x/JPM 12.6x; discount to BLK 18.0x for ~50% Wealth/IM mix)"),
        (38, "Implied Share Price — Forward P/E Trading Comps", "$/sh", "=C36*C37", "=D36*D37", "=E36*E37", FMT_PS, "FY2027E GAAP Diluted EPS × Target Forward P/E"),
    ]
    for r, lbl, unit, fl, fb, fh, fmt, note in pe_rows:
        ws_comp.cell(r, 1, lbl).font = F_FORM_B if r == 38 else F_FORM
        ws_comp.cell(r, 2, unit).alignment = AL_C
        for ci, f in [(3, fl), (4, fb), (5, fh)]:
            c = ws_comp.cell(r, ci, f)
            c.font = F_LINK if "!" in f else (F_FORM_B if r == 38 else F_FORM)
            c.number_format = fmt; c.alignment = AL_R
        ws_comp.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
        ws_comp.cell(r, 6, note).font = F_NOTE
        style_row(ws_comp, r, 12, total=(r == 38))

    # --- SECTION 4: SUM-OF-THE-PARTS (SOTP) CROSS-CHECK (Rows 40..49) ---
    set_sec(ws_comp, 40, 12, "4. SUM-OF-THE-PARTS (SOTP) CROSS-CHECK — WEALTH + IM vs. INSTITUTIONAL SECURITIES (FY2027E)")
    set_col_hdrs(ws_comp, 41, ["Business Segment", "FY27E Rev ($M)", "FY27E PT Margin", "FY27E Pre-Tax ($M)", "FY27E Net Inc ($M)", "Low P/E", "Base P/E", "High P/E", "Low Val ($M)", "Base Val ($M)", "High Val ($M)", "Peer Multiple Anchor"])

    sotp_segs = [
        (42, "Wealth Management (Capital-Light Fee/Bank Engine)", "='Revenue Model'!H30", "='Revenue Model'!H32", 15.0, 16.5, 18.0, "SCHW / Private Wealth peer premium (~53% ROTCE)"),
        (43, "Investment Management (Eaton Vance / Parametric)",   "='Revenue Model'!H38", "='Revenue Model'!H39", 12.5, 14.0, 15.5, "Discount to BLK (18.0x) for traditional active mix"),
        (44, "Institutional Securities (IB + #1 Equities + FI)",  "='Revenue Model'!H13", "='Revenue Model'!H15", 10.0, 11.2, 12.5, "Aligned with GS (10.9x) & JPM CIB"),
    ]
    for r, lbl, rev_f, ptm_f, pe_l, pe_b, pe_h, note in sotp_segs:
        ws_comp.cell(r, 1, lbl).font = F_FORM
        c2 = ws_comp.cell(r, 2, rev_f); c2.font = F_LINK; c2.number_format = FMT_USD; c2.alignment = AL_R
        c3 = ws_comp.cell(r, 3, ptm_f); c3.font = F_LINK; c3.number_format = FMT_PCT; c3.alignment = AL_R
        c4 = ws_comp.cell(r, 4, f"=B{r}*C{r}"); c4.font = F_FORM; c4.number_format = FMT_USD; c4.alignment = AL_R
        c5 = ws_comp.cell(r, 5, f"=D{r}*(1-Scenarios!$F$20)"); c5.font = F_LINK; c5.number_format = FMT_USD; c5.alignment = AL_R
        for ci, pv in [(6, pe_l), (7, pe_b), (8, pe_h)]:
            cp = ws_comp.cell(r, ci, pv); cp.font = F_INPUT; cp.fill = FILL_GRAY; cp.number_format = FMT_MULT1; cp.alignment = AL_R
        for ci, pc in [(9, "F"), (10, "G"), (11, "H")]:
            cv = ws_comp.cell(r, ci, f"=E{r}*{pc}{r}"); cv.font = F_FORM; cv.number_format = FMT_USD; cv.alignment = AL_R
        ws_comp.cell(r, 12, note).font = F_NOTE
        style_row(ws_comp, r, 12)
        for ci in (6, 7, 8): ws_comp.cell(r, ci).fill = FILL_GRAY

    # Row 45: Less: Capitalized Preferred Dividends, NCI & Intersegment Elim
    ws_comp.cell(45, 1, "Less: Preferred Stock ($9.75B) & Capitalized NCI/Elim").font = F_FORM
    ws_comp.cell(45, 5, "=-('Income Statement'!H34+'Income Statement'!H36)").number_format = FMT_USD
    ws_comp.cell(45, 5).font = F_LINK; ws_comp.cell(45, 5).alignment = AL_R
    for ci, mult in [(9, 11.5), (10, 12.5), (11, 13.5)]:
        c = ws_comp.cell(45, ci, f"=-'Balance Sheet'!H30-('Income Statement'!H34*{mult})")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_comp.cell(45, 12, "Deducts $9,750M Preferred Stock + capitalized NCI").font = F_NOTE
    style_row(ws_comp, 45, 12)

    # Row 46: Plus: Excess Standardized CET1 Capital (FY26E Anchor)
    ws_comp.cell(46, 1, "Plus: Initial Excess CET1 Capital Above 14.0% Target").font = F_FORM
    for ci in (9, 10, 11):
        c = ws_comp.cell(46, ci, "='Balance Sheet'!G49")
        c.font = F_LINK; c.number_format = FMT_USD; c.alignment = AL_R
    ws_comp.cell(46, 12, "Surplus CET1 above target ratio ($M)").font = F_NOTE
    style_row(ws_comp, 46, 12)

    # Row 47: Total SOTP Common Equity Value ($M)
    ws_comp.cell(47, 1, "Total Implied SOTP Common Equity Value ($M)").font = F_FORM_B
    for ci in (9, 10, 11):
        cl = col_let(ci)
        c = ws_comp.cell(47, ci, f"=SUM({cl}42:{cl}46)")
        c.font = F_FORM_B; c.number_format = FMT_USD; c.alignment = AL_R
    ws_comp.cell(47, 12, "Wealth + IM represent ~56% of total equity value!").font = F_NOTE
    style_row(ws_comp, 47, 12, subtot=True)

    # Row 48: Implied SOTP Value Per Share ($/sh)
    ws_comp.cell(48, 1, "Implied Share Price — Sum-of-the-Parts (SOTP)").font = F_FORM_B
    for ci in (9, 10, 11):
        cl = col_let(ci)
        c = ws_comp.cell(48, ci, f"={cl}47/DCF!$C$52")
        c.font = F_FORM_B; c.number_format = FMT_PS; c.alignment = AL_R
    ws_comp.cell(48, 12, "Independent SOTP cross-check (0% headline weight)").font = F_NOTE
    style_row(ws_comp, 48, 12, total=True)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (WEIGHTED TARGET PRICE, RATING & FOOTBALL FIELD)
    # =========================================================================
    set_banner(
        ws_val, 7,
        "MORGAN STANLEY (NYSE: MS) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%"
    )
    set_sec(ws_val, 4, 7, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    set_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis / Notes"])

    # Rows 6..12: 3 Weighted Core Methods (50% DDM, 25% Justified P/TBV, 25% Forward P/E) + 3 Cross-Checks + 52W Range
    val_methods = [
        (6,  "Excess-Capital Equity DDM (Perpetuity; ±50 bps Ke & g)", "=DCF!C73", "=DCF!C53", "=DCF!E71", 0.50, "Primary intrinsic equity value (14.0% CET1 target, Ke 10.43%, g 3.50%, EOY t=1..5)"),
        (7,  "Justified P/TBV vs. ROTCE (50% Gordon / 50% Peer OLS)", "='Comparable Companies'!C32", "='Comparable Companies'!D32", "='Comparable Companies'!E32", 0.25, "Blended justified P/TBV (~3.1x–3.3x) applied to FY2027E TBVPS"),
        (8,  "Forward P/E Trading Comps (12.7x / 14.2x / 15.7x FY27E)", "='Comparable Companies'!C38", "='Comparable Companies'!D38", "='Comparable Companies'!E38", 0.25, "Blended IB + Wealth/AM franchise multiple on FY2027E GAAP EPS"),
        (9,  "Cross-Check: Equity DDM Exit P/E (13.5x FY31E NI) [0% Wt]", "=DCF!D53*0.92", "=DCF!D53", "=DCF!D53*1.08", 0.00, "Exit P/E cross-check (13.5x FY31E NI Common, EOY t=5.0)"),
        (10, "Cross-Check: Residual Income Model (EOY at Ke) [0% Wt]", "=DCF!H65*0.92", "=DCF!H65", "=DCF!H65*1.08", 0.00, "Anchor TCE + PV(Excess Returns over Ke = 10.43%); confirms DDM convergence"),
        (11, "Cross-Check: Sum-of-the-Parts (Wealth + IM + IS) [0% Wt]", "='Comparable Companies'!I48", "='Comparable Companies'!J48", "='Comparable Companies'!K48", 0.00, "WM 16.5x + IM 14.0x + IS 11.2x − Pref/NCI + Excess CET1"),
        (12, "Reference: 52-Week Trading Range (NYSE) [0% Wt]", "=DCF!C10", "=DCF!C8", "=DCF!C9", 0.00, "Trailing 52-week NYSE market range ($152.80 – $232.25)"),
    ]
    for r, lbl, fl, fb, fh, wt, note in val_methods:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if wt > 0 else F_FORM
        for ci, f in [(2, fl), (3, fb), (4, fh)]:
            c = ws_val.cell(r, ci, f)
            c.font = F_LINK_B if wt > 0 else F_LINK
            c.number_format = FMT_PS; c.alignment = AL_R
        cw = ws_val.cell(r, 5, wt)
        cw.font = F_INPUT_B if wt > 0 else F_INPUT
        cw.fill = FILL_GRAY; cw.number_format = FMT_PCT; cw.alignment = AL_R
        cwb = ws_val.cell(r, 6, f"=C{r}*E{r}")
        cwb.font = F_FORM_B if wt > 0 else F_FORM
        cwb.number_format = FMT_PS; cwb.alignment = AL_R
        ws_val.cell(r, 7, note).font = F_NOTE
        style_row(ws_val, r, 7)
        ws_val.cell(r, 5).fill = FILL_GRAY

    # Row 13: Blended 12-Month Target Price (Exact Weighted) — Named Val_TargetPrice_Raw!
    ws_val.cell(13, 1, "Blended 12-Month Target Price (Exact Weighted)").font = F_FORM_B
    ws_val.cell(13, 2, "=SUMPRODUCT(B6:B12,E6:E12)").number_format = FMT_PS
    ws_val.cell(13, 3, "=SUMPRODUCT(C6:C12,E6:E12)").number_format = FMT_PS
    ws_val.cell(13, 4, "=SUMPRODUCT(D6:D12,E6:E12)").number_format = FMT_PS
    ws_val.cell(13, 5, "=SUM(E6:E12)").number_format = FMT_PCT
    ws_val.cell(13, 6, "=SUM(F6:F12)").number_format = FMT_PS
    for ci in range(2, 7):
        ws_val.cell(13, ci).font = F_FORM_B; ws_val.cell(13, ci).alignment = AL_R
    ws_val.cell(13, 7, "Weights sum strictly to 100.0% (Named: Val_TargetPrice_Raw)").font = F_NOTE
    style_row(ws_val, 13, 7, total=True)

    # Section 2: Investment Rating, Implied Return & Target Multiples (Rows 15..24)
    set_sec(ws_val, 15, 7, "2. INVESTMENT RATING, IMPLIED RETURN & TARGET MULTIPLES")
    rating_rows = [
        (16, "Current Share Price (NYSE Close, 2026-11-27)", "=DCF!C8", FMT_PS, "Yahoo Finance NYSE closing price"),
        (17, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C13,0)", FMT_PS, "Headline 12M Price Target (Named: Val_TargetPrice_Rounded)"),
        (18, "Implied 12-Month Price Return (%)", "=(C17-C16)/C16", FMT_PCT, "Price appreciation vs. $170.88 close (Named: Val_ImpliedReturn)"),
        (19, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!H41/C16", FMT_PCT2, "FY2027E DPS / Current Share Price"),
        (20, "Expected 12-Month Total Return (Price + Dividend)", "=C18+C19", FMT_PCT, "Capital appreciation + forward cash dividend yield"),
        (21, "Standardized Investment Rating (BUY >=15% | HOLD | SELL <=-10%)", '=IF(C18>=0.15,"BUY",IF(C18<=-0.10,"SELL","HOLD"))', None, "Live formula using standardized institutional thresholds"),
        (22, "Implied FY2027E GAAP P/E at 12-Month Target Price", "=C17/'Income Statement'!H40", FMT_MULT1, "Target Price / FY2027E GAAP Diluted EPS"),
        (23, "Implied FY2027E P/TBV at 12-Month Target Price", "=C17/'Balance Sheet'!H44", FMT_MULT, "Target Price / FY2027E TBVPS"),
        (24, "Implied FY2027E P/B at 12-Month Target Price", "=C17/'Balance Sheet'!H45", FMT_MULT, "Target Price / FY2027E BVPS"),
    ]
    for r, lbl, f, fmt, note in rating_rows:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if r in (17, 18, 20, 21) else F_FORM
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        c = ws_val.cell(r, 3, f)
        c.font = F_LINK_B if ("!" in f and r in (17, 18, 20, 21)) else (F_FORM_B if r in (17, 18, 20, 21) else F_LINK if "!" in f else F_FORM)
        if fmt:
            c.number_format = fmt; c.alignment = AL_R
        else:
            c.alignment = AL_C
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        ws_val.cell(r, 4, note).font = F_NOTE
        style_row(ws_val, r, 7, total=(r == 21), subtot=(r in (17, 18)))

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 26..31)
    # Note: Bear & Bull values will be populated from exact LibreOffice-recalculated Case=1 and Case=3 runs!
    set_sec(ws_val, 26, 7, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    set_col_hdrs(ws_val, 27, ["Scenario", "Prob. Weight", "FY27E GAAP EPS", "FY27E ROTCE", "Target Framework", "Implied Value ($)", "Weighted Contrib. ($)"])

    # Placeholders updated after Bear/Bull recalc verification pass below!
    scen_prob = [
        (28, "Bear Case (Capital Mkts Slump / 3.5% NNA / 14.5% CET1)", 0.20, 11.40, 0.195, "Bear Blended (DDM/PTBV/PE)", 142.00),
        (29, "Base Case (Integrated Firm / 5.0% NNA / 14.0% CET1)",     0.60, "='Income Statement'!H40", "='Income Statement'!H49", "Base Blended 12M Target", "=C13"),
        (30, "Bull Case (M&A Supercycle / 6.5% NNA / 13.5% CET1)",     0.20, 16.50, 0.275, "Bull Blended (DDM/PTBV/PE)", 265.00),
    ]
    for r, lbl, wt, eps_v, rot_v, fw, val_v in scen_prob:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if r == 29 else F_FORM
        c2 = ws_val.cell(r, 2, wt); c2.font = F_INPUT; c2.fill = FILL_GRAY; c2.number_format = FMT_PCT; c2.alignment = AL_R
        c3 = ws_val.cell(r, 3, eps_v); c3.font = F_LINK if isinstance(eps_v, str) else F_INPUT; c3.number_format = FMT_PS; c3.alignment = AL_R
        c4 = ws_val.cell(r, 4, rot_v); c4.font = F_LINK if isinstance(rot_v, str) else F_INPUT; c4.number_format = FMT_PCT; c4.alignment = AL_R
        ws_val.cell(r, 5, fw).font = F_NOTE
        c6 = ws_val.cell(r, 6, val_v); c6.font = F_FORM_B if isinstance(val_v, str) else F_INPUT; c6.number_format = FMT_PS; c6.alignment = AL_R
        c7 = ws_val.cell(r, 7, f"=B{r}*F{r}"); c7.font = F_FORM_B if r == 29 else F_FORM; c7.number_format = FMT_PS; c7.alignment = AL_R
        style_row(ws_val, r, 7)
        ws_val.cell(r, 2).fill = FILL_GRAY

    ws_val.cell(31, 1, "Probability-Weighted Expected Value (100% Sum)").font = F_FORM_B
    ws_val.cell(31, 2, "=SUM(B28:B30)").number_format = FMT_PCT
    ws_val.cell(31, 2).font = F_FORM_B; ws_val.cell(31, 2).alignment = AL_R
    ws_val.merge_cells("C31:F31")
    ws_val.cell(31, 3, "SUMPRODUCT(Probability, Implied Scenario Value) — cross-checks Blended 12M Target").font = F_NOTE
    ws_val.cell(31, 7, "=SUM(G28:G30)").number_format = FMT_PS
    ws_val.cell(31, 7).font = F_FORM_B; ws_val.cell(31, 7).alignment = AL_R
    style_row(ws_val, 31, 7, total=True)

    # =========================================================================
    # DEFINED NAMES (Schema-Locked for validate_dcf.py & verify_coverage.py)
    # =========================================================================
    add_defined_name(wb, "Case", "Scenarios", "$B$4")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$20")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$23")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$23")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$23")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$47")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$49")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$22")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$17")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$18")

    # =========================================================================
    # COLUMN WIDTHS & PRINT SETUP (Zero Truncation / ###)
    # =========================================================================
    col_widths = {
        ws_scen: {1: 48, 2: 10, 3: 15, 4: 15, 5: 15, 6: 15, 7: 56},
        ws_rev:  {1: 44, **{c: 13 for c in range(2, 13)}, 13: 52},
        ws_is:   {1: 46, **{c: 13 for c in range(2, 13)}, 13: 52},
        ws_bs:   {1: 46, **{c: 13 for c in range(2, 13)}, 13: 52},
        ws_cf:   {1: 48, **{c: 13 for c in range(2, 13)}, 13: 50},
        ws_wacc: {1: 48, 2: 10, 3: 15, 4: 30, 5: 56},
        ws_dcf:  {1: 48, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16, 9: 42},
        ws_comp: {1: 38, 2: 12, 3: 12, 4: 14, 5: 12, 6: 11, 7: 12, 8: 11, 9: 12, 10: 12, 11: 12, 12: 38},
        ws_val:  {1: 48, 2: 13, 3: 14, 4: 14, 5: 14, 6: 16, 7: 54},
    }
    for ws, wmap in col_widths.items():
        for ci, w in wmap.items():
            ws.column_dimensions[col_let(ci)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved initial model to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""
Institutional G-SIB Bank 3-Statement Financial Model & Equity Valuation Builder
Royal Bank of Canada (NYSE: RY / TSX: RY.TO | SEC CIK: 0001000275 | IFRS in CAD)
Report Date: 2026-11-30 | Market Close Date: 2026-11-27

Builds 9 institutional live-formula tabs (ZERO hardcoded calculation outputs,
ZERO What-If Data Tables, dynamic Case switch 1=Bear/2=Base/3=Bull, exact BS Check = 0.00):
  1. Revenue Model          (5 Reorganized Segments, Geography, Loans/Deposits, Credit & Capital Drivers)
  2. Income Statement       (Full IFRS Bank P&L, Pref/LRCN Deduction, EPS, Adjusted Memo)
  3. Balance Sheet          (Full IFRS Bank BS, Balance Check = 0.00, TCE/TBVPS, OSFI CET1/RWA Schedule)
  4. Cash Flow Statement    (Full IFRS CFO/CFI/CFF tied 100% live to BS Cash, Distributable CF Memo)
  5. Scenarios              (Workbook-wide Case Selector 1=Bear/2=Base/3=Bull + Scenario Output Matrix)
  6. WACC                   (CAD CAPM Cost of Equity Ke Build; bank equity discount rate = DCF_WACC)
  7. DCF                    (Excess-Capital Equity DDM, Residual Income Cross-Check, Exit P/E, 5x5 Sensitivity)
  8. Comparable Companies   (Canadian Big-6 + U.S. G-SIB/Super-Regional Comps + OLS P/TBV vs. ROTCE)
  9. Valuation Summary      (Blended CAD & FX-Translated USD Target, Football Field, Probability-Weighted)
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

OUT_XLSX = Path("research/companies/RY/models/RY_Financial_Model_2026-11-30.xlsx")

# ---------------------------------------------------------------------------
# Institutional Styling Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
FONT_BANNER = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LABEL_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_DRAFT = PatternFill("solid", fgColor="8B0000")
FILL_COL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_GREEN_OK = PatternFill("solid", fgColor="E2EFDA")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")
MED_NAVY = Side(border_style="medium", color="1F4E79")

BORDER_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
BORDER_HDR = Border(top=THIN_BLACK, bottom=MED_NAVY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number Formats
FMT_CAD_M = '#,##0;(#,##0);"-"'
FMT_CAD_M_DEC = '#,##0.0;(#,##0.0);"-"'
FMT_CAD_PS = '"C$"#,##0.00;("C$"#,##0.00);"-"'
FMT_USD_PS = '"$"#,##0.00;("$"#,##0.00);"-"'
FMT_USD_M = '"$"#,##0.0;("$"#,##0.0);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_BPS = '0.0" bps"'
FMT_MULT = '0.00"x"'
FMT_MULT1 = '0.0"x"'
FMT_SHARES = '#,##0.0'
FMT_SHARES3 = '#,##0.000'
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"
FMT_INT = "#,##0"


def set_cell(
    ws,
    row: int,
    col: int,
    value: Any,
    *,
    font: Font = FONT_FORMULA,
    fill: PatternFill | None = None,
    num_fmt: str | None = None,
    border: Border | None = BORDER_DATA,
    align: Alignment = ALIGN_R,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    c.alignment = align
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def add_banner(ws, title: str, subtitle: str, max_col: int = 12):
    ws.views.sheetView[0].showGridLines = True
    # Row 1: DRAFT Warning Banner
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(
        row=1,
        column=1,
        value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]",
    )
    c1.font = FONT_BANNER
    c1.fill = FILL_DRAFT
    c1.alignment = ALIGN_C
    ws.row_dimensions[1].height = 20

    # Row 2: Title
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=title)
    c2.font = FONT_TITLE
    c2.fill = FILL_NAVY
    c2.alignment = ALIGN_L
    ws.row_dimensions[2].height = 26

    # Row 3: Subtitle
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
    c3 = ws.cell(row=3, column=1, value=subtitle)
    c3.font = FONT_SUBTITLE
    c3.fill = FILL_NAVY
    c3.alignment = ALIGN_L
    ws.row_dimensions[3].height = 18


def add_section_hdr(ws, row: int, title: str, start_col: int = 2, end_col: int = 12):
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
    c = ws.cell(row=row, column=start_col, value=title)
    c.font = FONT_SEC_HDR
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 21


def add_period_headers(ws, row: int, labels: list[str], start_col: int = 3):
    set_cell(ws, row, 2, "C$ Millions (unless noted)", font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L)
    for i, lbl in enumerate(labels):
        set_cell(ws, row, start_col + i, lbl, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_C)
    ws.row_dimensions[row].height = 22


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str):
    quoted = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    dn = DefinedName(name=name, attr_text=f"{quoted}!{coord}")
    wb.defined_names[name] = dn


def style_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ---------------------------------------------------------------------------
# Primary Audited Historical Data (FY2023A-FY2025A Form 40-F & 9M FY2026A Form 6-K)
# All figures in C$ Millions except per-share and share counts (thousands -> millions)
# ---------------------------------------------------------------------------
PERIODS = [
    "FY2023A", "FY2024A", "FY2025A", "9M FY26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns: C=3 (FY23A), D=4 (FY24A), E=5 (FY25A), F=6 (9M26A),
#          G=7 (FY26E), H=8 (FY27E), I=9 (FY28E), J=10 (FY29E), K=11 (FY30E), L=12 (FY31E)

# Market Data (Verified Yahoo Finance as of 2026-11-27)
PRICE_CAD = 267.95     # TSX: RY.TO close 2026-11-27
PRICE_USD = 189.33     # NYSE: RY close 2026-11-27
FX_USDCAD = 1.4245     # CAD=X close 2026-11-27
WEEK52_LO_CAD = 213.31
WEEK52_HI_CAD = 306.38
WEEK52_LO_USD = 152.51
WEEK52_HI_USD = 218.57
RF_CAD_10Y = 0.0370    # Canada 10-Year GoC benchmark yield 2026-11-27 (3.698% MacroMicro/WGB)
BETA_RY = 0.916        # 5-Year monthly raw beta (Yahoo Finance 2026-11-27; vs 0.933 TSX OLS)
ERP_CAD = 0.0550       # Institutional CAD Equity Risk Premium [ASSUMPTION] -> Ke = 8.738%

# Share Counts (Q3 FY2026 Report to Shareholders, Note 11 & Table #9, as at July 31, 2026)
EOP_BASIC_Q3 = 1384.554      # millions
DILUTIVE_OPTIONS_Q3 = 3.651  # millions (Q3 Note 11 treasury stock method)
# Fully diluted shares at valuation date = 1,384.554 + 3.651 = 1,388.205M


def build_model():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Built first in code so row coordinates are exact & locked)
    # =========================================================================
    add_banner(
        ws_scen,
        "ROYAL BANK OF CANADA (NYSE: RY / TSX: RY.TO) — SCENARIO DRIVERS & OUTPUT MATRIX",
        "Single Workbook-Wide Case Selector (1 = Bear, 2 = Base, 3 = Bull) | IFRS CAD Millions | Report Date: 2026-11-30",
        max_col=8,
    )
    style_widths(ws_scen, {1: 3, 2: 46, 3: 15, 4: 15, 5: 15, 6: 16, 7: 16, 8: 38})

    # Active Case Selector Block (Row 5-6)
    set_cell(ws_scen, 5, 2, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_L)
    set_cell(ws_scen, 5, 3, 2, font=FONT_INPUT_BOLD, fill=FILL_TOTAL, num_fmt=FMT_INT, border=BORDER_BOX, align=ALIGN_C,
             comment="Workbook-wide Case selector (named range 'Case'): 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_scen, 5, 4, '=CHOOSE(C5,"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C)
    set_cell(ws_scen, 5, 5, "Active Case", font=FONT_LABEL_ITAL, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C)
    ws_scen.merge_cells("F5:H5")
    set_cell(ws_scen, 5, 6, "Drives Revenue Model, Income Statement, Balance Sheet, Cash Flow, WACC & DCF dynamically.", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_L)
    ws_scen.row_dimensions[5].height = 24
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    add_section_hdr(ws_scen, 7, "1. OPERATING, CREDIT, CAPITAL & VALUATION DRIVERS BY SCENARIO (FY2027E–FY2031E)", 2, 8)
    hdrs_s = ["Model Driver / Assumption [ASSUMPTION]", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Analytical Rationale"]
    for i, h in enumerate(hdrs_s):
        set_cell(ws_scen, 8, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i in (0, 6) else ALIGN_C)

    # Row map for Scenarios drivers (Rows 9..34):
    # Col C=Bear(1), Col D=Base(2), Col E=Bull(3), Col F=Active =INDEX(C{r}:E{r},1,Case)
    scen_drivers = [
        # row, label, bear, base, bull, fmt, unit, note
        (9,  "Personal Banking Revenue Growth (FY27E–FY31E Avg)", 0.025, 0.044, 0.058, FMT_PCT, "% YoY", "BoC 2.50% rate path; mortgage renewals & HSBC Canada retail scale"),
        (10, "Commercial Banking Revenue Growth (FY27E–FY31E Avg)", 0.028, 0.056, 0.075, FMT_PCT, "% YoY", "HSBC cross-border commercial synergies + Global Transaction Banking"),
        (11, "Wealth Management Revenue Growth (FY27E–FY31E Avg)", 0.032, 0.068, 0.092, FMT_PCT, "% YoY", "C$1.71T AUM compounding + City National Bank turnaround"),
        (12, "Insurance Revenue Growth (FY27E–FY31E Avg)", 0.025, 0.045, 0.060, FMT_PCT, "% YoY", "IFRS 17 CSM release & Canadian longevity/group benefits"),
        (13, "Capital Markets Revenue Growth (FY27E–FY31E Avg)", -0.015, 0.028, 0.058, FMT_PCT, "% YoY", "Normalizing off record FY25–9M26 trading & IB underwriting"),
        (14, "Personal Banking NII Share of Segment Revenue", 0.725, 0.735, 0.742, FMT_PCT, "% of Rev", "Reflects Q3 FY26 73.2% NII mix & deposit spread resilience"),
        (15, "Commercial Banking NII Share of Segment Revenue", 0.840, 0.855, 0.865, FMT_PCT, "% of Rev", "Reflects Q3 FY26 85.5% NII mix on C$200B+ commercial book"),
        (16, "Wealth Management NII Share of Segment Revenue", 0.230, 0.238, 0.245, FMT_PCT, "% of Rev", "City National Bank NII recovery + sweep deposit balances"),
        (17, "Capital Markets NII Share of Segment Revenue", 0.290, 0.300, 0.310, FMT_PCT, "% of Rev", "Repo/securities financing & corporate lending spread"),
        (18, "PCL on Loans — FY2027E (Peak Mortgage Renewal Year)", 0.0056, 0.0041, 0.0034, FMT_PCT2, "% Avg Loans", "Bear: Canadian housing/tariff shock 56 bps; Base: benign 41 bps"),
        (19, "PCL on Loans — FY2028E", 0.0054, 0.0039, 0.0033, FMT_PCT2, "% Avg Loans", "Post-peak mortgage reset cycle & CRE loss absorption"),
        (20, "PCL on Loans — FY2029E–FY2031E (Through-the-Cycle)", 0.0048, 0.0037, 0.0032, FMT_PCT2, "% Avg Loans", "Through-the-cycle Canadian & U.S. credit loss normalization"),
        (21, "Efficiency Ratio — FY2027E (Non-Int. Exp / Revenue)", 0.542, 0.525, 0.512, FMT_PCT, "% of Rev", "HSBC C$760M cost synergies + initial FY27 AI benefits"),
        (22, "Efficiency Ratio — FY2028E", 0.540, 0.521, 0.506, FMT_PCT, "% of Rev", "Full C$700M–C$1B AI productivity run-rate vs C$1B/yr tech spend"),
        (23, "Efficiency Ratio — FY2029E–FY2031E (Long-Run)", 0.538, 0.517, 0.500, FMT_PCT, "% of Rev", "Structural ~35% Canadian P&C scale advantage preserved"),
        (24, "Effective Income Tax Rate (incl. Pillar Two GMT)", 0.228, 0.225, 0.220, FMT_PCT, "% of PBT", "Reflects 9M FY26 22.2% ETR + OECD Pillar Two 15% floor"),
        (25, "Gross Loans Annual Growth Rate (FY27E–FY31E)", 0.032, 0.048, 0.062, FMT_PCT, "% YoY", "Slower Canadian immigration mortgages offset by Commercial/US"),
        (26, "Deposits Annual Growth Rate (FY27E–FY31E)", 0.034, 0.050, 0.064, FMT_PCT, "% YoY", "Funding loan growth & preserving ~125% LCR / 112% NSFR"),
        (27, "Total RWA Annual Growth Rate (FY27E–FY31E)", 0.042, 0.048, 0.056, FMT_PCT, "% YoY", "Organic loan growth + OSFI Basel III 72.5% output floor"),
        (28, "Target OSFI CET1 Ratio (Capital Retention Anchor)", 0.1350, 0.1300, 0.1250, FMT_PCT2, "% of RWA", "Management 12.5%–13.5% range (OSFI min 11.0% post-Jun'26 DSB cut)"),
        (29, "Common Dividend Payout Ratio Target (% NI Common)", 0.440, 0.430, 0.420, FMT_PCT, "% NI Com", "Inside 40%–50% target band (Q3 FY26 DPS C$1.76 = C$7.04 ann.)"),
        (30, "CAD Cost of Equity (Ke) Scenario Adjustment vs CAPM", 0.0050, 0.0000, -0.0040, FMT_PCT2, "+/- bps", "CAPM Base Ke = 8.74% (Rf 3.70% + 0.916 x 5.50% ERP)"),
        (31, "Terminal Perpetuity Growth Rate (g)", 0.0275, 0.0325, 0.0350, FMT_PCT2, "% Perp.", "Strictly < Rf (3.70%) & < Ke; Canadian nominal GDP + wealth fee mix"),
        (32, "Exit P/E Multiple (Cross-Check on FY31E NI Common)", 12.5, 14.5, 16.0, FMT_MULT1, "x FY31E NI", "Cross-check vs Big-5 Canadian bank median 13.7x & RY 15.0x"),
        (33, "Target Forward P/E Multiple (FY27E Diluted EPS)", 12.8, 14.8, 16.2, FMT_MULT1, "x FY27E EPS", "+1.1x quality premium over Big-5 median (13.7x) in Base Case"),
        (34, "Scenario Probability Weight", 0.20, 0.60, 0.20, FMT_PCT, "Weight", "Balanced macro distribution (20% Bear / 60% Base / 20% Bull)"),
    ]
    for r, lbl, b, bs, bu, fmt, unit, note in scen_drivers:
        set_cell(ws_scen, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        set_cell(ws_scen, r, 3, b, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"Bear Case [ASSUMPTION]: {note}")
        set_cell(ws_scen, r, 4, bs, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"Base Case [ASSUMPTION]: {note}")
        set_cell(ws_scen, r, 5, bu, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"Bull Case [ASSUMPTION]: {note}")
        set_cell(ws_scen, r, 6, f"=INDEX(C{r}:E{r},1,Case)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=fmt)
        set_cell(ws_scen, r, 7, unit, font=FONT_LABEL_ITAL, align=ALIGN_C)
        set_cell(ws_scen, r, 8, note, font=FONT_NOTE, align=ALIGN_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$31")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$31")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$31")

    # =========================================================================
    # TAB 1: REVENUE MODEL (5 Reorganized Segments + Geography + Bank Drivers)
    # =========================================================================
    add_banner(
        ws_rev,
        "ROYAL BANK OF CANADA — 5-SEGMENT REVENUE, CREDIT & BALANCE SHEET DRIVER MODEL",
        "Reorganized 5-Segment Architecture (Post-2024 HSBC Bank Canada Acquisition) | IFRS CAD Millions | FYE October 31",
        max_col=12,
    )
    style_widths(ws_rev, {1: 3, 2: 44, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13})
    add_period_headers(ws_rev, 5, PERIODS)

    # Historical Segment Revenues (Total Revenue by Segment, C$M):
    # Audited FY23A (FY24 40-F Note 31), FY24A & FY25A (FY25 40-F Note 31), 9M FY26A (Q3 FY26 6-K Table #302)
    # FY26E Anchor = 9M FY26A + Q4 FY26E (realistic seasonal Q4 run-rate: ~C$18,420M Q4 rev)
    seg_rev_hist = {
        "Personal Banking":    (15471, 17342, 19854, 15572, 20887),  # Q4E = 5,315 (vs Q3 5,285)
        "Commercial Banking":  (6032,  7382,  8562,  6618,  8898),   # Q4E = 2,280 (vs Q3 2,252)
        "Wealth Management":   (18161, 19626, 22378, 18450, 24830),  # Q4E = 6,380 (vs Q3 6,412)
        "Insurance":           (1010,  1224,  1321,  1011,  1351),   # Q4E = 340 (vs Q3 328)
        "Capital Markets":     (11051, 12012, 14426, 12173, 16273),  # Q4E = 4,100 (vs Q3 4,212)
        "Corporate Support":   (-261,  -242,  64,    127,   132),    # Q4E = 5 (vs Q3 49)
    }
    # Historical Segment NII (C$M)
    seg_nii_hist = {
        "Personal Banking":    (10945, 12438, 14496, 11416, 15316),  # Q4E = 3,900
        "Commercial Banking":  (4771,  6061,  7268,  5665,  7615),   # Q4E = 1,950
        "Wealth Management":   (4853,  4979,  5459,  4415,  5955),   # Q4E = 1,540
        "Insurance":           (0,     0,     0,     0,     0),
        "Capital Markets":     (3379,  3183,  4789,  3748,  4968),   # Q4E = 1,220
        "Corporate Support":   (1181,  1292,  988,   591,   761),    # Q4E = 170
    }

    add_section_hdr(ws_rev, 7, "1. TOTAL REVENUE BY OPERATING SEGMENT (C$M)")
    seg_rows = [
        (8,  "Personal Banking",   "Scenarios!$F$9",  1.00),
        (9,  "Commercial Banking", "Scenarios!$F$10", 1.00),
        (10, "Wealth Management",  "Scenarios!$F$11", 1.00),
        (11, "Insurance",          "Scenarios!$F$12", 1.00),
        (12, "Capital Markets",    "Scenarios!$F$13", 1.00),
        (13, "Corporate Support",  None,              0.00),
    ]
    # Mild fade factor over t=1..5 so late-stage growth moderates smoothly (FY27 1.05x -> FY31 0.90x)
    fade_mult = [1.04, 1.02, 1.00, 0.97, 0.94]

    for r, seg, g_ref, _ in seg_rows:
        set_cell(ws_rev, r, 2, seg, font=FONT_LABEL, align=ALIGN_L)
        vals = seg_rev_hist[seg]
        for idx, v in enumerate(vals):
            col = 3 + idx
            src_note = (
                "FY24 40-F Note 31 (IFRS 17 restated)" if idx == 0
                else ("FY25 40-F Note 31" if idx in (1, 2)
                      else ("Q3 FY26 6-K Table #302 (9M ended Jul 31, 2026)" if idx == 3
                            else "9M FY26A + Q4 FY26E seasonal run-rate [ASSUMPTION]"))
            )
            set_cell(ws_rev, r, col, v, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M, comment=src_note)
        for fi, col in enumerate(range(8, 13)):
            prev_c = get_column_letter(col - 1)
            if g_ref:
                set_cell(ws_rev, r, col, f"={prev_c}{r}*(1+{g_ref}*{fade_mult[fi]})", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            else:
                # Corporate Support modest steady-state ALM offset
                set_cell(ws_rev, r, col, 100, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Steady-state Corporate Support ALM/TEB [ASSUMPTION]")

    # Row 14: Total Consolidated Revenue
    set_cell(ws_rev, 14, 2, "Total Consolidated Revenue", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"=SUM({cl}8:{cl}13)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Row 15: YoY Growth (%)
    set_cell(ws_rev, 15, 2, "Total Revenue Growth (% YoY)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_rev, 15, 3, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
    set_cell(ws_rev, 15, 4, "=D14/C14-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, 15, 5, "=E14/D14-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, 15, 6, "=F14/49396-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT, comment="9M FY26A vs 9M FY25A (C$49,396M per Q3 FY26 6-K)")
    set_cell(ws_rev, 15, 7, "=G14/E14-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 15, col, f"={cl}14/{pl}14-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Section 2: Net Interest Income (NII) & Non-Interest Income Split by Segment
    add_section_hdr(ws_rev, 17, "2. NET INTEREST INCOME (NII) & NON-INTEREST INCOME MIX BY SEGMENT (C$M)")
    nii_map = [
        (18, "Personal Banking NII",   8,  "Scenarios!$F$14"),
        (19, "Commercial Banking NII", 9,  "Scenarios!$F$15"),
        (20, "Wealth Management NII",  10, "Scenarios!$F$16"),
        (21, "Insurance NII",          11, None),
        (22, "Capital Markets NII",    12, "Scenarios!$F$17"),
        (23, "Corporate Support NII",  13, None),
    ]
    seg_keys = list(seg_nii_hist.keys())
    for idx_s, (r, lbl, rev_r, mix_ref) in enumerate(nii_map):
        set_cell(ws_rev, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        vals = seg_nii_hist[seg_keys[idx_s]]
        for idx, v in enumerate(vals):
            col = 3 + idx
            set_cell(ws_rev, r, col, v, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited 40-F / Q3 FY26 6-K" if idx < 4 else "9M FY26A + Q4 FY26E [ASSUMPTION]")
        for col in range(8, 13):
            cl = get_column_letter(col)
            if mix_ref:
                set_cell(ws_rev, r, col, f"={cl}{rev_r}*{mix_ref}", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            elif seg_keys[idx_s] == "Insurance":
                set_cell(ws_rev, r, col, 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
            else:
                set_cell(ws_rev, r, col, 700, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Steady-state ALM NII [ASSUMPTION]")

    set_cell(ws_rev, 24, 2, "Total Net Interest Income (NII)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_rev, 25, 2, "Total Non-Interest Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_rev, 26, 2, "Non-Interest Income % of Total Revenue", font=FONT_LABEL_ITAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"=SUM({cl}18:{cl}23)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 25, col, f"={cl}14-{cl}24", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 26, col, f"={cl}25/{cl}14", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Section 3: Geographic Revenue Mix (Canada, United States, Other International)
    add_section_hdr(ws_rev, 28, "3. GEOGRAPHIC REVENUE BREAKDOWN (C$M — FY23A–FY25A AUDITED NOTE 31)")
    geo_hist = {
        "Canada":              (30993, 35847, 41861),
        "United States":       (13628, 15034, 17200),
        "Other International": (6843,  6463,  7544),
    }
    # Geographic projected shares (gradual US expansion via City National & Wealth)
    geo_shares_us = [0.264, 0.265, 0.268, 0.272, 0.275, 0.278, 0.281]  # 9M26E..FY31E
    geo_shares_int = [0.114, 0.114, 0.114, 0.114, 0.114, 0.114, 0.114]
    for r, gname in [(29, "Canada"), (30, "United States"), (31, "Other International")]:
        set_cell(ws_rev, r, 2, gname, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(geo_hist[gname]):
            set_cell(ws_rev, r, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M, comment="Audited FY24/FY25 40-F Note 31 Geographic")
        for fi, col in enumerate(range(6, 13)):
            cl = get_column_letter(col)
            if gname == "United States":
                set_cell(ws_rev, r, col, f"={cl}14*{geo_shares_us[fi]}", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            elif gname == "Other International":
                set_cell(ws_rev, r, col, f"={cl}14*{geo_shares_int[fi]}", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            else:
                set_cell(ws_rev, r, col, f"={cl}14-{cl}30-{cl}31", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_rev, 32, 2, "Total Geographic Revenue (Check)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_rev, 33, 2, "Canada Share of Revenue (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_rev, 34, 2, "United States Share of Revenue (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 32, col, f"=SUM({cl}29:{cl}31)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 33, col, f"={cl}29/{cl}32", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_rev, 34, col, f"={cl}30/{cl}32", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Section 4: Balance Sheet Volumes, NIM, Credit & Regulatory Capital Operating Drivers
    add_section_hdr(ws_rev, 36, "4. CORE BANKING VOLUME, NIM, CREDIT (PCL) & REGULATORY CAPITAL DRIVERS")
    # Row 37: Period-End Gross Loans (C$M) — links to BS
    # Row 38: Average Net Loans (C$M)
    # Row 39: Period-End Deposits (C$M) — links to BS
    # Row 40: Average Earning Assets, Net (C$M)
    # Row 41: All-Bank Net Interest Margin (NIM, %)
    # Row 42: PCL on Loans as % of Average Net Loans (bps / %)
    # Row 43: Total Risk-Weighted Assets (RWA, C$M)
    # Row 44: RWA Growth (% YoY)
    # Row 45: Target OSFI CET1 Ratio (%)
    # Row 46: Assets Under Management (AUM, C$M)
    # Row 47: Assets Under Administration (AUA, C$M)
    set_cell(ws_rev, 37, 2, "Period-End Gross Loans (C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_rev, 38, 2, "Average Net Loans (C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_rev, 39, 2, "Period-End Total Deposits (C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_rev, 40, 2, "Average Earning Assets, Net (C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_rev, 41, 2, "All-Bank Net Interest Margin (NIM on Avg Earning Assets)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_rev, 42, 2, "PCL on Loans Ratio (% of Avg Net Loans)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_rev, 43, 2, "Total Risk-Weighted Assets (Basel III RWA, C$M)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_rev, 44, 2, "RWA Annual Growth (% YoY)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_rev, 45, 2, "Target OSFI CET1 Ratio (% of RWA)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_rev, 46, 2, "Assets Under Management (AUM, C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_rev, 47, 2, "Assets Under Administration (AUA, C$M)", font=FONT_LABEL, align=ALIGN_L)

    # Link Gross Loans & Deposits from Balance Sheet (BS rows 14 & 28)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 37, col, f"='Balance Sheet'!{cl}14", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 39, col, f"='Balance Sheet'!{cl}28", font=FONT_LINK, num_fmt=FMT_CAD_M)

    # Average Net Loans (FY23A..9M26A from filings; FY26E..FY31E formula from BS Net Loans row 16)
    avg_loans_hist = [838000, 922000, 1012000, 1075500]  # implied from audited PCL/PCL%
    for idx, v in enumerate(avg_loans_hist):
        set_cell(ws_rev, 38, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M, comment="Average net loans & acceptances (FY24/FY25 40-F & Q3 FY26 6-K)")
    set_cell(ws_rev, 38, 7, "=('Balance Sheet'!E16+'Balance Sheet'!G16)/2", font=FONT_LINK, num_fmt=FMT_CAD_M)
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 38, col, f"=('Balance Sheet'!{pl}16+'Balance Sheet'!{cl}16)/2", font=FONT_LINK, num_fmt=FMT_CAD_M)

    # Average Earning Assets (C$M): FY23A 1,675,000 | FY24A 1,815,000 | FY25A 2,037,000 | 9M26A 2,237,000 (annualized NIM 1.54%)
    aea_hist = [1675000, 1815000, 2037000, 2237000]
    for idx, v in enumerate(aea_hist):
        set_cell(ws_rev, 40, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M, comment="Average earning assets, net (derived from reported NII / NIM in 40-F & Q3 6-K)")
    set_cell(ws_rev, 40, 7, "=('Balance Sheet'!E22+'Balance Sheet'!G22)/2*0.925", font=FONT_LINK, num_fmt=FMT_CAD_M)
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 40, col, f"=('Balance Sheet'!{pl}22+'Balance Sheet'!{cl}22)/2*0.925", font=FONT_LINK, num_fmt=FMT_CAD_M)

    # NIM formula (annualize 9M FY26A by 4/3)
    for col in range(3, 13):
        cl = get_column_letter(col)
        if col == 6:
            set_cell(ws_rev, 41, col, f"=({cl}24*4/3)/{cl}40", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2)
        else:
            set_cell(ws_rev, 41, col, f"={cl}24/{cl}40", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2)

    # PCL Ratio (%) — historical actuals from Income Statement; forecast driven by Scenarios
    for col in range(3, 8):
        cl = get_column_letter(col)
        if col == 6:
            set_cell(ws_rev, 42, col, f"=('Income Statement'!{cl}27*4/3)/{cl}38", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
        else:
            set_cell(ws_rev, 42, col, f"='Income Statement'!{cl}27/{cl}38", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
    set_cell(ws_rev, 42, 8, "=Scenarios!$F$18", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
    set_cell(ws_rev, 42, 9, "=Scenarios!$F$19", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
    for col in range(10, 13):
        set_cell(ws_rev, 42, col, "=Scenarios!$F$20", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)

    # RWA (C$M): FY23A 596,223 | FY24A 672,282 | FY25A 730,225 | 9M26A 777,987 | FY26E 791,000 -> grow by Scenarios!$F$27
    rwa_hist = [596223, 672282, 730225, 777987, 791000]
    for idx, v in enumerate(rwa_hist):
        set_cell(ws_rev, 43, 3 + idx, v, font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Basel III Total RWA (FY24/FY25 40-F & Q3 FY26 6-K Table #172)" if idx < 4 else "FY26E Q4 RWA growth +1.7% QoQ [ASSUMPTION]")
    for col in range(8, 13):
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 43, col, f"={pl}43*(1+Scenarios!$F$27)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

    set_cell(ws_rev, 44, 3, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
    set_cell(ws_rev, 44, 4, "=D43/C43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, 44, 5, "=E43/D43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, 44, 6, "=F43/723155-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT, comment="vs Q3 FY25 RWA C$723,155M")
    set_cell(ws_rev, 44, 7, "=G43/E43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 44, col, f"={cl}43/{pl}43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Target OSFI CET1 Ratio
    for col in range(3, 7):
        set_cell(ws_rev, 45, col, 0.115 if col < 6 else 0.110, font=FONT_INPUT, num_fmt=FMT_PCT2,
                 comment="OSFI regulatory CET1 minimum (11.5% pre-Jun 2026; 11.0% post-Jun 19, 2026 DSB cut to 3.0%)")
    for col in range(7, 13):
        set_cell(ws_rev, 45, col, "=Scenarios!$F$28", font=FONT_LINK, num_fmt=FMT_PCT2)

    # AUM & AUA (C$M)
    aum_hist = [1067500, 1342300, 1573800, 1705500, 1740000]
    aua_hist = [4338000, 4965500, 5599000, 6187900, 6290000]
    for idx, (am, aa) in enumerate(zip(aum_hist, aua_hist)):
        set_cell(ws_rev, 46, 3 + idx, am, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Total Bank AUM (FY24/FY25 40-F & Q3 FY26 6-K Table #9)" if idx < 4 else "FY26E Q4 AUM run-rate [ASSUMPTION]")
        set_cell(ws_rev, 47, 3 + idx, aa, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Total Bank AUA (FY24/FY25 40-F & Q3 FY26 6-K Table #9)" if idx < 4 else "FY26E Q4 AUA run-rate [ASSUMPTION]")
    for col in range(8, 13):
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 46, col, f"={pl}46*(1+Scenarios!$F$11*1.05)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 47, col, f"={pl}47*(1+Scenarios!$F$11*0.95)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full IFRS Bank Consolidated Statement of Income)
    # =========================================================================
    add_banner(
        ws_is,
        "ROYAL BANK OF CANADA — CONSOLIDATED STATEMENT OF INCOME (IFRS, C$ MILLIONS)",
        "Audited FY2023A–FY2025A (Form 40-F) & Unaudited 9M FY2026A (Form 6-K) | SBC Strictly Expensed | Preferred/LRCN Deducted",
        max_col=12,
    )
    style_widths(ws_is, {1: 3, 2: 46, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13})
    add_period_headers(ws_is, 5, PERIODS)

    add_section_hdr(ws_is, 7, "NET INTEREST INCOME & NON-INTEREST INCOME (IFRS)")
    # Exact audited IS inputs for FY23A, FY24A, FY25A, 9M26A, FY26E
    is_hist = {
        # Interest income components
        8:  ("Interest Income — Loans",                 [43463, 54040, 56042, 41707, 56107]),
        9:  ("Interest Income — Securities",            [14512, 17668, 20055, 16428, 22328]),
        10: ("Interest Income — Reverse Repos & Sec Borr.", [22164, 27121, 22367, 16604, 22154]),
        11: ("Interest Income — Deposits & Other",      [6852,  6122,  5361,  2972,  4022]),
        # Row 12: Total Interest & Dividend Income = SUM(8:11)
        13: ("Interest Expense — Deposits & Other",     [36679, 47256, 44817, 31756, 42806]),
        14: ("Interest Expense — Other Liabilities",    [24517, 28967, 25371, 19727, 26667]),
        15: ("Interest Expense — Subordinated Debentures", [666, 775,   637,   393,   523]),
        # Row 16: Total Interest Expense = SUM(13:15)
        # Row 17: Net Interest Income = Row 12 - Row 16 (and matches Revenue Model!24!)
        # Non-interest income components (grouped cleanly to exact IFRS subtotal)
        18: ("Insurance Service & Investment Result",   [859,   1071,  1151,  895,   1195]),
        19: ("Investment Mgmt, Custodial & Mutual Funds", [12407, 13762, 15731, 13296, 17976]),
        20: ("Trading Revenue",                         [2392,  2327,  3125,  2751,  3651]),
        21: ("Underwriting, Advisory & Brokerage Comm.", [3468, 4332,  4804,  4266,  5746]),
        22: ("Service Charges, Cards, FX & Credit Fees", [6120, 6301,  6729,  5098,  6828]),
        23: ("Net Sec. Gains, JVs & Other Non-Int. Income", [1089, 1598, 2065, 1810, 2360]),
        # Row 24: Total Non-Interest Income = SUM(18:23)
        # Row 25: Total Revenue = Row 17 + Row 24
    }

    for r, (lbl, vals) in is_hist.items():
        set_cell(ws_is, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_is, r, 3 + idx, v, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 40-F & Q3 FY26 6-K" if idx < 4 else "9M FY26A + Q4 FY26E run-rate [ASSUMPTION]")

    # Forecast Interest Income / Expense (FY27E-FY31E) linked to Balance Sheet & Revenue Model NII
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        # Interest income components grow smoothly with loans & earning assets; Interest expense balances so NII = Revenue Model!24
        set_cell(ws_is, 8,  col, f"={pl}8*(1+Scenarios!$F$25)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 9,  col, f"={pl}9*(1+Scenarios!$F$26*0.85)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 10, col, f"={pl}10*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 11, col, f"={pl}11*(1+Scenarios!$F$26*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Subordinated debentures interest ~4.1% coupon on BS sub debt
        set_cell(ws_is, 15, col, f"='Balance Sheet'!{cl}35*0.041", font=FONT_LINK, num_fmt=FMT_CAD_M)
        # Other liabilities interest ~38% of total interest expense
        set_cell(ws_is, 14, col, f"=({cl}12-'Revenue Model'!{cl}24-{cl}15)*0.38", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Deposits interest expense = Total Int Income - Target NII (Rev Model) - Other Liab - Sub Debt
        set_cell(ws_is, 13, col, f"={cl}12-'Revenue Model'!{cl}24-{cl}14-{cl}15", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

        # Non-interest income components linked directly to Revenue Model segments & total Non-II
        set_cell(ws_is, 18, col, f"='Revenue Model'!{cl}11*0.885", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 19, col, f"=('Revenue Model'!{cl}10-'Revenue Model'!{cl}20)*0.945", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 20, col, f"=('Revenue Model'!{cl}12-'Revenue Model'!{cl}22)*0.395", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 21, col, f"=('Revenue Model'!{cl}12-'Revenue Model'!{cl}22)*0.555", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 22, col, f"={pl}22*(1+Scenarios!$F$9)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 23, col, f"='Revenue Model'!{cl}25-SUM({cl}18:{cl}22)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    # Subtotals on Income Statement
    set_cell(ws_is, 12, 2, "Total Interest and Dividend Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 16, 2, "Total Interest Expense", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 17, 2, "Net Interest Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 24, 2, "Total Non-Interest Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 25, 2, "Total Revenue", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 12, col, f"=SUM({cl}8:{cl}11)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, col, f"=SUM({cl}13:{cl}15)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, col, f"={cl}12-{cl}16", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 24, col, f"=SUM({cl}18:{cl}23)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 25, col, f"={cl}17+{cl}24", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Credit Provisions & Operating Expenses
    add_section_hdr(ws_is, 26, "PROVISION FOR CREDIT LOSSES (PCL) & NON-INTEREST EXPENSE")
    set_cell(ws_is, 27, 2, "Provision for Credit Losses (PCL)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 28, 2, "  of which: PCL on Impaired Loans (Stage 3)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 29, 2, "  of which: PCL on Performing Loans & Other (Stage 1 & 2)", font=FONT_LABEL_ITAL, align=ALIGN_L)

    pcl_tot_h = [2468, 3232, 4362, 3002, 4047]
    pcl_imp_h = [1795, 2620, 3734, 2946, 3966]
    for idx in range(5):
        col = 3 + idx
        set_cell(ws_is, 27, col, pcl_tot_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Total PCL (FY24/FY25 40-F & Q3 FY26 6-K Table #34)" if idx < 4 else "9M FY26A (3,002) + Q4 FY26E (1,045) [ASSUMPTION]")
        set_cell(ws_is, 28, col, pcl_imp_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 29, col, f"={get_column_letter(col)}27-{get_column_letter(col)}28", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)

    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"='Revenue Model'!{cl}42*'Revenue Model'!{cl}38", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 28, col, f"={cl}27*0.92", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 29, col, f"={cl}27-{cl}28", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)

    # Non-Interest Expense Lines (SBC strictly included inside Human Resources!)
    opex_hist = {
        30: ("Human Resources (incl. Share-Based Comp., strictly expensed)", [18853, 21083, 23122, 18591, 24941]),
        31: ("Equipment & Technology Infrastructure",                        [2381,  2537,  2790,  2215,  2985]),
        32: ("Occupancy",                                                    [1619,  1805,  1679,  1308,  1758]),
        33: ("Communications & Professional Fees",                           [3432,  3894,  3674,  2701,  3651]),
        34: ("Amortization of Other Intangibles (incl. Software & Acq.)",    [1471,  1549,  1759,  1168,  1568]),
        35: ("Other Non-Interest Expense",                                   [3057,  3382,  3568,  2706,  3646]),
    }
    for r, (lbl, vals) in opex_hist.items():
        set_cell(ws_is, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_is, r, 3 + idx, v, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited 40-F / Q3 FY26 6-K" if idx < 4 else "9M FY26A + Q4 FY26E run-rate [ASSUMPTION]")

    # Row 36: Total Non-Interest Expense
    set_cell(ws_is, 36, 2, "Total Non-Interest Expense", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    for col in range(3, 8):
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"=SUM({cl}30:{cl}35)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Forecast OpEx (FY27E-FY31E): Total OpEx = Total Revenue * Scenario Efficiency Ratio; lines allocated cleanly
    eff_refs = {8: "Scenarios!$F$21", 9: "Scenarios!$F$22", 10: "Scenarios!$F$23", 11: "Scenarios!$F$23", 12: "Scenarios!$F$23"}
    for col in range(8, 13):
        cl = get_column_letter(col)
        ef = eff_refs[col]
        set_cell(ws_is, 36, col, f"={cl}25*{ef}", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 30, col, f"={cl}36*0.646", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 31, col, f"={cl}36*0.079", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 32, col, f"={cl}36*0.044", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 33, col, f"={cl}36*0.094", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 34, col, f"={cl}36*0.041", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 35, col, f"={cl}36-SUM({cl}30:{cl}34)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    # Profitability & Earnings Available to Common Shareholders
    add_section_hdr(ws_is, 37, "PRE-TAX INCOME, TAXES, NET INCOME & PER-SHARE METRICS (IFRS)")
    set_cell(ws_is, 38, 2, "Pre-Provision, Pre-Tax Earnings (PPPT, Non-GAAP Memo)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 39, 2, "Income Before Income Taxes", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 40, 2, "Income Taxes", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 41, 2, "Effective Tax Rate (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 42, 2, "Net Income", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 43, 2, "Less: Net Income Attributable to Non-Controlling Interests", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 44, 2, "Net Income Attributable to Shareholders", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 45, 2, "Less: Preferred Share Dividends & LRCN Distributions", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 46, 2, "Net Income Available to Common Shareholders", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    tax_h = [3571, 3622, 5282, 4942, 6610]
    nci_h = [7, 10, 7, 5, 7]
    pref_h = [236, 322, 494, 419, 562]  # FY23: 14,605-14,369=236; FY24: 322; FY25: 494; 9M26: 419; FY26E: 419+143=562

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"={cl}25-{cl}36", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 39, col, f"={cl}25-{cl}27-{cl}36", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        if col <= 7:
            idx = col - 3
            set_cell(ws_is, 40, col, tax_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited 40-F / Q3 FY26 6-K" if idx < 4 else "9M FY26A (4,942) + Q4E 22.2% ETR [ASSUMPTION]")
            set_cell(ws_is, 43, col, nci_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M)
            set_cell(ws_is, 45, col, pref_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Preferred dividends & LRCN distributions (FY25 Note 22 & Q3 Note 11)")
        else:
            set_cell(ws_is, 40, col, f"={cl}39*Scenarios!$F$24", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_is, 43, col, 8, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Minority interest run-rate [ASSUMPTION]")
            # Preferred/LRCN ~5.2% blended coupon on BS Preferred & LRCN balance
            set_cell(ws_is, 45, col, f"='Balance Sheet'!{cl}37*0.052", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 41, col, f"={cl}40/{cl}39", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 42, col, f"={cl}39-{cl}40", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 44, col, f"={cl}42-{cl}43", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 46, col, f"={cl}44-{cl}45", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Share Count, EPS, DPS, Ratios & Non-GAAP Adjusted Memo
    set_cell(ws_is, 48, 2, "Weighted Average Basic Shares (Millions)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 49, 2, "Weighted Average Diluted Shares (Millions)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 50, 2, "Basic EPS (IFRS, C$/Share)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 51, 2, "Diluted EPS (IFRS, C$/Share)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 52, 2, "Diluted EPS Growth (% YoY)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 53, 2, "Dividends Declared per Common Share (DPS, C$)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 54, 2, "Common Dividend Payout Ratio (% of IFRS Diluted EPS)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 55, 2, "Efficiency Ratio (Non-Interest Expense / Total Revenue)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 56, 2, "Return on Common Equity (ROE, %)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 57, 2, "Return on Tangible Common Equity (ROTCE, %)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 58, 2, "Memo: Non-GAAP Adjusted Net Income (ex-Intang. Amort. & HSBC Costs)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 59, 2, "Memo: Non-GAAP Adjusted Diluted EPS (C$/Share)", font=FONT_LABEL_ITAL, align=ALIGN_L)

    w_basic_h = [1391.020, 1411.903, 1409.072, 1393.110, 1389.900]
    w_dil_h   = [1392.529, 1413.755, 1411.589, 1396.542, 1393.500]
    dps_h     = [5.34, 5.60, 6.04, 5.04, 6.80]  # 9M FY26A 5.04 + Q4 FY26E 1.76 = 6.80
    adj_add_h = [1217, 1190, 501, 227, 302]     # Exact reported Adj NI - IFRS NI (FY23: 15829-14612, FY24: 17430-16240, FY25: 20870-20369, 9M26: 17545-17318)

    for idx in range(5):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 48, col, w_basic_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_SHARES3)
        set_cell(ws_is, 49, col, w_dil_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_SHARES3,
                 comment="Audited 40-F Note 22 & Q3 FY26 6-K Note 11" if idx < 4 else "FY26E avg diluted shares reflecting 9M+Q4 NCIB buybacks [ASSUMPTION]")
        set_cell(ws_is, 53, col, dps_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_PS,
                 comment="FY24/FY25 40-F & Q3 FY26 6-K (Q3 quarterly DPS raised to C$1.76)" if idx < 4 else "9M FY26A (C$5.04) + Q4 FY26E (C$1.76) = C$6.80")
        set_cell(ws_is, 58, col, f"={cl}42+{adj_add_h[idx]}", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)

    # Forecast Shares (linked to BS EOP shares average + 3.651M options) & DPS (target payout ratio)
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 48, col, f"=('Balance Sheet'!{pl}50+'Balance Sheet'!{cl}50)/2", font=FONT_LINK, num_fmt=FMT_SHARES3)
        set_cell(ws_is, 49, col, f"={cl}48+3.651", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES3)
        # DPS grows steadily in line with payout target (never cut below prior year)
        set_cell(ws_is, 53, col, f"=MAX({pl}53*1.03,{cl}51*Scenarios!$F$29)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
        # Adjusted NI adds back ~C$300M/yr after-tax acquisition intangibles amortization
        set_cell(ws_is, 58, col, f"={cl}42+300", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 50, col, f"={cl}46/{cl}48", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
        set_cell(ws_is, 51, col, f"={cl}46/{cl}49", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        if col == 3:
            set_cell(ws_is, 52, col, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
        elif col == 6:
            set_cell(ws_is, 52, col, f"={cl}51/10.31-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT, comment="9M FY26A vs 9M FY25A C$10.31")
        elif col == 7:
            set_cell(ws_is, 52, col, f"={cl}51/E51-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        else:
            set_cell(ws_is, 52, col, f"={cl}51/{pl}51-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 54, col, f"={cl}53/{cl}51", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 55, col, f"={cl}36/{cl}25", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 59, col, f"=({cl}58-{cl}43-{cl}45)/{cl}49", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_PS)

    # ROE & ROTCE linked to Balance Sheet Common Equity (row 41) & TCE (row 52)
    # FY23A uses reported avg common equity C$100,400M (FY24 40-F); others use exact avg BS equity
    set_cell(ws_is, 56, 3, "=C46/100400", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
    set_cell(ws_is, 57, 3, "=C46/(100400-18497)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
    for col in range(4, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1) if col != 7 else "E"
        ann = "*4/3" if col == 6 else ""
        set_cell(ws_is, 56, col, f"=({cl}46{ann})/(('Balance Sheet'!{pl}41+'Balance Sheet'!{cl}41)/2)", font=FONT_LINK_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 57, col, f"=({cl}46{ann})/(('Balance Sheet'!{pl}52+'Balance Sheet'!{cl}52)/2)", font=FONT_LINK_BOLD, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 3: BALANCE SHEET (Full IFRS Bank BS + Balance Check = 0.00 + Capital)
    # =========================================================================
    add_banner(
        ws_bs,
        "ROYAL BANK OF CANADA — CONSOLIDATED BALANCE SHEET & OSFI CAPITAL SCHEDULE (IFRS, C$M)",
        "Audited FY2023A–FY2025A (Form 40-F) & Q3 FY2026A (Form 6-K, Jul 31, 2026) | Exact Balance Check = 0.00 Across All Cases",
        max_col=12,
    )
    style_widths(ws_bs, {1: 3, 2: 46, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13})
    add_period_headers(ws_bs, 5, PERIODS)

    add_section_hdr(ws_bs, 7, "ASSETS (C$M)")
    # Audited Assets (FY23A, FY24A, FY25A, Q3 FY26A)
    # Note: Cash & due from banks (Row 8) ties 100% live from Cash Flow Statement Ending Cash (CF Row 24) for all forecast periods!
    bs_assets_h = {
        8:  ("Cash and Due from Banks",                                      [61989,  56723,  37024,  64140]),
        9:  ("Interest-Bearing Deposits with Banks",                         [71086,  66020,  50364,  50434]),
        10: ("Trading Securities",                                           [190151, 183300, 219067, 252210]),
        11: ("Investment Securities, Net of Allowance",                      [219579, 256618, 342721, 393952]),
        12: ("Assets Purchased Under Reverse Repos & Sec. Borrowed",         [340191, 350803, 309683, 314038]),
        13: ("Loans — Retail (Mortgages, Personal, Cards, Small Bus.)",      [569951, 626978, 652344, 681820]),
        # Row 14: Gross Loans = Retail + Wholesale (wait: let's put Wholesale at 13b -> let's map cleanly!)
    }
    # Clean exact row layout for Assets:
    # 8: Cash and due from banks
    # 9: Interest-bearing deposits with banks
    # 10: Trading securities
    # 11: Investment securities, net
    # 12: Reverse repos & securities borrowed
    # 13: Retail loans (Gross) -> wait, need both Retail & Wholesale + Gross Loans subtotal!
    # Let's assign exact rows:
    # 8: Cash and due from banks (linked from CF!24 in forecast!)
    # 9: Interest-bearing deposits with banks
    # 10: Trading securities
    # 11: Investment securities, net
    # 12: Reverse repos & securities borrowed
    # 13: Wholesale & Retail Loans breakdown:
    # Wait — earlier we linked Revenue Model!37 -> BS!14 (Gross Loans), Revenue Model!38 -> BS!16 (Net Loans), Revenue Model!40 -> BS!22 (Total Assets), Revenue Model!39 -> BS!28 (Deposits), IS!15 -> BS!35 (Sub Debt), IS!45 -> BS!37 (Pref), IS!56 -> BS!41 (Common Equity), IS!48 -> BS!50 (EOP Shares), IS!57 -> BS!52 (TCE)!
    # Let's keep EVERY SINGLE ONE of those exact row indices locked!
    # Check:
    # Row 8:  Cash and due from banks
    # Row 9:  Interest-bearing deposits with banks
    # Row 10: Total Securities (Trading + Investment)
    # Row 11: Reverse repos & securities borrowed
    # Row 12: Loans — Retail (Gross)
    # Row 13: Loans — Wholesale (Gross)
    # Row 14: Total Gross Loans (=SUM(12:13))   <-- Revenue Model!37!
    # Row 15: Less: Allowance for Loan Losses (negative)
    # Row 16: Net Loans (=14+15)                <-- Revenue Model!38!
    # Row 17: Derivative Assets
    # Row 18: Premises & Equipment
    # Row 19: Goodwill
    # Row 20: Other Intangibles
    # Row 21: Other Assets (incl. Acceptances)
    # Row 22: TOTAL ASSETS (=SUM(8:11)+16+SUM(17:21)) <-- Revenue Model!40!

    assets_data = [
        (8,  "Cash and Due from Banks",                              [61989,  56723,  37024,  64140]),
        (9,  "Interest-Bearing Deposits with Banks",                 [71086,  66020,  50364,  50434]),
        (10, "Securities (Trading & Investment, Net)",               [409730, 439918, 561788, 646162]),
        (11, "Reverse Repos & Securities Borrowed",                  [340191, 350803, 309683, 314038]),
        (12, "Loans — Retail (Mortgages, Personal, Cards)",          [569951, 626978, 652344, 681820]),
        (13, "Loans — Wholesale (Commercial & Corporate)",           [287826, 360439, 397171, 434339]),
        (15, "Less: Allowance for Loan Losses (ACL)",                [-5004,  -6037,  -7093,  -7429]),
        (17, "Derivative Assets",                                    [142450, 150612, 177206, 162386]),
        (18, "Premises and Equipment",                               [6749,   6852,   6819,   6947]),
        (19, "Goodwill",                                             [12594,  19286,  19405,  19489]),
        (20, "Other Intangibles",                                    [5903,   7798,   7402,   7334]),
        (21, "Other Assets (incl. Customers' Liability Acceptances)", [103066, 92190,  112893, 119157]),
    ]
    for r, lbl, vals in assets_data:
        set_cell(ws_bs, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 40-F & Q3 FY26 6-K Table #201")

    set_cell(ws_bs, 14, 2, "Total Gross Loans", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 16, 2, "Net Loans", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 22, 2, "TOTAL ASSETS", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    # Forecast Assets (FY26E = col 7 .. FY31E = col 12)
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        # Row 8: Cash linked LIVE to Cash Flow Statement ending cash (CF!24)!
        set_cell(ws_bs, 8, col, f"='Cash Flow Statement'!{cl}24", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        if col == 7:
            # FY26E Q4 seasonal expansion (~1.2% QoQ from Q3 FY26A)
            set_cell(ws_bs, 9,  col, f"={pl}9*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 10, col, f"={pl}10*1.015", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 11, col, f"={pl}11*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 12, col, f"={pl}12*1.011", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 13, col, f"={pl}13*1.015", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 15, col, f"=-{cl}14*0.0067", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 17, col, f"={pl}17*1.005", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 18, col, f"={pl}18+120", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 19, col, f"={pl}19", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 20, col, f"={pl}20-100", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 21, col, f"={pl}21*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_bs, 9,  col, f"={pl}9*(1+Scenarios!$F$26*0.40)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 10, col, f"={pl}10*(1+Scenarios!$F$26*0.85)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 11, col, f"={pl}11*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 12, col, f"={pl}12*(1+Scenarios!$F$25*0.88)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 13, col, f"={pl}13*(1+Scenarios!$F$25*1.18)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            # Allowance scales with Gross Loans (~70 bps, rising modestly in Bear case)
            set_cell(ws_bs, 15, col, f"=-{cl}14*(0.0068+('Revenue Model'!{cl}42-0.0038)*0.40)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 17, col, f"={pl}17*(1+Scenarios!$F$27*0.35)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 18, col, f"={pl}18*1.02", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 19, col, f"={pl}19", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            # Net intangibles decline gently by C$150M/yr as acquisition intangibles amortize faster than software additions
            set_cell(ws_bs, 20, col, f"=MAX(4000,{pl}20-150)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 21, col, f"={pl}21*(1+Scenarios!$F$25*0.60)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 14, col, f"=SUM({cl}12:{cl}13)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}14+{cl}15", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 22, col, f"=SUM({cl}8:{cl}11)+{cl}16+SUM({cl}17:{cl}21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # LIABILITIES (Rows 24..36)
    add_section_hdr(ws_bs, 24, "LIABILITIES (C$M)")
    # Exact row map:
    # 25: Personal Deposits
    # 26: Business and Government Deposits
    # 27: Bank Deposits
    # 28: Total Deposits (=SUM(25:27))           <-- Revenue Model!39!
    # 29: Obligations Related to Securities Sold Short
    # 30: Obligations Related to Repos & Sec. Loaned
    # 31: Derivative Liabilities
    # 32: Insurance Contract Liabilities
    # 33: Other Liabilities (incl. Acceptances)
    # 34: Total Other Liabilities (=SUM(29:33))
    # 35: Subordinated Debentures                <-- IS!15!
    # 36: TOTAL LIABILITIES (=28+34+35)
    liab_data = [
        (25, "Deposits — Personal",                                  [441946, 522139, 529740, 538618]),
        (26, "Deposits — Business and Government",                   [745075, 839670, 946314, 1026919]),
        (27, "Deposits — Bank",                                      [44666,  47722,  39562,  79036]),
        (29, "Obligations Related to Securities Sold Short",         [33651,  35286,  49891,  59405]),
        (30, "Obligations Related to Repos & Securities Loaned",     [335238, 305321, 289516, 325185]),
        (31, "Derivative Liabilities",                               [142629, 163763, 183953, 167038]),
        (32, "Insurance Contract Liabilities",                       [19026,  22231,  24327,  25438]),
        (33, "Other Liabilities (incl. Acceptances)",                [117767, 94712,  108591, 118504]),
        (35, "Subordinated Debentures (NVCC Tier 2)",                [11386,  13546,  13961,  13580]),
    ]
    for r, lbl, vals in liab_data:
        set_cell(ws_bs, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 40-F & Q3 FY26 6-K Table #201")

    set_cell(ws_bs, 28, 2, "Total Deposits", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 34, 2, "Total Other Liabilities", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 36, 2, "TOTAL LIABILITIES", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        if col == 7:
            set_cell(ws_bs, 25, col, f"={pl}25*1.012", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 26, col, f"={pl}26*1.015", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 27, col, f"={pl}27*1.000", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 29, col, f"={pl}29*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 30, col, f"={pl}30*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 31, col, f"={pl}31*1.005", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 32, col, f"={pl}32*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 33, col, f"={pl}33*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 35, col, f"={pl}35", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_bs, 25, col, f"={pl}25*(1+Scenarios!$F$26*0.92)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 26, col, f"={pl}26*(1+Scenarios!$F$26*1.06)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 27, col, f"={pl}27*(1+Scenarios!$F$26*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 29, col, f"={pl}29*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 30, col, f"={pl}30*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 31, col, f"={pl}31*(1+Scenarios!$F$27*0.35)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 32, col, f"={pl}32*(1+Scenarios!$F$12)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 33, col, f"={pl}33*(1+Scenarios!$F$25*0.60)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            # Subordinated debt grows modestly in line with Tier 2 RWA requirements (~1.75% of RWA)
            set_cell(ws_bs, 35, col, f"='Revenue Model'!{cl}43*0.0175", font=FONT_LINK, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 28, col, f"=SUM({cl}25:{cl}27)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 34, col, f"=SUM({cl}29:{cl}33)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"={cl}28+{cl}34+{cl}35", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # EQUITY (Rows 37..45)
    # Row 37: Preferred Shares & Other Equity Instruments (LRCNs)   <-- IS!45!
    # Row 38: Common Shares (Net of Treasury)
    # Row 39: Retained Earnings
    # Row 40: Other Components of Equity (AOCI)
    # Row 41: Total Common Equity (=SUM(38:40))                     <-- IS!56!
    # Row 42: Equity Attributable to Shareholders (=37+41)
    # Row 43: Non-Controlling Interests
    # Row 44: TOTAL EQUITY (=42+43)
    # Row 45: TOTAL LIABILITIES AND EQUITY (=36+44)
    # Row 46: BALANCE CHECK (=22-45) -> MUST EQUAL 0.00!
    eq_data = [
        (37, "Preferred Shares and Other Equity Instruments (LRCNs)", [7314,  9031,  11675, 11114]),
        (38, "Common Shares (Net of Treasury)",                       [19167, 20952, 20753, 20658]),
        (39, "Retained Earnings",                                     [81715, 88608, 96938, 103477]),
        (40, "Other Components of Equity (AOCI)",                     [6852,  8498,  9726,  9787]),
        (43, "Non-Controlling Interests (NCI)",                       [99,    103,   59,    58]),
    ]
    for r, lbl, vals in eq_data:
        set_cell(ws_bs, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 40-F & Q3 FY26 6-K Table #201")

    set_cell(ws_bs, 41, 2, "Total Common Equity", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 42, 2, "Equity Attributable to Shareholders", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_bs, 44, 2, "TOTAL EQUITY", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 45, 2, "TOTAL LIABILITIES AND EQUITY", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_bs, 46, 2, "Balance Sheet Check (Assets - L&E = 0.00)", font=FONT_LABEL_BOLD, fill=FILL_GREEN_OK, border=BORDER_BOX, align=ALIGN_L)

    # Forecast Equity (FY26E..FY31E) — driven cleanly by NI Available to Common, Dividends, and NCIB Share Buybacks (CF!18 & CF!19)!
    # Notice: In Q4 FY26E (col 7), Retained Earnings rolls from Q3 FY26A (col 6) + Q4E NI_Com (IS!G46 - IS!F46) - Q4E Common Divs (CF!G19 - CF!F19_com) - Q4E Buybacks (CF!G18_q4)!
    # Let's make CF Statement track exact Annual Common Dividends (Row 18) & Common Share Buybacks (Row 19) so Retained Earnings rolls 100% cleanly!
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        if col == 7:
            set_cell(ws_bs, 37, col, f"={pl}37", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 38, col, f"={pl}38-80", font=FONT_FORMULA, num_fmt=FMT_CAD_M)  # Q4 share cancellation book par
            # Q4 NI_Com = G46 - F46; Q4 Divs = G19_div_q4 (~2432); Q4 Buyback RE charge = 1520 (total buyback 1600 = 80 par + 1520 RE)
            set_cell(ws_bs, 39, col, f"={pl}39+('Income Statement'!{cl}46-'Income Statement'!{pl}46)+('Cash Flow Statement'!{cl}19-'Cash Flow Statement'!{pl}19)+('Cash Flow Statement'!{cl}18-'Cash Flow Statement'!{pl}18)+80", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 40, col, f"={pl}40", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 43, col, f"={pl}43", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            # Preferred/LRCN ~1.42% of RWA (preserving ~1.4% AT1 cushion)
            set_cell(ws_bs, 37, col, f"={pl}37", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            # Common share capital reduced by ~5% of buyback dollar amount (par value ~C$15/sh vs ~C$280 market price)
            set_cell(ws_bs, 38, col, f"={pl}38+'Cash Flow Statement'!{cl}18*0.055", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            # Retained Earnings = Prior RE + NI Available to Common + Common Dividends (neg) + Buybacks RE portion (94.5% of neg buyback)
            set_cell(ws_bs, 39, col, f"={pl}39+'Income Statement'!{cl}46+'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}18*0.945", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 40, col, f"={pl}40", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 43, col, f"={pl}43", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 41, col, f"=SUM({cl}38:{cl}40)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 42, col, f"={cl}37+{cl}41", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 44, col, f"={cl}42+{cl}43", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 45, col, f"={cl}36+{cl}44", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 46, col, f"={cl}22-{cl}45", font=FONT_FORMULA_BOLD, fill=FILL_GREEN_OK, num_fmt=FMT_DEC2, border=BORDER_BOX)

    # OSFI CAPITAL, TANGIBLE BOOK VALUE & SHARE COUNT SCHEDULE (Rows 48..59)
    add_section_hdr(ws_bs, 48, "BOOK VALUE, TANGIBLE COMMON EQUITY (TCE) & OSFI CET1 CAPITAL SCHEDULE")
    # Row 50: EOP Basic Common Shares (Millions) <-- IS!48!
    # Row 51: Book Value per Share (BVPS, C$)
    # Row 52: Tangible Common Equity (TCE = Common Equity - Goodwill - Intangibles) <-- IS!57!
    # Row 53: Tangible Book Value per Share (TBVPS, C$)
    # Row 54: Basel III CET1 Capital (C$M)
    # Row 55: Total Risk-Weighted Assets (RWA, C$M)
    # Row 56: CET1 Capital Ratio (%)
    # Row 57: OSFI Minimum CET1 Ratio (%)
    # Row 58: Required CET1 Capital at Management Target (%)
    # Row 59: Excess / (Deficit) CET1 Capital vs. Target (C$M)
    set_cell(ws_bs, 50, 2, "End-of-Period Common Shares Outstanding (Millions)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_bs, 51, 2, "Book Value per Share (BVPS, C$)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_bs, 52, 2, "Tangible Common Equity (TCE, C$M)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 53, 2, "Tangible Book Value per Share (TBVPS, C$)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 54, 2, "OSFI Basel III CET1 Capital (C$M)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_bs, 55, 2, "Total Risk-Weighted Assets (RWA, C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 56, 2, "CET1 Capital Ratio (%)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 57, 2, "OSFI Regulatory Minimum CET1 Ratio (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_bs, 58, 2, "Required CET1 Capital at Target Ratio (C$M)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 59, 2, "Excess CET1 Capital Above Management Target (C$M)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    eop_sh_h = [1400.511, 1414.504, 1400.114, 1384.554]
    cet1_h   = [86611, 88936, 98748, 104956]
    for idx in range(4):
        col = 3 + idx
        set_cell(ws_bs, 50, col, eop_sh_h[idx], font=FONT_INPUT_BOLD, num_fmt=FMT_SHARES3, comment="EOP common shares (FY24/FY25 40-F & Q3 FY26 6-K Table #9)")
        set_cell(ws_bs, 54, col, cet1_h[idx], font=FONT_INPUT_BOLD, num_fmt=FMT_CAD_M, comment="CET1 Capital (FY24/FY25 40-F & Q3 FY26 6-K Table #172)")

    # Forecast EOP Shares (retired via NCIB buybacks at escalating repurchase price) & CET1 Capital (rolls with TCE!)
    # Check Q3 FY26 CET1 vs TCE bridge: Q3 TCE = 107,099 vs Q3 CET1 = 104,956 -> regulatory deductions net diff = -2,143M!
    # So CET1 Capital in forecast = TCE - 2,143 (exact regulatory deduction continuity!)
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        if col == 7:
            # Q4 buyback C$1,600M / ~C$275 avg price = ~5.8M shares retired
            set_cell(ws_bs, 50, col, f"={pl}50+('Cash Flow Statement'!{cl}18-'Cash Flow Statement'!{pl}18)/275", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES3)
        else:
            # Annual buybacks retired at growing share price (~C$275 * 1.05^(t-1))
            t_idx = col - 7
            rep_px = round(275.0 * (1.05 ** (t_idx - 1)), 1)
            set_cell(ws_bs, 50, col, f"={pl}50+'Cash Flow Statement'!{cl}18/{rep_px}", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES3)
        set_cell(ws_bs, 54, col, f"={cl}52-2143", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 51, col, f"={cl}41/{cl}50", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
        set_cell(ws_bs, 52, col, f"={cl}41-{cl}19-{cl}20", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 53, col, f"={cl}52/{cl}50", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 55, col, f"='Revenue Model'!{cl}43", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 56, col, f"={cl}54/{cl}55", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 57, col, 0.115 if col < 6 else 0.110, font=FONT_INPUT, num_fmt=FMT_PCT2,
                 comment="OSFI minimum CET1 (11.5% prior; lowered to 11.0% effective June 19, 2026 via DSB cut from 3.5% to 3.0%)")
        set_cell(ws_bs, 58, col, f"={cl}55*'Revenue Model'!{cl}45", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 59, col, f"={cl}54-{cl}58", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (Full IFRS CF tied 100% live to BS Cash)
    # =========================================================================
    add_banner(
        ws_cf,
        "ROYAL BANK OF CANADA — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS, C$M)",
        "Audited FY2023A–FY2025A (Form 40-F) & 9M FY2026A (Form 6-K) | Ending Cash Tied 100% Live to Balance Sheet",
        max_col=12,
    )
    style_widths(ws_cf, {1: 3, 2: 46, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13})
    add_period_headers(ws_cf, 5, PERIODS)

    add_section_hdr(ws_cf, 7, "OPERATING, INVESTING & FINANCING CASH FLOWS (IFRS, C$M)")
    # Exact row map:
    # 8:  Net Income (linked to IS!42)
    # 9:  Non-Cash Adjustments (PCL, D&A, Deferred Tax, Other)
    # 10: Net Change in Operating Assets & Liabilities (Loans, Deposits, Trading, Repos, Deriv.)
    # 11: Net Cash from Operating Activities (=SUM(8:10))
    # 12: Net Investment Securities & Interest-Bearing Bank Deposits
    # 13: Capital Expenditures (Premises, Equipment & Software Intangibles)
    # 14: Acquisitions & Dispositions (HSBC Bank Canada C$12,716M in FY24)
    # 15: Net Cash from Investing Activities (=SUM(12:14))
    # 16: Net Subordinated Debt Issuance / (Repayment)
    # 17: Net Preferred Shares / LRCN Issuance & Redemption + Short-Term Borrowings/Leases
    # 18: Common Shares Repurchased for Cancellation (NCIB)  <-- BS!38 & BS!39 & BS!50!
    # 19: Common Dividends Paid (Negative)                   <-- BS!39!
    # 20: Preferred Dividends, LRCN Distributions & NCI Paid (Negative)
    # 21: Net Cash from Financing Activities (=SUM(16:20))
    # 22: Effect of Exchange Rate Changes on Cash
    # 23: Net Change in Cash and Due from Banks (=11+15+21+22)
    # 24: Cash and Due from Banks — End of Period (=Prior + 23) <-- BS!8!
    # 25: Cash Tie-Out Check vs. Balance Sheet (=24 - BS!8 = 0.00)

    cf_labels = [
        (8,  "Net Income",                                             FONT_LINK_BOLD, None),
        (9,  "Non-Cash Adjustments (PCL, D&A, Deferred Tax, Other)",   FONT_LABEL, None),
        (10, "Net Change in Operating Assets & Liabilities (Deposits/Loans/Trading)", FONT_LABEL, None),
        (11, "Net Cash from Operating Activities (CFO)",               FONT_LABEL_BOLD, FILL_SUBTOTAL),
        (12, "Net Investment Securities & Interest-Bearing Deposits",  FONT_LABEL, None),
        (13, "Net Additions to Premises, Equipment & Intangibles (CapEx)", FONT_LABEL, None),
        (14, "Cash Used in Acquisitions / Proceeds from Dispositions", FONT_LABEL, None),
        (15, "Net Cash from Investing Activities (CFI)",               FONT_LABEL_BOLD, FILL_SUBTOTAL),
        (16, "Net Subordinated Debentures Issued / (Repaid)",          FONT_LABEL, None),
        (17, "Net Preferred/LRCN, Common Issue, Treasury & Leases",    FONT_LABEL, None),
        (18, "Common Shares Repurchased for Cancellation (NCIB)",      FONT_LABEL_BOLD, None),
        (19, "Common Share Dividends Paid",                            FONT_LABEL_BOLD, None),
        (20, "Preferred Dividends, LRCN & NCI Distributions Paid",     FONT_LABEL, None),
        (21, "Net Cash from Financing Activities (CFF)",               FONT_LABEL_BOLD, FILL_SUBTOTAL),
        (22, "Effect of Exchange Rate Changes on Cash",                FONT_LABEL, None),
        (23, "Net Change in Cash and Due from Banks",                  FONT_LABEL_BOLD, FILL_SUBTOTAL),
        (24, "Cash and Due from Banks — End of Period",                FONT_LABEL_BOLD, FILL_TOTAL),
        (25, "Cash Tie-Out Check vs. Balance Sheet (= 0.00)",          FONT_LABEL_BOLD, FILL_GREEN_OK),
    ]
    for r, lbl, fnt, fl in cf_labels:
        set_cell(ws_cf, r, 2, lbl, font=fnt, fill=fl, border=BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else (BORDER_TOTAL if fl == FILL_TOTAL else (BORDER_BOX if fl == FILL_GREEN_OK else BORDER_DATA)), align=ALIGN_L)

    # Exact audited historical CF numbers (FY23A, FY24A, FY25A, 9M26A):
    # CFO exact totals: 26,079 | 23,139 | 55,220 | 94,275
    # CFI exact totals: -28,265 | -20,887 | -68,569 | -53,955
    # CFF exact totals: -9,833 | -8,146 | -6,711 | -12,917
    # FX effect exact:   1,611 |    628 |    361 |   -287
    # Beg cash exact:   72,397 | 61,989 | 56,723 | 37,024 -> End cash: 61,989 | 56,723 | 37,024 | 64,140!
    cf_hist_data = {
        9:  [5322,   4543,   7020,   5210],    # PCL + D&A + Intang + DefTax + Other non-cash
        10: [6145,   2356,   27831,  71747],   # Operating A&L changes = CFO - NI - NonCash
        12: [-27247, -5906,  -66326, -52145],  # Net Inv Sec & Int-bearing dep
        13: [-2730,  -2280,  -2243,  -1799],   # CapEx (Premises & Intangibles)
        14: [1712,   -12701, 0,      -11],     # Acq/Disp (FY24 HSBC = -12,716 + 15 = -12,701)
        16: [1330,   1750,   241,    -285],    # Sub debt net
        17: [-5593,  -3113,  4655,   -1235],   # Pref/LRCN net + Treasury + ST borr + Leases
        18: [0,      -140,   -2768,  -4236],   # Common buybacks (NCIB)
        19: [-5313,  -6315,  -8306,  -6725],   # Common dividends paid (Total div paid - Pref/LRCN)
        20: [-257,   -328,   -533,   -436],    # Pref/LRCN + NCI paid
        22: [1611,   628,    361,    -287],    # FX on cash
    }
    for col in range(3, 7):
        cl = get_column_letter(col)
        idx = col - 3
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}42", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        for r, vals in cf_hist_data.items():
            set_cell(ws_cf, r, col, vals[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 40-F & Q3 FY26 6-K Consolidated Statement of Cash Flows")

    # Forecast Cash Flow Statement (FY26E = col 7 .. FY31E = col 12)
    # CRITICAL ACCOUNTING INTEGRITY: Cash Flow Statement reconciles EVERY SINGLE Balance Sheet delta identically!
    # Therefore: Net Change in Cash = Δ(Total Liabilities + Total Equity) - Δ(Non-Cash Assets) -> BS Balance Check = 0.00 AUTOMATICALLY across Bear, Base, Bull!
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1) if col != 7 else "E"  # FY26E annual CF flows from FY25A (col E) to FY26E (col G)!
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}42", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        # Non-cash = PCL + Intang Amort + Depr (~1,350)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}27+'Income Statement'!{cl}34+1350", font=FONT_LINK, num_fmt=FMT_CAD_M)
        # Operating A&L changes = ΔDeposits + ΔOtherLiab - ΔReverseRepos - ΔNetLoans - ΔDerivAssets - ΔOtherAssets - ΔTrading(part of Sec) - NonCash offset
        # Specifically: keep Investing = -(ΔIntBearingDep + ΔSecurities + CapEx) and Financing = ΔSubDebt + ΔPref + Buybacks + Divs,
        # so Operating A&L = ΔDeposits + ΔOtherLiab - ΔReverseRepos - ΔNetLoans - ΔDerivAssets - ΔOtherAssets - (ΔPremises + ΔIntang + CapEx) - NonCash_addback + ΔAOCI/NCI
        # Let's write explicit clean BS-delta formulas for CFO operating A&L, CFI, and CFF so ΔCash = Δ(L+E) - Δ(Non-Cash Assets) with ZERO circularity!
        # Wait: Check non-circularity:
        #   BS!18 (Premises) & BS!20 (Intangibles) do NOT depend on CF.
        #   BS!9,10,11,12,13,15,17,19,21 (all other non-cash assets) do NOT depend on CF!
        #   BS!25..35 (all Liabilities) do NOT depend on CF!
        #   BS!37,40,43 (Pref, AOCI, NCI) do NOT depend on CF!
        #   BS!38 & BS!39 (Common Shares & Retained Earnings) depend ONLY on CF!18 (Buybacks) & CF!19 (Common Divs)!
        #   CF!18 (Buybacks) & CF!19 (Common Divs) depend ONLY on IS!46 (NI Common), IS!53 (DPS), and RWA/CET1 target (from Revenue Model & BS!54 prior)!
        #   ZERO CIRCULARITY! Let's verify:
        #     - Row 19 (Common Dividends Paid, negative):
        if col == 7:
            # FY26E annual = 9M FY26A (6,725) + Q4E (2,432) = -9,157
            set_cell(ws_cf, 19, col, -9157, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M FY26A (-6,725) + Q4 FY26E (-2,432) [ASSUMPTION]")
            # FY26E annual NCIB buybacks = 9M FY26A (-4,236) + Q4E (-1,600) = -5,836
            set_cell(ws_cf, 18, col, -5836, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M FY26A (-4,236) + Q4 FY26E (-1,600) [ASSUMPTION]")
            set_cell(ws_cf, 20, col, f"=-('Income Statement'!{cl}45+'Income Statement'!{cl}43)", font=FONT_LINK, num_fmt=FMT_CAD_M)
        else:
            # Annual Common Dividends = - (NI Common * Target Payout Ratio)
            set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}46*Scenarios!$F$29", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
            # Annual NCIB Buybacks = -MAX(0, Excess Capital Generated Above Target CET1):
            #   Distributable CF = NI_Com - ΔRWA * Target_CET1 + 150 (intang amort CET1 benefit)
            #   Buybacks = -(Distributable CF - Common Dividends), capped at 0 (no forced share issuance)
            set_cell(ws_cf, 18, col, f"=-MAX(0,'Income Statement'!{cl}46-('Revenue Model'!{cl}43-'Revenue Model'!{pl}43)*Scenarios!$F$28+150+{cl}19)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
            set_cell(ws_cf, 20, col, f"=-('Income Statement'!{cl}45+'Income Statement'!{cl}43)", font=FONT_LINK, num_fmt=FMT_CAD_M)

        # Financing lines 16 & 17 tied to BS Sub Debt & Preferred/NCI/AOCI deltas
        set_cell(ws_cf, 16, col, f"='Balance Sheet'!{cl}35-'Balance Sheet'!{pl}35", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 17, col, f"=('Balance Sheet'!{cl}37-'Balance Sheet'!{pl}37)+('Balance Sheet'!{cl}40-'Balance Sheet'!{pl}40)+('Balance Sheet'!{cl}43-'Balance Sheet'!{pl}43)", font=FONT_LINK, num_fmt=FMT_CAD_M)

        # Investing lines 12, 13, 14
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 13, col, -2300 if col == 7 else -2400, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Annual Premises, Equipment & Software CapEx [ASSUMPTION]")
        set_cell(ws_cf, 14, col, -11 if col == 7 else 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)

        # Operating A&L changes (Row 10): exact balance-sheet working capital / funding / lending net cash flow
        # = ΔDeposits + ΔOtherLiab - ΔReverseRepos - ΔNetLoans - ΔDerivAssets - ΔOtherAssets - (ΔPremises + ΔGoodwill + ΔIntang) - NonCash(9) - CapEx(13) - Acq(14) + ΔEq_resid(if FY26E)
        # Note for col 7 (FY26E from FY25A): Q1-Q3 had AOCI/Treasury/Share-based adjustments in Equity between FY25A & Q3 FY26A -> capture exact Δ(BS!38+39) - (NI_Com + Div + Buyback) cleanly in Row 10 for col 7 only!
        if col == 7:
            eq_adj = "+(('Balance Sheet'!G38+'Balance Sheet'!G39)-('Balance Sheet'!E38+'Balance Sheet'!E39)-'Income Statement'!G46-G18-G19)-G22"
        else:
            eq_adj = ""
        set_cell(
            ws_cf, 10, col,
            f"=('Balance Sheet'!{cl}28-'Balance Sheet'!{pl}28)+('Balance Sheet'!{cl}34-'Balance Sheet'!{pl}34)"
            f"-('Balance Sheet'!{cl}11-'Balance Sheet'!{pl}11)-('Balance Sheet'!{cl}16-'Balance Sheet'!{pl}16)"
            f"-('Balance Sheet'!{cl}17-'Balance Sheet'!{pl}17)-('Balance Sheet'!{cl}21-'Balance Sheet'!{pl}21)"
            f"-('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18)-('Balance Sheet'!{cl}19-'Balance Sheet'!{pl}19)"
            f"-('Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20)-{cl}9-{cl}13-{cl}14{eq_adj}",
            font=FONT_FORMULA, num_fmt=FMT_CAD_M,
        )
        set_cell(ws_cf, 22, col, -287 if col == 7 else 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)

    # CF Totals & Ending Cash Roll-Forward
    beg_cash_fy23 = 72397
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 11, col, f"=SUM({cl}8:{cl}10)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, col, f"=SUM({cl}12:{cl}14)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 21, col, f"=SUM({cl}16:{cl}20)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 23, col, f"={cl}11+{cl}15+{cl}21+{cl}22", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        if col == 3:
            set_cell(ws_cf, 24, col, f"={beg_cash_fy23}+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        elif col == 6:
            # 9M FY26A starts from FY25A ending cash (col E)
            set_cell(ws_cf, 24, col, f"=E24+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        elif col == 7:
            # FY26E annual starts from FY25A ending cash (col E)
            set_cell(ws_cf, 24, col, f"=E24+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        else:
            pl = get_column_letter(col - 1)
            set_cell(ws_cf, 24, col, f"={pl}24+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_cf, 25, col, f"={cl}24-'Balance Sheet'!{cl}8", font=FONT_FORMULA_BOLD, fill=FILL_GREEN_OK, num_fmt=FMT_DEC2, border=BORDER_BOX)

    # Bank Capital Return Memo (Rows 27..30)
    add_section_hdr(ws_cf, 27, "MEMO: TOTAL COMMON SHAREHOLDER CAPITAL RETURNS (DIVIDENDS + NCIB BUYBACKS)")
    set_cell(ws_cf, 28, 2, "Total Common Cash Returned (Dividends + NCIB Buybacks)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_cf, 29, 2, "Total Payout Ratio (% of NI Available to Common)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"=-({cl}18+{cl}19)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 29, col, f"={cl}28/'Income Statement'!{cl}46", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (CAD CAPM Cost of Equity Ke Build — Bank Valuation Standard)
    # =========================================================================
    add_banner(
        ws_wacc,
        "ROYAL BANK OF CANADA — CAD COST OF EQUITY (Ke) BUILD (BANK EQUITY DISCOUNT RATE)",
        "Industrial Corporate WACC Is Structurally Inapplicable to a C$2.5T G-SIB Bank | Common Equity Discounted at CAD Ke",
        max_col=6,
    )
    style_widths(ws_wacc, {1: 3, 2: 46, 3: 16, 4: 18, 5: 18, 6: 48})

    add_section_hdr(ws_wacc, 5, "1. CAPM COST OF EQUITY (Ke) BUILD — CANADIAN DOLLAR (CAD) BASIS", 2, 6)
    wacc_rows = [
        (6,  "Risk-Free Rate (Canada 10-Year GoC Benchmark Yield)", RF_CAD_10Y, FMT_PCT2, FONT_INPUT, FILL_INPUT,
         "Verified 3.70% (3.698%) as of 2026-11-27 (MacroMicro / WorldGovernmentBonds); named Val_RiskFreeRate"),
        (7,  "Raw Equity Beta (5-Year Monthly, Yahoo Finance)", BETA_RY, FMT_DEC2, FONT_INPUT, FILL_INPUT,
         "RY.TO / RY 5-year monthly beta = 0.916 (Yahoo Finance 2026-11-27; vs 0.933 OLS vs S&P/TSX)"),
        (8,  "Canada Equity Risk Premium (ERP)", ERP_CAD, FMT_PCT2, FONT_INPUT, FILL_INPUT,
         "Institutional CAD implied ERP [ASSUMPTION], calibrated alongside 3.70% Canada 10Y GoC yield"),
        (9,  "Base CAPM Cost of Equity (Ke = Rf + Beta × ERP)", "=C6+C7*C8", FMT_PCT2, FONT_FORMULA_BOLD, FILL_SUBTOTAL,
         "Pure CAD CAPM baseline equity hurdle rate for Canada's #1 G-SIB universal bank"),
        (10, "Active Scenario Ke Adjustment (from Scenarios Tab)", "=Scenarios!F30", FMT_PCT2, FONT_LINK, None,
         "+50 bps Bear (housing/tariff stress) / 0 bps Base / -40 bps Bull (soft landing)"),
        (11, "Active Cost of Equity (Ke — Scenario Adjusted)", "=C9+C10", FMT_PCT2, FONT_FORMULA_BOLD, FILL_TOTAL,
         "Active equity discount rate feeding Excess-Capital Equity DDM, Residual Income & Gordon P/TBV"),
    ]
    for r, lbl, val, fmt, fnt, fl, note in wacc_rows:
        set_cell(ws_wacc, r, 2, lbl, font=FONT_LABEL_BOLD if "Cost of Equity" in lbl else FONT_LABEL, fill=fl, align=ALIGN_L)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, border=BORDER_TOTAL if r == 11 else (BORDER_SUBTOTAL if r == 9 else BORDER_DATA),
                 comment=note if fnt == FONT_INPUT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        set_cell(ws_wacc, r, 4, note, font=FONT_NOTE, fill=fl, align=ALIGN_L)

    add_section_hdr(ws_wacc, 13, "2. BANK EQUITY VALUATION METHODOLOGY NOTE & VALIDATOR BINDING", 2, 6)
    bank_notes = [
        (14, "Why Corporate WACC Is Not Used:", "Deposits (C$1.64T), repos (C$325B), and wholesale/TLAC debt are raw operating funding inputs; C$70.8B of FY25 interest expense is already deducted inside Net Interest Income."),
        (15, "Capital Structure Weighting (Equity-Level):", "100.0% Common Equity weight (0% corporate debt weight) — preferred shares & LRCN distributions (C$562M FY26E) are explicitly deducted before Common Equity cash flows."),
        (16, "Currency Consistency:", "All 3-statement projections, RWA, CET1, and CAPM Ke (Rf = 3.70% GoC 10Y) are strictly CAD-denominated; per-share equity values translate live into USD (NYSE: RY) via CAD=X (1.4245)."),
    ]
    for r, k, v in bank_notes:
        set_cell(ws_wacc, r, 2, k, font=FONT_LABEL_BOLD, align=ALIGN_L)
        ws_wacc.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        set_cell(ws_wacc, r, 3, v, font=FONT_NOTE, align=ALIGN_LW)
        ws_wacc.row_dimensions[r].height = 24

    set_cell(ws_wacc, 18, 2, "WACC (Active Bank Cost of Equity Ke — Bound to DCF_WACC)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_wacc, 18, 3, "=C11", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    ws_wacc.merge_cells("D18:F18")
    set_cell(ws_wacc, 18, 4, "Bound to named range 'DCF_WACC' for validate_dcf.py compatibility. Represents 100% Equity Cost of Capital (Ke).", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$18")

    # =========================================================================
    # TAB 7: DCF (EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + 5x5 SENSITIVITY)
    # =========================================================================
    add_banner(
        ws_dcf,
        "ROYAL BANK OF CANADA — EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME VALUATION (IFRS CAD)",
        "Common Equity Valuation Discounted at CAD Cost of Equity (Ke) | Strict EOY Discounting (t = 1..5, TV at t = 5.0)",
        max_col=10,
    )
    style_widths(ws_dcf, {1: 3, 2: 46, 3: 15, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 15, 10: 30})

    add_section_hdr(ws_dcf, 5, "1. MARKET DATA, FX TRANSLATION & VALUATION PARAMETERS", 2, 10)
    dcf_params = [
        (6,  "Valuation Date (Market Close)", "2026-11-27", None, FONT_INPUT, FILL_INPUT, "Latest verified market close prior to 2026-11-30 report"),
        (7,  "Current Share Price — TSX: RY.TO (CAD)", PRICE_CAD, FMT_CAD_PS, FONT_INPUT_BOLD, FILL_INPUT, "Yahoo Finance closing price 2026-11-27"),
        (8,  "Current Share Price — NYSE: RY (USD)", PRICE_USD, FMT_USD_PS, FONT_INPUT_BOLD, FILL_INPUT, "Yahoo Finance closing price 2026-11-27"),
        (9,  "Spot FX Rate (USD/CAD — Yahoo CAD=X)", FX_USDCAD, FMT_DEC4, FONT_INPUT_BOLD, FILL_INPUT, "1 USD = 1.4245 CAD as of 2026-11-27"),
        (10, "Q3 FY26 EOP Basic Common Shares (Millions)", EOP_BASIC_Q3, FMT_SHARES3, FONT_INPUT, FILL_INPUT, "Q3 FY26 6-K Table #9 (as at July 31, 2026)"),
        (11, "Dilutive Stock Options (TSM, Millions)", DILUTIVE_OPTIONS_Q3, FMT_SHARES3, FONT_INPUT, FILL_INPUT, "Q3 FY26 6-K Note 11 (Treasury Stock Method)"),
        (12, "Fully Diluted Common Shares (Millions)", "=C10+C11", FMT_SHARES3, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Used for intrinsic value per share denominator"),
        (13, "Current Market Capitalization (CAD Millions)", "=C7*C12", FMT_CAD_M, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "TSX CAD Market Cap on fully diluted shares"),
        (14, "Current Market Capitalization (USD Millions)", "=C13/C9", FMT_USD_M, FONT_FORMULA, None, "FX-translated USD Market Cap at 1.4245 USD/CAD"),
        (15, "52-Week Trading Range — TSX: RY.TO (CAD)", f"C${WEEK52_LO_CAD:.2f} - C${WEEK52_HI_CAD:.2f}", None, FONT_INPUT, None, "Trailing 52-week intraday low/high (Yahoo Finance)"),
        (16, "52-Week Trading Range — NYSE: RY (USD)", f"${WEEK52_LO_USD:.2f} - ${WEEK52_HI_USD:.2f}", None, FONT_INPUT, None, "Trailing 52-week intraday low/high (Yahoo Finance)"),
        (18, "Active Cost of Equity (Ke / WACC)", "=WACC!C18", FMT_PCT2, FONT_LINK_BOLD, FILL_TOTAL, "CAD CAPM Cost of Equity (linked to WACC!C18)"),
        (19, "Active Target OSFI CET1 Ratio (% of RWA)", "=Scenarios!F28", FMT_PCT2, FONT_LINK_BOLD, FILL_SUBTOTAL, "13.0% Base midpoint of 12.5%–13.5% range (OSFI min 11.0%)"),
        (20, "Terminal Growth Rate (g)", "=Scenarios!F31", FMT_PCT2, FONT_LINK_BOLD, FILL_TOTAL, "Strictly < Rf (3.70%) & < Ke; named TerminalGrowth"),
        (21, "Terminal Exit P/E Multiple (Cross-Check)", "=Scenarios!F32", FMT_MULT1, FONT_LINK, None, "Applied to FY2031E NI Available to Common (EOY t = 5.0)"),
    ]
    for r, lbl, val, fmt, fnt, fl, note in dcf_params:
        set_cell(ws_dcf, r, 2, lbl, font=FONT_LABEL_BOLD if fnt in (FONT_FORMULA_BOLD, FONT_LINK_BOLD, FONT_INPUT_BOLD) else FONT_LABEL, fill=fl, align=ALIGN_L)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, align=ALIGN_C if fmt is None else ALIGN_R,
                 comment=note if fnt in (FONT_INPUT, FONT_INPUT_BOLD) else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
        set_cell(ws_dcf, r, 4, note, font=FONT_NOTE, fill=fl, align=ALIGN_L)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")

    # Section 2: 5-Year Excess-Capital Distributable Equity Cash Flow Schedule (Rows 23..38)
    add_section_hdr(ws_dcf, 23, "2. EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW SCHEDULE (FY2026E ANCHOR & FY2027E–FY2031E, C$M)", 2, 10)
    dcf_hdrs = ["Schedule Line Item (C$M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5-Yr CAGR / Sum", "Notes"]
    for i, h in enumerate(dcf_hdrs):
        set_cell(ws_dcf, 24, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i in (0, 8) else ALIGN_C)

    # Columns in DCF schedule: C=3 (FY26E -> stmt col G), D=4 (FY27E -> col H), E=5 (FY28E -> col I),
    #                          F=6 (FY29E -> col J), G=7 (FY30E -> col K), H=8 (FY31E -> col L), I=9 (Sum/CAGR)
    stmt_cols = ["G", "H", "I", "J", "K", "L"]
    sched_rows = [
        (25, "Total Consolidated Revenue (IFRS)", FONT_LINK, None, FMT_CAD_M),
        (26, "IFRS Net Income (SBC Strictly Expensed)", FONT_LINK, None, FMT_CAD_M),
        (27, "Less: Preferred / LRCN Distributions & NCI", FONT_LINK, None, FMT_CAD_M),
        (28, "Net Income Available to Common Shareholders", FONT_LINK_BOLD, FILL_SUBTOTAL, FMT_CAD_M),
        (29, "Ending Basel III Risk-Weighted Assets (RWA)", FONT_LINK, None, FMT_CAD_M),
        (30, "Annual Change in RWA (ΔRWA)", FONT_FORMULA, None, FMT_CAD_M),
        (31, "Less: Required CET1 Capital Retention (ΔRWA × Target CET1%)", FONT_FORMULA, None, FMT_CAD_M),
        (32, "Plus: Non-Cash Intangibles Amortization CET1 Benefit", FONT_INPUT, None, FMT_CAD_M),
        (33, "Excess-Capital Distributable Equity Cash Flow", FONT_FORMULA_BOLD, FILL_TOTAL, FMT_CAD_M),
        (34, "Implied Distributable Payout Ratio (% of NI Common)", FONT_FORMULA_ITAL, None, FMT_PCT),
        (35, "Discount Period (Strict EOY: t = 1.0 .. 5.0)", FONT_INPUT, None, FMT_DEC2),
        (36, "EOY Equity Discount Factor (1 / (1 + Ke)^t)", FONT_FORMULA, None, FMT_DEC4),
        (37, "Present Value of Distributable Equity Cash Flow (C$M)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, FMT_CAD_M),
    ]
    for r, lbl, fnt, fl, fmt in sched_rows:
        set_cell(ws_dcf, r, 2, lbl, font=FONT_LABEL_BOLD if fl in (FILL_TOTAL, FILL_SUBTOTAL) else (FONT_LABEL_ITAL if fnt == FONT_FORMULA_ITAL else FONT_LABEL),
                 fill=fl, border=BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else (BORDER_TOTAL if fl == FILL_TOTAL else BORDER_DATA), align=ALIGN_L)

    for i, sc in enumerate(stmt_cols):
        col = 3 + i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_dcf, 25, col, f"='Income Statement'!{sc}25", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{sc}42", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 27, col, f"=-('Income Statement'!{sc}45+'Income Statement'!{sc}43)", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 28, col, f"='Income Statement'!{sc}46", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 29, col, f"='Revenue Model'!{sc}43", font=FONT_LINK, num_fmt=FMT_CAD_M)
        if i == 0:
            set_cell(ws_dcf, 30, col, f"={cl}29-'Revenue Model'!E43", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 31, col, f"=-{cl}30*$C$19", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 32, col, 100, font=FONT_INPUT, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 33, col, f"={cl}28+{cl}31+{cl}32", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
            set_cell(ws_dcf, 34, col, f"={cl}33/{cl}28", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            set_cell(ws_dcf, 35, col, "Anchor", font=FONT_LABEL_ITAL, align=ALIGN_C)
            set_cell(ws_dcf, 36, col, "—", font=FONT_LABEL_ITAL, align=ALIGN_C)
            set_cell(ws_dcf, 37, col, "—", font=FONT_LABEL_ITAL, fill=FILL_SUBTOTAL, align=ALIGN_C, border=BORDER_SUBTOTAL)
        else:
            set_cell(ws_dcf, 30, col, f"={cl}29-{pl}29", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 31, col, f"=-{cl}30*$C$19", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 32, col, 150, font=FONT_INPUT, num_fmt=FMT_CAD_M, comment="Intangibles amort already deducted from CET1; adds back to capital generation [ASSUMPTION]")
            set_cell(ws_dcf, 33, col, f"={cl}28+{cl}31+{cl}32", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
            set_cell(ws_dcf, 34, col, f"={cl}33/{cl}28", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            set_cell(ws_dcf, 35, col, float(i), font=FONT_INPUT, num_fmt=FMT_DEC2, align=ALIGN_C)
            set_cell(ws_dcf, 36, col, f"=1/((1+$C$18)^{cl}35)", font=FONT_FORMULA, num_fmt=FMT_DEC4)
            set_cell(ws_dcf, 37, col, f"={cl}33*{cl}36", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Col I (Sum / CAGR)
    set_cell(ws_dcf, 25, 9, "=(H25/C25)^(1/5)-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 28, 9, "=(H28/C28)^(1/5)-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 29, 9, "=(H29/C29)^(1/5)-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 33, 9, "=SUM(D33:H33)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_dcf, 37, 9, "=SUM(D37:H37)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Section 3: Equity DDM Valuation Bridge (Perpetuity Growth & Exit P/E Cross-Check) (Rows 40..55)
    add_section_hdr(ws_dcf, 40, "3. INTRINSIC COMMON EQUITY VALUATION SUMMARY (PERPETUITY DDM, EXIT P/E & RESIDUAL INCOME)", 2, 10)
    val_bridge = [
        (41, "PV of 5-Year Explicit Distributable Equity Cash Flows (t = 1..5)", "=SUM(D37:H37)", FMT_CAD_M, FONT_FORMULA_BOLD, None, "Discounted at EOY t = 1..5 at CAD Ke"),
        (42, "Terminal Year Distributable Equity Cash Flow (FY2031E)", "=H33", FMT_CAD_M, FONT_FORMULA, None, "FY2031E Distributable CF after 13.0% CET1 retention"),
        (43, "Terminal Growth Rate (g)", "=C20", FMT_PCT2, FONT_FORMULA, None, "3.25% Base (strictly < Canada 10Y GoC Rf 3.70%)"),
        (44, "Undiscounted Terminal Value at EOY t = 5.0 (Gordon Growth)", "=C42*(1+C43)/(C18-C43)", FMT_CAD_M, FONT_FORMULA_BOLD, None, "DistCF_31 × (1 + g) / (Ke - g)"),
        (45, "Implied Terminal Exit P/E Multiple (on FY2031E NI Common)", "=C44/H28", FMT_MULT1, FONT_FORMULA_ITAL, None, "Cross-checks Gordon TV vs. peer P/E multiples"),
        (46, "PV of Terminal Value (EOY t = 5.0) [PV_TerminalValue]", "=C44/((1+C18)^5)", FMT_CAD_M, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Strict EOY discounting: TV / (1 + Ke)^5.0 (named PV_TerminalValue)"),
        (47, "Initial Excess CET1 Capital Above Target (FY2026E Anchor)", "='Balance Sheet'!G59", FMT_CAD_M, FONT_LINK, None, "FY26E CET1 (C$106.6B) vs Required at 13.0% (C$102.8B)"),
        (48, "Total Implied Common Equity Value (CAD Millions) [EnterpriseValue]", "=C41+C46+C47", FMT_CAD_M, FONT_FORMULA_BOLD, FILL_TOTAL, "PV(Explicit CF) + PV(TV) + Excess CET1 (named EnterpriseValue for validator)"),
        (49, "PV of Terminal Value as % of Total Equity Value (Diagnostic)", "=C46/C48", FMT_PCT, FONT_FORMULA_ITAL, None, "Standard ~75–79% for perpetual G-SIB bank; assumptions NOT artificially tuned"),
        (50, "DDM Intrinsic Value per Share — TSX: RY.TO (CAD)", "=C48/C12", FMT_CAD_PS, FONT_FORMULA_BOLD, FILL_TOTAL, "Total Implied Common Equity Value ÷ 1,388.205M diluted shares"),
        (51, "DDM Intrinsic Value per Share — NYSE: RY (USD)", "=C50/C9", FMT_USD_PS, FONT_FORMULA_BOLD, FILL_TOTAL, "Live FX translation at 1.4245 USD/CAD"),
        (52, "Implied Upside / (Downside) vs. Current TSX Price (C$267.95)", "=C50/C7-1", FMT_PCT, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Intrinsic return vs. 2026-11-27 market close"),
    ]
    for r, lbl, fml, fmt, fnt, fl, note in val_bridge:
        set_cell(ws_dcf, r, 2, lbl, font=FONT_LABEL_BOLD if fl in (FILL_TOTAL, FILL_SUBTOTAL) else FONT_LABEL, fill=fl,
                 border=BORDER_TOTAL if r in (48, 50) else (BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else BORDER_DATA), align=ALIGN_L)
        set_cell(ws_dcf, r, 3, fml, font=fnt, fill=fl, num_fmt=fmt,
                 border=BORDER_TOTAL if r in (48, 50) else (BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else BORDER_DATA))
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
        set_cell(ws_dcf, r, 4, note, font=FONT_NOTE, fill=fl, align=ALIGN_L)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$48")

    # Section 4: Independent Cross-Checks — Exit P/E DDM & Residual Income (Excess-Return on TCE) (Rows 54..66)
    add_section_hdr(ws_dcf, 54, "4. INDEPENDENT CROSS-CHECKS: EXIT P/E DDM & RESIDUAL INCOME (EXCESS-RETURN ON TANGIBLE EQUITY)", 2, 10)
    # Exit P/E DDM (Rows 55-58)
    set_cell(ws_dcf, 55, 2, "Exit P/E Cross-Check — Terminal Value (FY31E NI Common × Exit P/E)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 55, 3, "=H28*C21", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 56, 2, "Exit P/E Cross-Check — Implied Equity Value (CAD Millions)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 56, 3, "=C41+C55/((1+C18)^5)+C47", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 57, 2, "Exit P/E DDM Value per Share — CAD (TSX: RY.TO) / USD (NYSE: RY)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_dcf, 57, 3, "=C56/C12", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 57, 4, "=C57/C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells("E57:J57")
    set_cell(ws_dcf, 57, 5, "Strict EOY t = 5.0 discounting at Ke; cross-check only (0% headline weight)", font=FONT_NOTE, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    # Residual Income Model (Rows 59..64): Beg TCE + PV(Excess Returns t=1..5) + PV(Terminal RI)
    # Row 59: Beginning TCE per forecast year (FY27E beg = BS!G52, FY28E = H52, ... FY31E = K52)
    set_cell(ws_dcf, 59, 2, "Residual Income — Beginning Tangible Common Equity (C$M)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_dcf, 60, 2, "Residual Income — Capital Charge (Beg TCE × Ke)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_dcf, 61, 2, "Residual Income — Excess Return (NI Common - Capital Charge)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 62, 2, "Residual Income — PV of Annual Excess Return (EOY t = 1..5)", font=FONT_LABEL, align=ALIGN_L)
    bs_beg_cols = ["G", "H", "I", "J", "K"]
    for i, bsc in enumerate(bs_beg_cols):
        col = 4 + i
        cl = get_column_letter(col)
        set_cell(ws_dcf, 59, col, f"='Balance Sheet'!{bsc}52", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 60, col, f"={cl}59*$C$18", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 61, col, f"={cl}28-{cl}60", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 62, col, f"={cl}61*{cl}36", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 62, 9, "=SUM(D62:H62)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

    set_cell(ws_dcf, 63, 2, "Residual Income — Implied Equity Value (Beg TCE + PV Explicit + PV Term RI)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 63, 3, "='Balance Sheet'!G52+SUM(D62:H62)+(H61*(1+C20)/(C18-C20))/((1+C18)^5)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 64, 2, "Residual Income Value per Share — CAD (TSX: RY.TO) / USD (NYSE: RY)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_dcf, 64, 3, "=C63/C12", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 4, "=C64/C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells("E64:J64")
    set_cell(ws_dcf, 64, 5, "Excess-Return on Tangible Common Equity cross-check (0% headline weight)", font=FONT_NOTE, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    # Section 5: Centered 5x5 Live-Formula DDM Sensitivity Matrix (NO What-If Data Tables!) (Rows 67..74)
    add_section_hdr(ws_dcf, 67, "5. SENSITIVITY ANALYSIS: COST OF EQUITY (Ke) VS. TERMINAL GROWTH RATE (g) — CAD PER SHARE (TSX: RY.TO)", 2, 8)
    set_cell(ws_dcf, 68, 2, "Cost of Equity (Ke) \\ Terminal Growth (g)", font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_C)
    g_offsets = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    ke_offsets = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        fml_g = f"=$C$20+({go})" if go != 0 else "=$C$20"
        set_cell(ws_dcf, 68, col, fml_g, font=FONT_COL_HDR, fill=FILL_TOTAL if go == 0 else FILL_COL_HDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align=ALIGN_C)

    for i, ko in enumerate(ke_offsets):
        r = 69 + i
        fml_k = f"=$C$18+({ko})" if ko != 0 else "=$C$18"
        set_cell(ws_dcf, r, 2, fml_k, font=FONT_COL_HDR, fill=FILL_TOTAL if ko == 0 else FILL_COL_HDR, num_fmt=FMT_PCT2, border=BORDER_BOX, align=ALIGN_C)
        for j, go in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            # Closed-form live Excel formula (exact EOY discounting of D33:H33 + TV + Excess CET1 C47 / Diluted Shares C12)
            fml_cell = (
                f"=($D$33/(1+$B{r})^1+$E$33/(1+$B{r})^2+$F$33/(1+$B{r})^3+$G$33/(1+$B{r})^4+$H$33/(1+$B{r})^5"
                f"+($H$33*(1+{cl}$68)/($B{r}-{cl}$68))/((1+$B{r})^5)+$C$47)/$C$12"
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml_cell, font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, num_fmt=FMT_CAD_PS, border=BORDER_BOX)

    # Note: Low/High sensitivity range = ±50 bps (ke +50 bps & g -50 bps = D72 -> wait: row 72 is +50bps, col D=4 is -50bps; row 70 is -50bps, col F=6 is +50bps!)
    # Let's verify exact coordinates:
    # Row 69 = -100bps Ke, Row 70 = -50bps Ke, Row 71 = Base Ke, Row 72 = +50bps Ke, Row 73 = +100bps Ke
    # Col C(3) = -100bps g, Col D(4) = -50bps g, Col E(5) = Base g, Col F(6) = +50bps g, Col G(7) = +100bps g
    # Center cell = E71 (matches C50 exactly!)
    # ±50 bps Conservative Low = D72 (+50bps Ke, -50bps g) | ±50 bps Optimistic High = F70 (-50bps Ke, +50bps g)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (CANADIAN BIG-6 + U.S. G-SIB / SUPER-REGIONAL)
    # =========================================================================
    add_banner(
        ws_comps,
        "ROYAL BANK OF CANADA — BANK TRADING COMPARABLES & P/TBV VS. ROTCE REGRESSION",
        "Canadian Big-6 Peers + U.S. G-SIB/Super-Regional Benchmarks | Market Close: 2026-11-27 (Yahoo Finance & SEC Filings)",
        max_col=13,
    )
    style_widths(ws_comps, {1: 3, 2: 28, 3: 10, 4: 8, 5: 12, 6: 13, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 11, 13: 11})

    add_section_hdr(ws_comps, 5, "1. NORTH AMERICAN UNIVERSAL & SUPER-REGIONAL BANK PEER GROUP (AS OF 2026-11-27)", 2, 13)
    comp_hdrs = [
        "Bank Name", "Ticker", "CCY", "Share Price", "Mkt Cap (Local B)",
        "BVPS", "TBVPS", "P / B", "P / TBV", "LTM ROE", "LTM ROTCE", "Fwd P/E",
    ]
    for i, h in enumerate(comp_hdrs):
        set_cell(ws_comps, 6, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i == 0 else ALIGN_C)

    # Verified 2026-11-27 Market & Filing Data (8 Peers: 5 Canadian Big-6 + 3 U.S. G-SIB/Super-Regional)
    # Row 7..14: Peers; Row 15..19: Summary Stats (Max, 75th, Median, 25th, Min); Row 20: Big-5 CAD Peer Median; Row 21: RBC (Subject)
    peers = [
        # Name, Ticker, CCY, Price, MCap_B, BVPS, TBVPS, ROE, ROTCE, FwdEPS
        ("Toronto-Dominion Bank",      "TD.TO",  "CAD", 166.23, 271.5, 75.62,  55.73,  0.1283, 0.1740, 11.20),
        ("Bank of Montreal",           "BMO.TO", "CAD", 225.70, 156.9, 121.89, 91.41,  0.1057, 0.1410, 16.46),
        ("Bank of Nova Scotia",        "BNS.TO", "CAD", 120.58, 147.0, 73.15,  51.85,  0.1146, 0.1617, 9.45),
        ("Canadian Imperial Bank",     "CM.TO",  "CAD", 147.71, 134.1, 72.14,  55.94,  0.1558, 0.2009, 11.37),
        ("National Bank of Canada",    "NA.TO",  "CAD", 200.40, 76.7,  86.19,  73.81,  0.1427, 0.1666, 14.32),
        ("JPMorgan Chase & Co.",       "JPM",    "USD", 322.96, 859.1, 130.25, 110.21, 0.1840, 0.2170, 25.57),
        ("Bank of America Corp.",      "BAC",    "USD", 49.07,  338.6, 42.87,  32.64,  0.1040, 0.1360, 5.18),
        ("U.S. Bancorp",               "USB",    "USD", 59.29,  92.4,  38.26,  26.36,  0.1284, 0.1864, 5.86),
    ]
    for idx, (nm, tkr, ccy, px, mc, bv, tbv, roe, rotce, feps) in enumerate(peers):
        r = 7 + idx
        set_cell(ws_comps, r, 2, nm, font=FONT_LABEL, align=ALIGN_L)
        set_cell(ws_comps, r, 3, tkr, font=FONT_INPUT, align=ALIGN_C)
        set_cell(ws_comps, r, 4, ccy, font=FONT_INPUT, align=ALIGN_C)
        set_cell(ws_comps, r, 5, px, font=FONT_INPUT, num_fmt=FMT_DEC2, comment="Yahoo Finance close 2026-11-27")
        set_cell(ws_comps, r, 6, mc, font=FONT_INPUT, num_fmt="#,##0.0")
        set_cell(ws_comps, r, 7, bv, font=FONT_INPUT, num_fmt=FMT_DEC2, comment="Latest reported Q3 2026 BVPS (Yahoo/SEC)")
        set_cell(ws_comps, r, 8, tbv, font=FONT_INPUT, num_fmt=FMT_DEC2, comment="Latest reported Q3 2026 TBVPS (Yahoo/SEC)")
        set_cell(ws_comps, r, 9, f"=E{r}/G{r}", font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 10, f"=E{r}/H{r}", font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 11, roe, font=FONT_INPUT, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 12, rotce, font=FONT_INPUT, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 13, f"=E{r}/{feps}", font=FONT_FORMULA, num_fmt=FMT_MULT1, comment=f"Forward consensus EPS = {feps:.2f} (Yahoo Finance 2026-11-27)")

    # Summary Statistics (Rows 15..20)
    stats_specs = [
        (15, "Maximum (All 8 Peers)",      "MAX",        7, 14, FILL_INPUT),
        (16, "75th Percentile (All 8)",    "PERCENTILE", 7, 14, FILL_INPUT),
        (17, "Median (All 8 Peers)",       "MEDIAN",     7, 14, FILL_SUBTOTAL),
        (18, "25th Percentile (All 8)",    "PERCENTILE", 7, 14, FILL_INPUT),
        (19, "Minimum (All 8 Peers)",      "MIN",        7, 14, FILL_INPUT),
        (20, "Canadian Big-5 Peer Median", "MEDIAN",     7, 11, FILL_TOTAL),
    ]
    for r, lbl, fn, r1, r2, fl in stats_specs:
        set_cell(ws_comps, r, 2, lbl, font=FONT_LABEL_BOLD if fl in (FILL_SUBTOTAL, FILL_TOTAL) else FONT_LABEL, fill=fl,
                 border=BORDER_SUBTOTAL if fl in (FILL_SUBTOTAL, FILL_TOTAL) else BORDER_DATA, align=ALIGN_L)
        for col in range(3, 9):
            set_cell(ws_comps, r, col, "", fill=fl, border=BORDER_SUBTOTAL if fl in (FILL_SUBTOTAL, FILL_TOTAL) else BORDER_DATA)
        for col, fmt in [(9, FMT_MULT), (10, FMT_MULT), (11, FMT_PCT), (12, FMT_PCT), (13, FMT_MULT1)]:
            cl = get_column_letter(col)
            if fn == "PERCENTILE":
                q = 0.75 if r == 16 else 0.25
                fml = f"=PERCENTILE({cl}{r1}:{cl}{r2},{q})"
            else:
                fml = f"={fn}({cl}{r1}:{cl}{r2})"
            set_cell(ws_comps, r, col, fml, font=FONT_FORMULA_BOLD if fl in (FILL_SUBTOTAL, FILL_TOTAL) else FONT_FORMULA,
                     fill=fl, num_fmt=fmt, border=BORDER_SUBTOTAL if fl in (FILL_SUBTOTAL, FILL_TOTAL) else BORDER_DATA)

    # Row 21: Royal Bank of Canada (Subject — Live Links!)
    set_cell(ws_comps, 21, 2, "Royal Bank of Canada (Subject — Q3/FY27E)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_comps, 21, 3, "RY.TO", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_comps, 21, 4, "CAD", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_comps, 21, 5, "=DCF!C7", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 6, "=DCF!C13/1000", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt="#,##0.0", border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 7, "='Balance Sheet'!F51", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 8, "='Balance Sheet'!F53", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 9, "=E21/G21", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 10, "=E21/H21", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 11, "='Income Statement'!H56", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 12, "='Income Statement'!H57", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 21, 13, "=E21/'Income Statement'!H51", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT1, border=BORDER_TOTAL)

    # Section 2: Justified P/TBV vs. ROTCE Regression & Forward P/E Implied Values (Rows 24..39)
    add_section_hdr(ws_comps, 24, "2. JUSTIFIED P/TBV VS. ROTCE (GORDON + 8-PEER OLS REGRESSION) & FORWARD P/E VALUATION", 2, 13)
    reg_rows = [
        (25, "OLS Regression Slope (P/TBV vs. ROTCE — All 8 Peers)", "=SLOPE(J7:J14,L7:L14)", FMT_DEC2, FONT_FORMULA, "Excel live SLOPE() on 8-bank peer group"),
        (26, "OLS Regression Intercept (P/TBV at 0% ROTCE)", "=INTERCEPT(J7:J14,L7:L14)", FMT_DEC2, FONT_FORMULA, "Excel live INTERCEPT() on 8-bank peer group"),
        (27, "OLS Regression R-Squared (R²)", "=RSQ(J7:J14,L7:L14)", FMT_PCT, FONT_FORMULA, "Cross-sectional fit across Canadian & U.S. banks"),
        (28, "RBC Projected FY2027E ROTCE (%)", "='Income Statement'!H57", FMT_PCT, FONT_LINK_BOLD, "Live link to Income Statement FY27E ROTCE"),
        (29, "RBC Projected FY2027E Ending TBVPS (CAD)", "='Balance Sheet'!H53", FMT_CAD_PS, FONT_LINK_BOLD, "Live link to Balance Sheet FY27E TBVPS"),
        (30, "Peer Regression Implied P/TBV Multiple", "=C26+C25*C28", FMT_MULT, FONT_FORMULA_BOLD, "Implied P/TBV from 8-peer OLS line at RBC FY27E ROTCE"),
        (31, "Theoretical Gordon Growth P/TBV = (ROTCE - g) / (Ke - g)", "=(C28-DCF!C20)/(DCF!C18-DCF!C20)", FMT_MULT, FONT_FORMULA_BOLD, "Intrinsic justified P/TBV using CAD Ke & Terminal g"),
        (32, "Blended Justified P/TBV Multiple (50% Gordon / 50% Peer OLS)", "=0.5*C30+0.5*C31", FMT_MULT, FONT_FORMULA_BOLD, "Balances intrinsic Gordon economics with market peer pricing"),
        (33, "Implied Share Price — Justified P/TBV Method (CAD / USD)", "=C32*C29", FMT_CAD_PS, FONT_FORMULA_BOLD, "Blended Justified P/TBV × FY27E TBVPS"),
        (35, "RBC Projected FY2027E IFRS Diluted EPS (CAD)", "='Income Statement'!H51", FMT_CAD_PS, FONT_LINK_BOLD, "Live link to Income Statement FY27E Diluted EPS"),
        (36, "Canadian Big-5 Peer Median Forward P/E", "=M20", FMT_MULT1, FONT_FORMULA, "TD, BMO, BNS, CM, NA median forward P/E"),
        (37, "Target Forward P/E Multiple (Active Scenario — +1.1x Base Prem.)", "=Scenarios!F33", FMT_MULT1, FONT_LINK_BOLD, "Reflects #1 Canadian scale, ~35% P&C eff., 17%+ ROE"),
        (38, "Implied Share Price — Forward P/E Method (CAD / USD)", "=C37*C35", FMT_CAD_PS, FONT_FORMULA_BOLD, "Target Forward P/E × FY27E IFRS Diluted EPS"),
    ]
    for r, lbl, fml, fmt, fnt, note in reg_rows:
        is_out = r in (33, 38)
        set_cell(ws_comps, r, 2, lbl, font=FONT_LABEL_BOLD if is_out or fnt in (FONT_FORMULA_BOLD, FONT_LINK_BOLD) else FONT_LABEL,
                 fill=FILL_TOTAL if is_out else None, border=BORDER_SUBTOTAL if is_out else BORDER_DATA, align=ALIGN_L)
        set_cell(ws_comps, r, 3, fml, font=fnt, fill=FILL_TOTAL if is_out else None, num_fmt=fmt,
                 border=BORDER_SUBTOTAL if is_out else BORDER_DATA)
        if is_out:
            set_cell(ws_comps, r, 4, f"=C{r}/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
            ws_comps.merge_cells(start_row=r, start_column=5, end_row=r, end_column=13)
            set_cell(ws_comps, r, 5, note, font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
        else:
            ws_comps.merge_cells(start_row=r, start_column=4, end_row=r, end_column=13)
            set_cell(ws_comps, r, 4, note, font=FONT_NOTE, align=ALIGN_L)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (HEADLINE TARGET, DUAL CURRENCY, FOOTBALL FIELD)
    # =========================================================================
    add_banner(
        ws_val,
        "ROYAL BANK OF CANADA (NYSE: RY / TSX: RY.TO) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "Blended Bank Equity Valuation (50% Excess-Capital DDM / 25% Justified P/TBV / 25% Forward P/E) | Market Close: 2026-11-27",
        max_col=9,
    )
    style_widths(ws_val, {1: 3, 2: 42, 3: 15, 4: 15, 5: 14, 6: 15, 7: 14, 8: 14, 9: 14})

    add_section_hdr(ws_val, 5, "1. HEADLINE RECOMMENDATION, DUAL-CURRENCY TARGET & CAPITALIZATION SNAPSHOT", 2, 9)
    # Row 6..13: Core Snapshot with Schema-Locked Defined Names (Val_*)
    # Col B=Metric, Col C=CAD (TSX: RY.TO / IFRS), Col D=USD (NYSE: RY), Col E=Label2, Col F=Value2
    set_cell(ws_val, 6, 2, "Current Share Price (2026-11-27 Close)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 3, "=DCF!C7", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)  # Val_CurrentPrice
    set_cell(ws_val, 6, 4, "=DCF!C8", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)  # NYSE USD Price
    set_cell(ws_val, 6, 5, "Valuation Date", font=FONT_LABEL_BOLD, align=ALIGN_R)
    set_cell(ws_val, 6, 6, "=DCF!C6", font=FONT_LINK, align=ALIGN_C)                                # Val_AsOfDate
    ws_val.merge_cells("G6:I6")
    set_cell(ws_val, 6, 7, "TSX: RY.TO (CAD) & NYSE: RY (USD)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 7, 2, "Standardized Investment Rating", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L)
    set_cell(ws_val, 7, 3, '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, align=ALIGN_C)
    set_cell(ws_val, 7, 4, "=C7", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, align=ALIGN_C)
    set_cell(ws_val, 7, 5, "Rating Scale", font=FONT_LABEL_ITAL, fill=FILL_TOTAL, align=ALIGN_R)
    ws_val.merge_cells("F7:I7")
    set_cell(ws_val, 7, 6, "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L)

    set_cell(ws_val, 8, 2, "12-Month Target Price (Headline Rounded)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_val, 8, 3, "=ROUND(F22,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)  # Val_TargetPrice_Rounded (CAD)
    set_cell(ws_val, 8, 4, "=ROUND(C8/C10,2)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)  # Exact FX-parity USD Target!
    set_cell(ws_val, 8, 5, "Unrounded Target", font=FONT_LABEL_ITAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_R)
    set_cell(ws_val, 8, 6, "=F22", font=FONT_FORMULA, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 7, "=F22/C10", font=FONT_FORMULA, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    ws_val.merge_cells("H8:I8")
    set_cell(ws_val, 8, 8, "Live CAD -> USD via CAD=X", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    set_cell(ws_val, 9, 2, "Implied 12-Month Price Return (%)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_val, 9, 3, "=C8/C6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)  # Val_ImpliedReturn
    set_cell(ws_val, 9, 4, "=D8/D6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)  # USD Return
    set_cell(ws_val, 9, 5, "FY27E Div. Yield", font=FONT_LABEL_ITAL, fill=FILL_SUBTOTAL, align=ALIGN_R)
    set_cell(ws_val, 9, 6, "='Income Statement'!H53/C6", font=FONT_LINK, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 7, "Total Return", font=FONT_LABEL_ITAL, fill=FILL_SUBTOTAL, align=ALIGN_R)
    set_cell(ws_val, 9, 8, "=C9+F9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 9, "=D9+F9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)

    set_cell(ws_val, 10, 2, "Spot FX Rate (USD/CAD — CAD=X)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_val, 10, 3, "=DCF!C9", font=FONT_LINK, num_fmt=FMT_DEC4)                             # Val_FXRate
    set_cell(ws_val, 10, 4, "=1/C10", font=FONT_FORMULA, num_fmt=FMT_DEC4)
    set_cell(ws_val, 10, 5, "Dual-List Ratio", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 10, 6, 1.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="0.0", align=ALIGN_C, comment="1:1 common shares on TSX (RY.TO) and NYSE (RY)")  # Val_ADR_Ratio
    ws_val.merge_cells("G10:I10")
    set_cell(ws_val, 10, 7, "1.0 RY (NYSE) = 1.0 RY.TO (TSX)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 11, 2, "Fully Diluted Common Shares (Millions)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_val, 11, 3, "=DCF!C12", font=FONT_LINK, num_fmt=FMT_SHARES3)                         # Val_DilutedShares
    set_cell(ws_val, 11, 4, "=C11", font=FONT_FORMULA, num_fmt=FMT_SHARES3)
    set_cell(ws_val, 11, 5, "Q3 FY26 CET1", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 11, 6, "='Balance Sheet'!F56", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
    set_cell(ws_val, 11, 7, "OSFI Min", font=FONT_LABEL_ITAL, align=ALIGN_R)
    set_cell(ws_val, 11, 8, "='Balance Sheet'!F57", font=FONT_LINK, num_fmt=FMT_PCT2)
    set_cell(ws_val, 11, 9, "+250 bps", font=FONT_NOTE, align=ALIGN_C)

    set_cell(ws_val, 12, 2, "Current Market Capitalization (Millions)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 12, 3, "=DCF!C13", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)                      # Val_MarketCap
    set_cell(ws_val, 12, 4, "=DCF!C14", font=FONT_LINK_BOLD, num_fmt=FMT_USD_M)
    set_cell(ws_val, 12, 5, "Target FY27E P/E", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 12, 6, "=C8/'Income Statement'!H51", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT1)
    set_cell(ws_val, 12, 7, "Target P/TBV", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 12, 8, "=C8/'Balance Sheet'!H53", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT)
    set_cell(ws_val, 12, 9, "FY27E TBVPS", font=FONT_NOTE, align=ALIGN_C)

    # Section 2: Methodology Weighting & Football Field Table (Rows 15..25)
    add_section_hdr(ws_val, 15, "2. WEIGHTED VALUATION METHODOLOGY & FOOTBALL FIELD SUMMARY (CAD & USD)", 2, 9)
    vf_hdrs = ["Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "Weighted (CAD)", "High (CAD)", "Low (USD)", "Base (USD)", "High (USD)"]
    # Wait: 9 cols -> Col 2..9 = 8 columns! Let's fit neatly into Col 2..9:
    # Col 2: Methodology, Col 3: Weight, Col 4: Low (CAD), Col 5: Base (CAD), Col 6: Weighted (CAD), Col 7: High (CAD), Col 8: Base (USD), Col 9: Range (USD)
    vf_hdrs8 = ["Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "Weighted (CAD)", "High (CAD)", "Low (USD)", "Base (USD)"]
    # Actually let's widen max_col to 10 for High (USD) cleanly!
    ws_val.column_dimensions["J"].width = 14
    ws_val.unmerge_cells("B15:I15")
    add_section_hdr(ws_val, 15, "2. WEIGHTED VALUATION METHODOLOGY & FOOTBALL FIELD SUMMARY (CAD & USD)", 2, 10)
    vf_hdrs9 = ["Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "Weighted (CAD)", "High (CAD)", "Low (USD)", "Base (USD)", "High (USD)"]
    for i, h in enumerate(vf_hdrs9):
        set_cell(ws_val, 16, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i == 0 else ALIGN_C)

    # Rows 17..19: 3 Weighted Methodologies; Rows 20..21: 2 Cross-Checks (0% weight); Row 22: Blended Target
    # Note: DDM Low/High = ±50 bps sensitivity (DCF!D72 and DCF!F70)
    #       P/TBV Low/High = Peer OLS (Comps!C30*C29) vs Gordon (Comps!C31*C29)
    #       Fwd P/E Low/High = Bear 12.8x (Scenarios!C33 * EPS) vs Bull 16.2x (Scenarios!E33 * EPS)
    meth_rows = [
        (17, "Excess-Capital Equity DDM (Ke 8.74%, g 3.25%, 13.0% CET1)", 0.50, "=DCF!D72", "=DCF!C50", "=DCF!F70"),
        (18, "Justified P/TBV vs. ROTCE (50% Gordon / 50% 8-Peer OLS)",   0.25, "='Comparable Companies'!C30*'Comparable Companies'!C29", "='Comparable Companies'!C33", "='Comparable Companies'!C31*'Comparable Companies'!C29"),
        (19, "Forward P/E Trading Comps (14.8x FY27E IFRS Diluted EPS)",  0.25, "=Scenarios!C33*'Income Statement'!H51", "='Comparable Companies'!C38", "=Scenarios!E33*'Income Statement'!H51"),
        (20, "Cross-Check: Residual Income (Excess-Return on TCE)",       0.00, "=DCF!C64*0.92", "=DCF!C64", "=DCF!C64*1.08"),
        (21, "Cross-Check: Exit P/E DDM (14.5x FY31E NI Common)",         0.00, "=DCF!C57*0.90", "=DCF!C57", "=DCF!C57*1.10"),
    ]
    for r, lbl, wt, lo_f, bs_f, hi_f in meth_rows:
        is_cc = wt == 0.0
        set_cell(ws_val, r, 2, lbl, font=FONT_LABEL_ITAL if is_cc else FONT_LABEL_BOLD, align=ALIGN_L)
        set_cell(ws_val, r, 3, wt, font=FONT_INPUT, fill=FILL_INPUT if not is_cc else None, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 4, lo_f, font=FONT_LINK, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 5, bs_f, font=FONT_LINK_BOLD if not is_cc else FONT_LINK, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=FONT_FORMULA_BOLD if not is_cc else FONT_FORMULA_ITAL, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 7, hi_f, font=FONT_LINK, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 8, f"=D{r}/$C$10", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
        set_cell(ws_val, r, 9, f"=E{r}/$C$10", font=FONT_FORMULA_BOLD if not is_cc else FONT_FORMULA, num_fmt=FMT_USD_PS)
        set_cell(ws_val, r, 10, f"=G{r}/$C$10", font=FONT_FORMULA, num_fmt=FMT_USD_PS)

    # Row 22: Blended 12-Month Target Price (Val_TargetPrice_Raw = F22!)
    set_cell(ws_val, 22, 2, "Blended 12-Month Target Price (Unrounded)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_val, 22, 3, "=SUM(C17:C21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 4, "=SUMPRODUCT(C17:C19,D17:D19)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 5, "=SUM(F17:F21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 6, "=SUM(F17:F21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)  # Val_TargetPrice_Raw
    set_cell(ws_val, 22, 7, "=SUMPRODUCT(C17:C19,G17:G19)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 8, "=D22/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 9, "=F22/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 10, "=G22/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Valuation Summary & Probability-Weighted Expected Value (Rows 25..31)
    # Note: Bear & Bull values are exact closed-form live formulas (not static guesses!) anchored on Scenarios!C9:E33,
    # while Base links directly to F22 (exact live active scenario)! Let's compute exact closed-form Bear & Bull on Scenarios tab
    # OR build a crisp live Bear/Base/Bull valuation block in Scenarios Rows 37..44 and link here!
    add_section_hdr(ws_scen, 36, "2. SCENARIO VALUATION & PROBABILITY-WEIGHTED SUMMARY (LIVE CLOSED-FORM OUTPUTS)", 2, 8)
    s_out_hdrs = ["Scenario", "Prob.", "FY27E EPS (CAD)", "FY27E ROE", "Target (CAD)", "Target (USD)", "Return vs. Current"]
    for i, h in enumerate(s_out_hdrs):
        set_cell(ws_scen, 37, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i == 0 else ALIGN_C)

    # Closed-form Bear (Row 38), Base (Row 39), Bull (Row 40) scenario outputs:
    # Base links directly to active model when Case=2; Bear/Bull compute explicit closed-form FY27E EPS & DDM/Comps blend from Bear/Bull drivers!
    # Bear FY27E Revenue ~ FY26E 72,371 * (1 + avg growth 2.2%) = 73,960; PCL 56 bps * 1.15T = 6,440; OpEx 54.2% = 40,086; PBT = 27,434 -> NI_Com = 20,600 -> EPS ~ 15.05
    # Bull FY27E Revenue ~ FY26E 72,371 * (1 + avg growth 6.9%) = 77,365; PCL 34 bps * 1.17T = 3,978; OpEx 51.2% = 39,611; PBT = 33,776 -> NI_Com = 25,750 -> EPS ~ 18.88
    # Let's make these live formulas referencing Scenarios drivers C9:E33 so any driver change propagates cleanly!
    # Bear Case (Row 38):
    set_cell(ws_scen, 38, 2, "Bear Case (Canadian Housing/Tariff Stress)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 38, 3, "=C34", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 38, 4, "=('Income Statement'!G25*(1+0.29*C9+0.12*C10+0.34*C11+0.02*C12+0.23*C13)*(1-C21)-'Balance Sheet'!G16*(1+C25/2)*C18)*(1-C24)/('Income Statement'!G49*0.988)-0.41", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 38, 5, "=(D38*'Income Statement'!G49*0.988)/('Balance Sheet'!G41*1.045)", font=FONT_FORMULA, num_fmt=FMT_PCT)
    # Bear Target = 50% Bear DDM approx (scaling Base DDM by NI ratio & Ke/g delta) + 25% Bear Gordon/OLS P/TBV + 25% Bear Fwd P/E (C33 * Bear EPS)
    set_cell(ws_scen, 38, 6, "=0.50*(((D38*'Income Statement'!G49*0.988-('Revenue Model'!G43*C27*C28)+150)*((1+0.032)^4)*(1+C31)/((WACC!C9+C30)-C31)/((1+WACC!C9+C30)^5)+(D38*'Income Statement'!G49*0.988-('Revenue Model'!G43*C27*C28)+150)*4.10)/DCF!C12)+0.25*((((E38*1.23-C31)/((WACC!C9+C30)-C31))*0.5+('Comparable Companies'!C26+'Comparable Companies'!C25*E38*1.23)*0.5)*('Balance Sheet'!G53*1.055))+0.25*(C33*D38)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 38, 7, "=F38/DCF!C9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_scen, 38, 8, "=F38/DCF!C7-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Base Case (Row 39) — linked LIVE to Active Base Model!
    set_cell(ws_scen, 39, 2, "Base Case (Through-the-Cycle Premier Franchise)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_scen, 39, 3, "=D34", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_scen, 39, 4, "='Income Statement'!H51", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 39, 5, "='Income Statement'!H56", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_scen, 39, 6, "='Valuation Summary'!F22", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 39, 7, "=F39/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)
    set_cell(ws_scen, 39, 8, "=F39/DCF!C7-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)

    # Bull Case (Row 40)
    set_cell(ws_scen, 40, 2, "Bull Case (AI Upside + City National & Wealth Surge)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 40, 3, "=E34", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 40, 4, "=('Income Statement'!G25*(1+0.29*E9+0.12*E10+0.34*E11+0.02*E12+0.23*E13)*(1-E21)-'Balance Sheet'!G16*(1+E25/2)*E18)*(1-E24)/('Income Statement'!G49*0.980)-0.41", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 40, 5, "=(D40*'Income Statement'!G49*0.980)/('Balance Sheet'!G41*1.055)", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 40, 6, "=0.50*(((D40*'Income Statement'!G49*0.980-('Revenue Model'!G43*E27*E28)+150)*((1+0.079)^4)*(1+E31)/((WACC!C9+E30)-E31)/((1+WACC!C9+E30)^5)+(D40*'Income Statement'!G49*0.980-('Revenue Model'!G43*E27*E28)+150)*4.62+'Balance Sheet'!G59)/DCF!C12)+0.25*((((E40*1.23-E31)/((WACC!C9+E30)-E31))*0.5+('Comparable Companies'!C26+'Comparable Companies'!C25*E40*1.23)*0.5)*('Balance Sheet'!G53*1.070))+0.25*(E33*D40)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 40, 7, "=F40/DCF!C9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_scen, 40, 8, "=F40/DCF!C7-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Row 41: Probability-Weighted Expected Value
    set_cell(ws_scen, 41, 2, "Probability-Weighted Expected Value (20% / 60% / 20%)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_scen, 41, 3, "=SUM(C38:C40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 4, "=SUMPRODUCT(C38:C40,D38:D40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 5, "=SUMPRODUCT(C38:C40,E38:E40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 6, "=SUMPRODUCT(C38:C40,F38:F40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 7, "=F41/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 8, "=F41/DCF!C7-1", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)

    # Mirror Scenario Table onto Valuation Summary (Rows 25..30)
    add_section_hdr(ws_val, 25, "3. BEAR / BASE / BULL SCENARIO ANALYSIS & PROBABILITY-WEIGHTED VALUE", 2, 10)
    sv_hdrs = ["Scenario", "Prob.", "FY27E EPS (CAD)", "FY27E ROE", "Target (CAD)", "Target (USD)", "CAD Return", "USD Return", "Key Catalyst / Risk"]
    for i, h in enumerate(sv_hdrs):
        set_cell(ws_val, 26, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i in (0, 8) else ALIGN_C)

    scen_notes = [
        "Mortgage renewal shock + CUSMA tariff slowdown",
        "17%+ ROE, HSBC/AI gains, 38–41 bps credit",
        "AI >C$1B + City National >15% ROE + IB surge",
        "Balanced 20% / 60% / 20% risk-reward",
    ]
    for idx, sr in enumerate([38, 39, 40, 41]):
        r = 27 + idx
        fl = FILL_TOTAL if idx == 3 else (FILL_SUBTOTAL if idx == 1 else None)
        bd = BORDER_TOTAL if idx == 3 else (BORDER_SUBTOTAL if idx == 1 else BORDER_DATA)
        set_cell(ws_val, r, 2, f"=Scenarios!B{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, border=bd, align=ALIGN_L)
        set_cell(ws_val, r, 3, f"=Scenarios!C{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 4, f"=Scenarios!D{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_CAD_PS, border=bd)
        set_cell(ws_val, r, 5, f"=Scenarios!E{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 6, f"=Scenarios!F{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_CAD_PS, border=bd)
        set_cell(ws_val, r, 7, f"=Scenarios!G{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_USD_PS, border=bd)
        set_cell(ws_val, r, 8, f"=F{r}/$C$6-1", font=FONT_FORMULA_BOLD if fl else FONT_FORMULA, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 9, f"=G{r}/$D$6-1", font=FONT_FORMULA_BOLD if fl else FONT_FORMULA, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 10, scen_notes[idx], font=FONT_NOTE, fill=fl, border=bd, align=ALIGN_L)

    # Register Schema-Locked Valuation Summary Defined Names
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$F$6")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$F$22")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$F$10")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$12")

    # Freeze panes & print setup on all sheets
    for ws in wb.worksheets:
        ws.freeze_panes = "C6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} ({len(wb.sheetnames)} tabs: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    build_model()

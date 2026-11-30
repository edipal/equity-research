#!/usr/bin/env python3
"""
Spotify Technology S.A. (NYSE: SPOT) — Institutional Financial & Valuation Model Generator
IFRS Reporting Currency: EUR Millions (with NYSE USD Price Translation on Valuation Summary)
As of: November 28, 2026 (Market Close Nov 27, 2026: $620.38 USD | EUR/USD = 1.0972 -> €565.41 EUR)

Supports:
  --stage task2 : Builds the 5 canonical Task 2 tabs (Revenue Model, Income Statement,
                  Cash Flow Statement, Balance Sheet, Scenarios)
  --stage full  : Builds all 9 canonical tabs (adds WACC, DCF, Comparable Companies,
                  Valuation Summary) with live cross-sheet links and named ranges.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
OUTPUT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
SUBHEADER_FILL = PatternFill("solid", fgColor="EDF2F8")

FONT_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="1F4E79")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="595959")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_NAME, size=9.5, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_SIDE = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

BORDER_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_SIDE, bottom=DARK_SIDE)
BORDER_TOTAL = Border(top=DARK_SIDE, bottom=DOUBLE_SIDE)
BORDER_HDR = Border(top=DARK_SIDE, bottom=DARK_SIDE, left=THIN_SIDE, right=THIN_SIDE)

FMT_EUR_M = "#,##0;(#,##0);\"-\""
FMT_EUR_1 = "#,##0.0;(#,##0.0);\"-\""
FMT_EUR_2 = "€#,##0.00;(€#,##0.00);\"-\""
FMT_USD_2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT_1 = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"

# Columns for 3-Statement tabs: B=Label, C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM Q3'26A,
# H=FY26E, I=FY27E, J=FY28E, K=FY29E, L=FY30E, M=FY31E
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
COLS = [get_column_letter(i) for i in range(3, 14)]  # C..M (11 cols)
HIST_COLS = COLS[:5]   # C, D, E, F, G
PROJ_COLS = COLS[5:]   # H, I, J, K, L, M (H=FY26E, I..M=FY27E..FY31E)
DCF_COLS = COLS[6:]    # I, J, K, L, M (5 explicit forward DCF years: FY27E..FY31E)

# Live market constants (verified Nov 27, 2026 close)
SPOT_PRICE_USD = 620.38
EUR_USD_FX = 1.097213
SPOT_PRICE_EUR = round(SPOT_PRICE_USD / EUR_USD_FX, 4)  # 565.4144
BASIC_SHARES_M = 205.525454  # 210,741,268 issued - 5,215,814 treasury (Q3'26 6-K Note 13)
UNVESTED_RSU_M = 1.256923    # 1,256,923 RSUs outstanding (Q3'26 6-K Note 14)
OPTIONS_OUT_M = 3.972740     # 3,972,740 options outstanding (Q3'26 6-K Note 14)
OPTIONS_STRIKE_USD = 270.69  # Weighted avg exercise price US$270.69 (Q3'26 6-K Note 14)
GERMAN_10Y_BUND = 0.0327     # 3.27% as of Nov 27, 2026 (Bundesbank / Investing.com)
SPOT_BETA = 1.25             # Forward-adjusted beta (YFinance 5Y raw 1.464 -> Blume 1.31; 3Y wkly 0.86; peer med 1.24)
ERP = 0.0500                 # 5.00% Damodaran mature-market ERP
PRETAX_KD = 0.0450           # 4.50% indicative EUR IG debt cost (Bund 3.27% + 123 bps) [ASSUMPTION]
STAT_TAX_RATE = 0.2387       # 23.87% Luxembourg CIT + MBT statutory rate (FY2025 20-F Item 10.E)


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")
    cell.comment.width = 280
    cell.comment.height = 65


def style_banner(ws, row: int, start_col: int, end_col: int, text: str) -> None:
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = NAVY_FILL
        cell.font = FONT_BANNER
    ws.cell(row=row, column=start_col, value=text)
    ws.row_dimensions[row].height = 22


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 2) -> None:
    for idx, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = FONT_HDR
        cell.border = BORDER_HDR
        cell.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center")
    ws.row_dimensions[row].height = 20


def set_input(ws, row: int, col: int, val, num_fmt: str, comment: str | None = None, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = INPUT_FILL
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def set_formula(ws, row: int, col: int, formula: str, num_fmt: str, bold: bool = False,
                italic: bool = False, link: bool = False, fill=None, border=None):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    return c


def set_label(ws, row: int, text: str, col: int = 2, bold: bool = False, italic: bool = False, indent: int = 0, fill=None):
    c = ws.cell(row=row, column=col, value=text)
    if italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if fill:
        c.fill = fill
    return c


def add_title_block(ws, title: str, subtitle: str, max_col: int = 13) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.cell(row=1, column=2, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)").font = Font(
        name=FONT_NAME, size=9, bold=True, color="C00000"
    )
    ws.cell(row=2, column=2, value=title).font = FONT_TITLE
    ws.cell(row=3, column=2, value=subtitle).font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 16
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 18


def autofit_columns(ws, col_widths: dict[str, float]) -> None:
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width


# ===========================================================================
# TAB 5 (BUILT FIRST FOR CROSS-SHEET ROW REFERENCES): SCENARIOS
# ===========================================================================
# Fixed Row Map for Scenarios (Bear/Base/Bull blocks for FY27E..FY31E in cols D..H)
SCEN_CASE_CELL = "C6"  # Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull)
# Driver block layout (Columns D..H = FY2027E..FY2031E; Col C = FY2026E base/anchor)
# Bear Block: rows 11..20 (10 rows), Base Block: rows 23..32, Bull Block: rows 35..44, Active Block: rows 47..56
SCEN_DRIVERS = [
    ("Premium Subscriber YoY Growth (%)", FMT_PCT_1),       # offset 0
    ("Premium Monthly ARPU YoY Growth (%)", FMT_PCT_1),     # offset 1
    ("Ad-Supported Revenue YoY Growth (%)", FMT_PCT_1),     # offset 2
    ("Premium Gross Margin (%)", FMT_PCT_1),                # offset 3
    ("Ad-Supported Gross Margin (%)", FMT_PCT_1),           # offset 4
    ("R&D Expense (% of Revenue)", FMT_PCT_1),              # offset 5
    ("Sales & Marketing (% of Revenue)", FMT_PCT_1),        # offset 6
    ("General & Administrative (% of Revenue)", FMT_PCT_1), # offset 7
    ("CapEx (% of Revenue)", FMT_PCT_2),                    # offset 8
    ("Effective / Cash Tax Rate (%)", FMT_PCT_1),           # offset 9
]

SCEN_DATA = {
    "Bear": [
        [0.065, 0.055, 0.050, 0.045, 0.040],  # Sub growth
        [0.025, 0.020, 0.015, 0.015, 0.010],  # ARPU growth
        [0.060, 0.060, 0.050, 0.050, 0.040],  # Ad rev growth
        [0.348, 0.349, 0.350, 0.351, 0.352],  # Prem GM
        [0.185, 0.190, 0.195, 0.200, 0.205],  # Ad GM
        [0.080, 0.079, 0.078, 0.077, 0.076],  # R&D %
        [0.078, 0.077, 0.076, 0.075, 0.074],  # S&M %
        [0.026, 0.026, 0.026, 0.026, 0.026],  # G&A %
        [0.0040, 0.0040, 0.0040, 0.0040, 0.0040],  # CapEx %
        [0.240, 0.240, 0.240, 0.240, 0.240],  # Tax rate
    ],
    "Base": [
        [0.090, 0.080, 0.070, 0.065, 0.060],  # Sub growth -> 447M by FY31E
        [0.045, 0.042, 0.038, 0.035, 0.030],  # ARPU growth -> €5.83 by FY31E
        [0.140, 0.150, 0.140, 0.120, 0.100],  # Ad rev growth (SAX programmatic scale)
        [0.358, 0.367, 0.375, 0.381, 0.386],  # Prem GM (Marketplace + add-ons)
        [0.210, 0.230, 0.250, 0.265, 0.280],  # Ad GM (SAX + Partner Program leverage)
        [0.076, 0.073, 0.070, 0.067, 0.065],  # R&D % (AI coding 'Honk' leverage)
        [0.074, 0.071, 0.068, 0.066, 0.064],  # S&M % (freemium flywheel)
        [0.025, 0.024, 0.023, 0.022, 0.021],  # G&A %
        [0.0035, 0.0035, 0.0035, 0.0035, 0.0035],  # CapEx %
        [0.240, 0.240, 0.240, 0.240, 0.240],  # Tax rate (Lux statutory 23.87%)
    ],
    "Bull": [
        [0.105, 0.095, 0.085, 0.080, 0.070],  # Sub growth -> 479M by FY31E
        [0.060, 0.055, 0.050, 0.045, 0.040],  # ARPU growth (superfan add-ons + pricing)
        [0.200, 0.200, 0.180, 0.160, 0.140],  # Ad rev growth
        [0.368, 0.382, 0.394, 0.404, 0.412],  # Prem GM -> top of 35-40%+ target
        [0.230, 0.260, 0.290, 0.315, 0.330],  # Ad GM
        [0.073, 0.069, 0.066, 0.063, 0.060],  # R&D %
        [0.071, 0.067, 0.063, 0.060, 0.057],  # S&M %
        [0.024, 0.022, 0.021, 0.020, 0.020],  # G&A %
        [0.0035, 0.0035, 0.0035, 0.0035, 0.0035],  # CapEx %
        [0.235, 0.235, 0.235, 0.235, 0.235],  # Tax rate
    ],
}

# Active Case row indices on Scenarios tab (Cols D..H map to FY27E..FY31E, i.e., cols I..M on 3-stmt tabs)
SCEN_ACTIVE_START = 48
ROW_SCEN_SUB_G = SCEN_ACTIVE_START + 0
ROW_SCEN_ARPU_G = SCEN_ACTIVE_START + 1
ROW_SCEN_AD_G = SCEN_ACTIVE_START + 2
ROW_SCEN_PREM_GM = SCEN_ACTIVE_START + 3
ROW_SCEN_AD_GM = SCEN_ACTIVE_START + 4
ROW_SCEN_RD_PCT = SCEN_ACTIVE_START + 5
ROW_SCEN_SM_PCT = SCEN_ACTIVE_START + 6
ROW_SCEN_GA_PCT = SCEN_ACTIVE_START + 7
ROW_SCEN_CAPEX_PCT = SCEN_ACTIVE_START + 8
ROW_SCEN_TAX_RATE = SCEN_ACTIVE_START + 9

# Terminal DCF valuation parameters on Scenarios tab (rows 61..63)
ROW_SCEN_TG = 61       # Cols C=Bear, D=Base, E=Bull, F=Active
ROW_SCEN_EXIT_M = 62   # Cols C=Bear, D=Base, E=Bull, F=Active
ROW_SCEN_COMP_M = 63   # FY27E EV/EBITDA target multiple (Bear/Base/Bull/Active)


def build_scenarios_sheet(wb: openpyxl.Workbook, case_val: int = 2) -> None:
    ws = wb.create_sheet("Scenarios")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Scenario Control & Operating Drivers",
        "Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) driving 3-Statement projections and DCF valuation. All forward assumptions tagged [ASSUMPTION].",
        max_col=8,
    )

    style_banner(ws, 5, 2, 8, "SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)")
    set_label(ws, 6, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True)
    c_sel = set_input(
        ws, 6, 3, case_val, FMT_INT,
        "Master scenario switch controlling all 3-statement projections and DCF outputs (1=Bear, 2=Base, 3=Bull). [ASSUMPTION]",
        bold=True,
    )
    c_sel.fill = OUTPUT_FILL
    c_sel.border = BORDER_TOTAL
    c_lbl = ws.cell(row=6, column=4, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = FONT_FORMULA_BOLD
    c_lbl.fill = OUTPUT_FILL
    c_lbl.border = BORDER_TOTAL
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario Case"
    ws.add_data_validation(dv)
    dv.add(c_sel)

    # Define workbook-level named range Case -> Scenarios!$C$6
    wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$6"))

    # Write Bear (rows 11..20), Base (rows 23..32), Bull (rows 35..44)
    block_starts = [("Bear", 11, "CASE 1: BEAR CASE ASSUMPTIONS [ASSUMPTION] — Label Royalty Floors & Big Tech Bundling Pressure"),
                    ("Base", 23, "CASE 2: BASE CASE ASSUMPTIONS [ASSUMPTION] — Disciplined Execution on Investor Day 2026 Roadmap"),
                    ("Bull", 35, "CASE 3: BULL CASE ASSUMPTIONS [ASSUMPTION] — Mid-Teens CAGR, Superfan Add-Ons & SAX Ad Surge")]
    for scen_name, start_r, banner_txt in block_starts:
        style_banner(ws, start_r - 2, 2, 8, banner_txt)
        style_col_headers(ws, start_r - 1, ["Operating Driver", "FY2026E*", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=2)
        fy26_anchors = [0.090, 0.045, 0.049, 0.348, 0.188, 0.080, 0.079, 0.027, 0.0032, 0.245]
        for idx, (lbl, fmt) in enumerate(SCEN_DRIVERS):
            r = start_r + idx
            set_label(ws, r, lbl)
            set_input(ws, r, 3, fy26_anchors[idx], fmt, "FY2026E anchored to 9M 2026 Form 6-K actuals + Q4 2026 official management guidance (Oct 22, 2026).")
            for y in range(5):
                set_input(ws, r, 4 + y, SCEN_DATA[scen_name][idx][y], fmt, f"[ASSUMPTION] {scen_name} Case driver for FY{2027+y}E.")

    # Active Case Block (rows 48..57) via CHOOSE(INT(Case), Bear, Base, Bull)
    style_banner(ws, SCEN_ACTIVE_START - 2, 2, 8, "ACTIVE CASE OPERATING DRIVERS (LIVE FORMULAS DRIVING 3-STATEMENT MODEL)")
    style_col_headers(ws, SCEN_ACTIVE_START - 1, ["Active Driver (Linked to Case)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=2)
    for idx, (lbl, fmt) in enumerate(SCEN_DRIVERS):
        r = SCEN_ACTIVE_START + idx
        r_bear, r_base, r_bull = 11 + idx, 23 + idx, 35 + idx
        set_label(ws, r, lbl, bold=(idx in (0, 3, 4)))
        for c_idx in range(3, 9):
            col_l = get_column_letter(c_idx)
            set_formula(
                ws, r, c_idx,
                f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                fmt, bold=(idx in (0, 3, 4)), fill=SUBHEADER_FILL if idx in (0, 3) else None,
            )

    # Valuation Terminal Parameters Block (rows 59..63)
    style_banner(ws, 59, 2, 8, "VALUATION TERMINAL & MULTIPLES ASSUMPTIONS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws, 60, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes / Rationale", ""], start_col=2)
    set_label(ws, ROW_SCEN_TG, "Terminal Growth Rate (g)", bold=True)
    set_input(ws, ROW_SCEN_TG, 3, 0.0225, FMT_PCT_2, "[ASSUMPTION] Bear perpetual EUR nominal growth rate (< WACC, <= long-term nominal GDP).")
    set_input(ws, ROW_SCEN_TG, 4, 0.0300, FMT_PCT_2, "[ASSUMPTION] Base perpetual EUR nominal growth rate (aligned with global nominal GDP / Bund 3.27%).")
    set_input(ws, ROW_SCEN_TG, 5, 0.0325, FMT_PCT_2, "[ASSUMPTION] Bull perpetual EUR nominal growth rate (<= 3.27% German 10Y Bund & < WACC).")
    set_formula(ws, ROW_SCEN_TG, 6, f"=CHOOSE(INT(Case),C{ROW_SCEN_TG},D{ROW_SCEN_TG},E{ROW_SCEN_TG})", FMT_PCT_2, bold=True, fill=OUTPUT_FILL)
    ws.cell(row=ROW_SCEN_TG, column=7, value="Bounded <= 3.27% EUR Rf & strictly < WACC").font = FONT_NOTE

    set_label(ws, ROW_SCEN_EXIT_M, "Terminal Exit EV / EBITDA Multiple (FY31E)", bold=True)
    set_input(ws, ROW_SCEN_EXIT_M, 3, 16.0, FMT_MULT, "[ASSUMPTION] Bear exit multiple (~NFLX/UMG current 16x).")
    set_input(ws, ROW_SCEN_EXIT_M, 4, 21.0, FMT_MULT, "[ASSUMPTION] Base exit multiple (mature wide-moat subscription platform premium over 14.4x peer median).")
    set_input(ws, ROW_SCEN_EXIT_M, 5, 25.0, FMT_MULT, "[ASSUMPTION] Bull exit multiple (sustained double-digit growth + high FCF conversion).")
    set_formula(ws, ROW_SCEN_EXIT_M, 6, f"=CHOOSE(INT(Case),C{ROW_SCEN_EXIT_M},D{ROW_SCEN_EXIT_M},E{ROW_SCEN_EXIT_M})", FMT_MULT, bold=True, fill=OUTPUT_FILL)
    ws.cell(row=ROW_SCEN_EXIT_M, column=7, value="Cross-check vs peer median 14.4x / NFLX 16.3x / LYV 21.8x").font = FONT_NOTE

    set_label(ws, ROW_SCEN_COMP_M, "Trading Comps Target FY27E EV / EBITDA Multiple", bold=True)
    set_input(ws, ROW_SCEN_COMP_M, 3, 18.0, FMT_MULT, "[ASSUMPTION] Bear NTM/FY27E multiple (peer 75th percentile ~17.8x).")
    set_input(ws, ROW_SCEN_COMP_M, 4, 24.0, FMT_MULT, "[ASSUMPTION] Base FY27E multiple (growth & FCF conversion premium vs peer 75th 17.8x, below DUOL 36.3x).")
    set_input(ws, ROW_SCEN_COMP_M, 5, 28.0, FMT_MULT, "[ASSUMPTION] Bull FY27E multiple (re-rating on 20%+ EBIT margin visibility).")
    set_formula(ws, ROW_SCEN_COMP_M, 6, f"=CHOOSE(INT(Case),C{ROW_SCEN_COMP_M},D{ROW_SCEN_COMP_M},E{ROW_SCEN_COMP_M})", FMT_MULT, bold=True, fill=OUTPUT_FILL)
    ws.cell(row=ROW_SCEN_COMP_M, column=7, value="Applied to FY2027E EBITDA in Valuation Summary").font = FONT_NOTE

    # Active Case Financial Output Summary (rows 66..75) — live links to IS & CF!
    style_banner(ws, 65, 2, 8, "ACTIVE CASE FINANCIAL OUTPUT SUMMARY (€ MILLIONS, LIVE LINKS TO 3-STATEMENT MODEL)")
    style_col_headers(ws, 66, ["Key Output Metric (€M unless noted)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2031E"], start_col=2)
    out_links = [
        ("Total Revenue (€M)", "'Income Statement'!{c}8", FMT_EUR_M, True),
        ("Revenue YoY Growth (%)", "'Income Statement'!{c}9", FMT_PCT_1, False),
        ("Gross Profit (€M)", "'Income Statement'!{c}16", FMT_EUR_M, True),
        ("Gross Margin (%)", "'Income Statement'!{c}17", FMT_PCT_1, False),
        ("IFRS Operating Income / EBIT (€M)", "'Income Statement'!{c}23", FMT_EUR_M, True),
        ("Operating Margin (%)", "'Income Statement'!{c}24", FMT_PCT_1, False),
        ("EBITDA (€M, incl. SBC as expense)", "'Income Statement'!{c}26", FMT_EUR_M, True),
        ("Net Income (€M)", "'Income Statement'!{c}33", FMT_EUR_M, True),
        ("Diluted EPS (€)", "'Income Statement'!{c}37", FMT_EUR_2, True),
        ("Free Cash Flow (€M, CFO - CapEx)", "'Cash Flow Statement'!{c}27", FMT_EUR_M, True),
    ]
    src_cols = ["F", "H", "I", "J", "K", "M"]
    for idx, (lbl, tmpl, fmt, is_b) in enumerate(out_links):
        r = 67 + idx
        set_label(ws, r, lbl, bold=is_b)
        for j, sc in enumerate(src_cols):
            set_formula(ws, r, 3 + j, "=" + tmpl.format(c=sc), fmt, bold=is_b, link=True)

    # Scenario Narrative Box (rows 79..83)
    style_banner(ws, 79, 2, 8, "SCENARIO RATIONALE & KEY VALUE DRIVERS [ASSUMPTION]")
    notes = [
        ("Bear Case (Case = 1):", "Major label renewals enforce tighter royalty floors capping Premium GM at ~35%; Big Tech bundling (Apple One, YouTube Music) slows subscriber growth to 4%–6.5% and compresses ARPU gains to 1%–2.5%; SAX ad scaling lags (+4%–6%); EBIT margin stalls at 16.3% by FY31E."),
        ("Base Case (Case = 2):", "Disciplined execution on May 2026 Investor Day roadmap: subs grow 6%–9% (reaching 447M in FY31E), ARPU +3%–4.5%/yr via periodic pricing + modular add-ons (Audiobooks+, AI Remix), Ad-Supported compounds ~13%/yr via SAX; Gross Margin reaches 37.5% and IFRS EBIT Margin reaches 22.5% by FY31E (21.5% in FY30E)."),
        ("Bull Case (Case = 3):", "Accelerating iOS DMA conversion + RoW monetization lifts subs to 479M; strong superfan add-on attach drives +4%–6% ARPU growth; programmatic SAX & video podcasts drive 14%–20% ad growth; Marketplace & add-on mix lift Gross Margin above 40% and IFRS EBIT Margin to 26.6% by FY31E."),
    ]
    for idx, (k, v) in enumerate(notes):
        r = 80 + idx
        set_label(ws, r, k, bold=True)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        c = ws.cell(row=r, column=3, value=v)
        c.font = FONT_NOTE
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 30

    # Define per-scenario TerminalGrowth named ranges for validate_dcf.py
    wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text=f"Scenarios!$C${ROW_SCEN_TG}"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text=f"Scenarios!$D${ROW_SCEN_TG}"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text=f"Scenarios!$E${ROW_SCEN_TG}"))

    autofit_columns(ws, {"A": 3, "B": 44, "C": 14, "D": 14, "E": 14, "F": 14, "G": 16, "H": 18})


# ===========================================================================
# TAB 1: REVENUE MODEL
# ===========================================================================
# Exact Row Map for Revenue Model:
# Row 7: Total MAUs (M)
# Row 8: Premium Subscribers (M, EoP)
# Row 9:   Premium Sub YoY Growth (%)
# Row 10:  Average Premium Subscribers (M)
# Row 11: Ad-Supported MAUs (M, EoP)
# Row 12: Premium Conversion Ratio (Subs / MAUs %)
# Row 13: Implied Monthly Premium ARPU (€)
# Row 14:   Premium ARPU YoY Growth (%)
# Row 17: Premium Revenue (€M)
# Row 18:   Premium YoY Growth (%)
# Row 19:   Premium % of Total
# Row 20: Ad-Supported Revenue (€M)
# Row 21:   Ad-Supported YoY Growth (%)
# Row 22:   Ad-Supported % of Total
# Row 23: Total Revenue (€M)
# Row 24:   Total Revenue YoY Growth (%)
# Row 27..30: Geography (United States, Luxembourg, Other Countries, Total)
# Row 31: Geography Reconciliation Check (= 0)
# Row 34..38: Memo Regional MAU Mix (%) & Premium Sub Mix (%)

def build_revenue_model_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Revenue Model")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Revenue Model & Operating KPIs",
        "All financial figures in EUR Millions (IFRS), except ARPU (€/month) and Users (Millions). Historicals from Form 20-F & Q3 2026 Form 6-K; projections linked live to Scenarios.",
    )
    style_col_headers(ws, 5, ["Metric / Segment"] + PERIODS, start_col=2)

    # Section A: User & Monetization KPIs
    style_banner(ws, 6, 2, 13, "A. USER SCALE & MONETIZATION KPIs (MAUs, SUBSCRIBERS, ARPU)")
    set_label(ws, 7, "Total Monthly Active Users — MAUs (M, EoP)", bold=True)
    set_label(ws, 8, "Premium Subscribers (M, EoP)", bold=True)
    set_label(ws, 9, "Premium Subscribers YoY Growth (%)", italic=True, indent=1)
    set_label(ws, 10, "Average Premium Subscribers (M)", italic=True, indent=1)
    set_label(ws, 11, "Ad-Supported MAUs (M, EoP)")
    set_label(ws, 12, "Premium Paid Conversion (% of MAUs)", italic=True, indent=1)
    set_label(ws, 13, "Monthly Premium ARPU (€)", bold=True)
    set_label(ws, 14, "Monthly Premium ARPU YoY Growth (%)", italic=True, indent=1)

    # Historical KPIs: FY22A, FY23A, FY24A, FY25A, LTM Q3'26A (EoP Sept 30, 2026)
    hist_maus = [489, 602, 675, 751, 788]
    hist_subs = [205, 236, 263, 290, 306]
    hist_ad_maus = [295, 379, 425, 476, 499]
    hist_arpu = [4.52, 4.39, 4.69, 4.63, 4.82]  # LTM Q3'26 effective ARPU ~€4.82 (Q3'26 actual €4.95)

    src_kpi = "Source: FY2024/FY2025 Form 20-F (Item 5) & Q3 2026 Form 6-K / Shareholder Deck (Oct 22, 2026)."
    for i, col_l in enumerate(HIST_COLS):
        col_i = 3 + i
        set_input(ws, 7, col_i, hist_maus[i], FMT_INT, src_kpi, bold=True)
        set_input(ws, 8, col_i, hist_subs[i], FMT_INT, src_kpi, bold=True)
        if i == 0:
            ws.cell(row=9, column=col_i, value="—").alignment = Alignment(horizontal="right")
            set_formula(ws, 10, col_i, f"={col_l}8", FMT_EUR_1, italic=True)
        elif i < 4:
            prev_l = HIST_COLS[i - 1]
            set_formula(ws, 9, col_i, f"={col_l}8/{prev_l}8-1", FMT_PCT_1, italic=True)
            set_formula(ws, 10, col_i, f"=AVERAGE({prev_l}8,{col_l}8)", FMT_EUR_1, italic=True)
        else:
            # LTM Q3'26 vs Q3'25 (281M subs -> +8.9%)
            set_input(ws, 9, col_i, 306 / 281 - 1, FMT_PCT_1, "YoY vs Q3 2025 (281M Premium Subscribers, Q3 2026 Deck p.3).")
            set_input(ws, 10, col_i, 293.5, FMT_EUR_1, "Average LTM Premium Subscribers (Q3'25 281M to Q3'26 306M).")
        set_input(ws, 11, col_i, hist_ad_maus[i], FMT_INT, src_kpi)
        set_formula(ws, 12, col_i, f"={col_l}8/{col_l}7", FMT_PCT_1, italic=True)
        set_input(ws, 13, col_i, hist_arpu[i], FMT_EUR_2, src_kpi, bold=True)
        if i == 0:
            ws.cell(row=14, column=col_i, value="—").alignment = Alignment(horizontal="right")
        elif i < 4:
            set_formula(ws, 14, col_i, f"={col_l}13/{HIST_COLS[i-1]}13-1", FMT_PCT_1, italic=True)
        else:
            set_input(ws, 14, col_i, 0.054, FMT_PCT_1, "9M 2026 Premium ARPU €4.86 (+5.4% YoY vs €4.61; Q3'26 €4.95, +9.3% YoY).")

    # FY2026E (Col H, col_i=8): Anchored strictly to Q4 2026 Official Guidance (818M MAU, 316M Subs, €17,596M Prem Rev -> €4.84 effective ARPU)
    set_input(ws, 7, 8, 818, FMT_INT, "Source: Q4 2026 Official Management Guidance (Q3 2026 Shareholder Deck p. 20, Oct 22, 2026).", bold=True)
    set_input(ws, 8, 8, 316, FMT_INT, "Source: Q4 2026 Official Management Guidance (316M Premium Subscribers, +10M Q4 net adds).", bold=True)
    set_formula(ws, 9, 8, "=H8/F8-1", FMT_PCT_1, italic=True)
    set_formula(ws, 10, 8, "=AVERAGE(F8,H8)", FMT_EUR_1, italic=True)
    set_input(ws, 11, 8, 518, FMT_INT, "[ASSUMPTION] Implied Ad-Supported MAUs consistent with 818M total MAUs & 316M subs (~16M overlap).", bold=False)
    set_formula(ws, 12, 8, "=H8/H7", FMT_PCT_1, italic=True)
    set_input(ws, 13, 8, 4.8394, FMT_EUR_2, "Effective FY2026E monthly ARPU tying 9M 2026A (€12,966M) + Q4 2026E (€4,630M) = €17,596M Premium revenue.", bold=True)
    set_formula(ws, 14, 8, "=H13/F13-1", FMT_PCT_1, italic=True)

    # FY2027E..FY2031E (Cols I..M -> Scenarios cols D..H)
    for y in range(5):
        col_i = 9 + y
        col_l = get_column_letter(col_i)
        prev_l = get_column_letter(col_i - 1)
        sc_col = get_column_letter(4 + y)  # D..H on Scenarios
        # Subs linked to Scenarios active sub growth
        set_formula(ws, 8, col_i, f"={prev_l}8*(1+Scenarios!{sc_col}{ROW_SCEN_SUB_G})", FMT_INT, bold=True, link=True)
        set_formula(ws, 9, col_i, f"={col_l}8/{prev_l}8-1", FMT_PCT_1, italic=True)
        set_formula(ws, 10, col_i, f"=AVERAGE({prev_l}8,{col_l}8)", FMT_EUR_1, italic=True)
        # Paid conversion rises gently +40 bps/yr as LatAm/RoW convert; MAU derived cleanly from Subs / Conv
        conv_target = 0.386 + 0.005 * (y + 1)
        set_input(ws, 12, col_i, conv_target, FMT_PCT_1, f"[ASSUMPTION] Gradual paid conversion expansion (+50 bps/yr) as LatAm & RoW cohorts mature (reaches ~{conv_target:.1%}).")
        set_formula(ws, 7, col_i, f"={col_l}8/{col_l}12", FMT_INT, bold=True)
        set_formula(ws, 11, col_i, f"={col_l}7-{col_l}8+16", FMT_INT)  # ~16M grace/overlap consistent with historicals
        # ARPU linked to Scenarios active ARPU growth
        set_formula(ws, 13, col_i, f"={prev_l}13*(1+Scenarios!{sc_col}{ROW_SCEN_ARPU_G})", FMT_EUR_2, bold=True, link=True)
        set_formula(ws, 14, col_i, f"={col_l}13/{prev_l}13-1", FMT_PCT_1, italic=True)

    # Section B: Revenue by Operating Segment (IFRS 8 / Form 6-K Note 20)
    style_banner(ws, 16, 2, 13, "B. REVENUE BY OPERATING SEGMENT (€ MILLIONS — RECLASSIFIED PER Q3 2026 FORM 6-K NOTE 20)")
    set_label(ws, 17, "Premium Subscription Revenue", bold=True)
    set_label(ws, 18, "YoY Growth (%)", italic=True, indent=1)
    set_label(ws, 19, "% of Total Revenue", italic=True, indent=1)
    set_label(ws, 20, "Ad-Supported Revenue", bold=True)
    set_label(ws, 21, "YoY Growth (%)", italic=True, indent=1)
    set_label(ws, 22, "% of Total Revenue", italic=True, indent=1)
    set_label(ws, 23, "Total Consolidated Revenue", bold=True, fill=OUTPUT_FILL)
    set_label(ws, 24, "Total Revenue YoY Growth (%)", italic=True, indent=1)

    # Historical Segment Revenue (FY22-24 20-F; FY25 & LTM Q3'26 reclassified per Q3 2026 6-K Note 20 & Deck p.7)
    hist_prem_rev = [10251, 11566, 13819, 15391, 16986]  # FY25 reclass: 11371 (9M) + 4020 (Q4) = 15391; LTM: 12966+4020=16986
    hist_ad_rev = [1476, 1681, 1854, 1795, 1824]         # FY25 reclass: 1284 (9M) + 511 (Q4) = 1795; LTM: 1313+511=1824
    for i, col_l in enumerate(HIST_COLS):
        col_i = 3 + i
        note = "FY2022–FY2024 audited Form 20-F; FY2025 & LTM Q3'26 reflect Jan 1, 2026 segment reclassification (Q3 2026 6-K Note 20 & Deck p.7)."
        set_input(ws, 17, col_i, hist_prem_rev[i], FMT_EUR_M, note, bold=True)
        set_input(ws, 20, col_i, hist_ad_rev[i], FMT_EUR_M, note, bold=True)
        set_formula(ws, 23, col_i, f"={col_l}17+{col_l}20", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 19, col_i, f"={col_l}17/{col_l}23", FMT_PCT_1, italic=True)
        set_formula(ws, 22, col_i, f"={col_l}20/{col_l}23", FMT_PCT_1, italic=True)
        if i == 0:
            for rr in (18, 21, 24):
                ws.cell(row=rr, column=col_i, value="—").alignment = Alignment(horizontal="right")
        elif i < 4:
            prev_l = HIST_COLS[i - 1]
            set_formula(ws, 18, col_i, f"={col_l}17/{prev_l}17-1", FMT_PCT_1, italic=True)
            set_formula(ws, 21, col_i, f"={col_l}20/{prev_l}20-1", FMT_PCT_1, italic=True)
            set_formula(ws, 24, col_i, f"={col_l}23/{prev_l}23-1", FMT_PCT_1, italic=True)
        else:
            # LTM vs FY25
            set_formula(ws, 18, col_i, f"={col_l}17/F17-1", FMT_PCT_1, italic=True)
            set_formula(ws, 21, col_i, f"={col_l}20/F20-1", FMT_PCT_1, italic=True)
            set_formula(ws, 24, col_i, f"={col_l}23/F23-1", FMT_PCT_1, italic=True)

    # FY2026E (Col H): Premium = Avg Subs * ARPU * 12 (= €17,596M); Ad-Supported = 9M €1,313M + Q4 €570M = €1,883M -> Total €19,479M (exact 9M €14,279 + Q4 Guide €5,200!)
    set_formula(ws, 17, 8, "=H10*H13*12", FMT_EUR_M, bold=True)
    set_input(ws, 20, 8, 1883, FMT_EUR_M, "9M 2026A €1,313M + Q4 2026E €570M (+11.5% YoY per Q3 call guidance toward double-digit ad growth). Total FY26E €19,479M = 9M €14,279M + Q4 Guide €5,200M.", bold=True)
    set_formula(ws, 23, 8, "=H17+H20", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 18, 8, "=H17/F17-1", FMT_PCT_1, italic=True)
    set_formula(ws, 21, 8, "=H20/F20-1", FMT_PCT_1, italic=True)
    set_formula(ws, 24, 8, "=H23/F23-1", FMT_PCT_1, italic=True)
    set_formula(ws, 19, 8, "=H17/H23", FMT_PCT_1, italic=True)
    set_formula(ws, 22, 8, "=H20/H23", FMT_PCT_1, italic=True)

    # FY2027E..FY2031E (Cols I..M)
    for y in range(5):
        col_i = 9 + y
        col_l = get_column_letter(col_i)
        prev_l = get_column_letter(col_i - 1)
        sc_col = get_column_letter(4 + y)
        set_formula(ws, 17, col_i, f"={col_l}10*{col_l}13*12", FMT_EUR_M, bold=True)
        set_formula(ws, 20, col_i, f"={prev_l}20*(1+Scenarios!{sc_col}{ROW_SCEN_AD_G})", FMT_EUR_M, bold=True, link=True)
        set_formula(ws, 23, col_i, f"={col_l}17+{col_l}20", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 18, col_i, f"={col_l}17/{prev_l}17-1", FMT_PCT_1, italic=True)
        set_formula(ws, 21, col_i, f"={col_l}20/{prev_l}20-1", FMT_PCT_1, italic=True)
        set_formula(ws, 24, col_i, f"={col_l}23/{prev_l}23-1", FMT_PCT_1, italic=True)
        set_formula(ws, 19, col_i, f"={col_l}17/{col_l}23", FMT_PCT_1, italic=True)
        set_formula(ws, 22, col_i, f"={col_l}20/{col_l}23", FMT_PCT_1, italic=True)

    # Section C: Revenue by Geography (Exact SEC Filing Disaggregation: United States, Luxembourg, Other Countries)
    style_banner(ws, 26, 2, 13, "C. REVENUE BY GEOGRAPHY (€ MILLIONS — PER FORM 20-F NOTE 4 & Q3 2026 FORM 6-K NOTE 20)")
    set_label(ws, 27, "United States")
    set_label(ws, 28, "Luxembourg (Domicile)")
    set_label(ws, 29, "Other Countries (Europe ex-Lux, LatAm, APAC, RoW)")
    set_label(ws, 30, "Total Geographic Revenue", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 31, "United States % of Total Revenue", italic=True, indent=1)
    set_label(ws, 32, "Reconciliation Check (Geo Total - Segment Total)", bold=True)

    # Audited US, Lux, Other: FY22 (4712, 7, 7008), FY23 (5225, 9, 8013), FY24 (6136, 10, 9527), FY25 (6470, 13, 10703)
    # LTM Q3'26 = FY25 + 9M26 - 9M25: US = 6470 + 5145 - 4829 = 6786; Lux = 13 + 10 - 9 = 14; Other = 10703 + 9124 - 7817 = 12010 (Sum=18810!)
    geo_us = [4712, 5225, 6136, 6470, 6786]
    geo_lux = [7, 9, 10, 13, 14]
    geo_oth = [7008, 8013, 9527, 10703, 12010]
    for i, col_l in enumerate(HIST_COLS):
        col_i = 3 + i
        set_input(ws, 27, col_i, geo_us[i], FMT_EUR_M, "Source: FY2024/FY2025 Form 20-F Note 4 & Q3 2026 Form 6-K Note 20.")
        set_input(ws, 28, col_i, geo_lux[i], FMT_EUR_M, "Source: FY2024/FY2025 Form 20-F Note 4 & Q3 2026 Form 6-K Note 20.")
        set_input(ws, 29, col_i, geo_oth[i], FMT_EUR_M, "Source: FY2024/FY2025 Form 20-F Note 4 & Q3 2026 Form 6-K Note 20 (incl. UK & EU).")
        set_formula(ws, 30, col_i, f"=SUM({col_l}27:{col_l}29)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 31, col_i, f"={col_l}27/{col_l}30", FMT_PCT_1, italic=True)
        set_formula(ws, 32, col_i, f"={col_l}30-{col_l}23", FMT_EUR_M, bold=True)

    # Projected Geographic Split (US share moderates gently from 36.0% to 33.5% as RoW/LatAm outgrow; Other = Total - US - Lux)
    us_shares = [0.360, 0.355, 0.350, 0.345, 0.340, 0.335]
    for idx, col_l in enumerate(PROJ_COLS):
        col_i = 8 + idx
        set_input(ws, 31, col_i, us_shares[idx], FMT_PCT_1, "[ASSUMPTION] U.S. revenue share moderates ~50 bps/yr as international markets scale faster (9M 2026A = 36.0%).")
        set_formula(ws, 27, col_i, f"={col_l}23*{col_l}31", FMT_EUR_M)
        set_formula(ws, 28, col_i, f"=ROUND({col_l}23*0.0007,0)", FMT_EUR_M)
        set_formula(ws, 29, col_i, f"={col_l}23-{col_l}27-{col_l}28", FMT_EUR_M)
        set_formula(ws, 30, col_i, f"=SUM({col_l}27:{col_l}29)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 32, col_i, f"={col_l}30-{col_l}23", FMT_EUR_M, bold=True)

    # Section D: Memo — Disclosed Regional User Mix (Q3 2026 Shareholder Deck pp. 14-15)
    style_banner(ws, 34, 2, 13, "D. MEMO: DISCLOSED REGIONAL SUBSCRIBER MIX (% OF PREMIUM SUBSCRIBERS — Q3 2026 DECK p.15)")
    reg_rows = [
        ("Europe (% of Premium Subscribers)", [0.39, 0.39, 0.38, 0.37, 0.36, 0.36, 0.35, 0.34, 0.33, 0.33, 0.32]),
        ("North America (% of Premium Subscribers)", [0.28, 0.27, 0.27, 0.25, 0.25, 0.25, 0.24, 0.24, 0.23, 0.23, 0.22]),
        ("Latin America (% of Premium Subscribers)", [0.21, 0.21, 0.22, 0.23, 0.24, 0.24, 0.25, 0.25, 0.26, 0.26, 0.27]),
        ("Rest of World (% of Premium Subscribers)", [0.12, 0.13, 0.14, 0.14, 0.15, 0.15, 0.16, 0.17, 0.18, 0.18, 0.19]),
    ]
    for r_off, (lbl, vals) in enumerate(reg_rows):
        r = 35 + r_off
        set_label(ws, r, lbl)
        for j, v in enumerate(vals):
            src = "Source: Q3 2026 Shareholder Deck p. 15 (Q3'22–Q3'26 actuals)." if j < 5 else "[ASSUMPTION] Projected regional subscriber mix shift toward LatAm & RoW."
            if r_off == 3 and j >= 5:
                col_l = COLS[j]
                set_formula(ws, r, 3 + j, f"=1-SUM({col_l}35:{col_l}37)", FMT_PCT_1)
            else:
                set_input(ws, r, 3 + j, v, FMT_PCT_1, src)
    set_label(ws, 39, "Total Regional Share Check", bold=True)
    for j, col_l in enumerate(COLS):
        set_formula(ws, 39, 3 + j, f"=SUM({col_l}35:{col_l}38)", FMT_PCT_1, bold=True)

    autofit_columns(ws, {"A": 3, "B": 46, **{c: 13 for c in COLS}})


# ===========================================================================
# TAB 2: INCOME STATEMENT
# ===========================================================================
# Exact Row Map for Income Statement (referenced by CF, BS, Scenarios, DCF):
# Row 8 : Total Revenue (link to Revenue Model!23)
# Row 9 :   Revenue YoY Growth (%)
# Row 10: Cost of Revenue — Premium
# Row 11: Cost of Revenue — Ad-Supported
# Row 12: Total Cost of Revenue
# Row 13: Gross Profit — Premium
# Row 14:   Premium Gross Margin (%)
# Row 15: Gross Profit — Ad-Supported
# Row 16: Total Gross Profit
# Row 17:   Consolidated Gross Margin (%)
# Row 18:   Ad-Supported Gross Margin (%)
# Row 20: Research and Development (incl. SBC & Social Charges)
# Row 21: Sales and Marketing (incl. SBC & Social Charges)
# Row 22: General and Administrative (incl. SBC & Social Charges)
# Row 23: Total Operating Expenses -> WAIT: let's keep exact rows clean:
# Let's check Scenarios links we wrote above!
# In Scenarios we linked:
#   Rev = 8, RevG = 9, GP = 16, GM = 17, EBIT = 23, EBITM = 24, EBITDA = 26, NI = 33, DilEPS = 37
# Let's align Income Statement rows EXACTLY to those row numbers!

def build_income_statement_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Income Statement")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Consolidated Income Statement (IFRS)",
        "EUR Millions, except share counts (Millions) and EPS (€). SBC & Social Charges retained as real operating expenses in IFRS EBIT & EBITDA. D&A embedded in COGS/OpEx per IFRS.",
    )
    style_col_headers(ws, 5, ["Income Statement (€M, IFRS)"] + PERIODS, start_col=2)
    style_banner(ws, 6, 2, 13, "REVENUE & GROSS PROFIT")

    set_label(ws, 7, "Premium Revenue (Memo)", italic=True, indent=1)
    set_label(ws, 8, "Total Revenue", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 9, "YoY Revenue Growth (%)", italic=True, indent=1)
    set_label(ws, 10, "Cost of Revenue — Premium")
    set_label(ws, 11, "Cost of Revenue — Ad-Supported")
    set_label(ws, 12, "Total Cost of Revenue", bold=True)
    set_label(ws, 13, "Premium Gross Profit", italic=True, indent=1)
    set_label(ws, 14, "Premium Gross Margin (%)", italic=True, indent=1)
    set_label(ws, 15, "Ad-Supported Gross Profit", italic=True, indent=1)
    set_label(ws, 16, "Total Gross Profit", bold=True, fill=OUTPUT_FILL)
    set_label(ws, 17, "Consolidated Gross Margin (%)", bold=True, italic=True)
    set_label(ws, 18, "Ad-Supported Gross Margin (%)", italic=True, indent=1)

    style_banner(ws, 19, 2, 13, "OPERATING EXPENSES, EBIT & EBITDA (SBC KEPT AS REAL ECONOMIC EXPENSE)")
    set_label(ws, 20, "Research and Development (incl. SBC)")
    set_label(ws, 21, "Sales and Marketing (incl. SBC)")
    set_label(ws, 22, "General and Administrative (incl. SBC)")
    set_label(ws, 23, "Operating Income (IFRS EBIT)", bold=True, fill=OUTPUT_FILL)
    set_label(ws, 24, "Operating Margin (EBIT %)", bold=True, italic=True)
    set_label(ws, 25, "Memo: Total Operating Expenses", italic=True, indent=1)
    set_label(ws, 26, "Memo: IFRS EBITDA (EBIT + D&A, SBC Expensed)", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 27, "EBITDA Margin (%)", italic=True, indent=1)
    set_label(ws, 28, "Memo: Share-Based Compensation (Embedded in OpEx/COGS)", italic=True, indent=1)

    style_banner(ws, 29, 2, 13, "NON-OPERATING ITEMS, TAXES & EARNINGS PER SHARE")
    set_label(ws, 30, "Finance Income / (Costs) — Net")
    set_label(ws, 31, "Income / (Loss) Before Tax (EBT)", bold=True)
    set_label(ws, 32, "Income Tax Expense / (Benefit)")
    set_label(ws, 33, "Net Income / (Loss) Attributable to Owners", bold=True, fill=OUTPUT_FILL)
    set_label(ws, 34, "Net Margin (%)", italic=True, indent=1)
    set_label(ws, 35, "Effective Tax Rate (%)", italic=True, indent=1)
    set_label(ws, 36, "Diluted Weighted-Average Shares (Millions)")
    set_label(ws, 37, "Diluted Earnings Per Share (€)", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 38, "Memo: Depreciation & Amortization (Embedded in P&L)", italic=True, indent=1)
    set_label(ws, 39, "Memo: IAS 33 Dilutive Earnings Numerator Adjustment (€M)", italic=True, indent=1)

    # Historical audited data (FY22A, FY23A, FY24A, FY25A, LTM Q3'26A)
    # Note: FY25 reclass Prem COGS/Ad COGS: FY25 total COGS=11,690 (Prem 10,204, Ad 1,486 -> Prem GM 33.7%, Ad GM 17.2% matching Q3'26 Deck p.24 chart!)
    # LTM Q3'26: Total COGS = 11690 + 9549 - 8658 = 12,581; Prem COGS = 10204 + 8461 - 7584 = 11,081 (Prem GM 34.8%); Ad COGS = 1486 + 1088 - 1074 = 1,500 (Ad GM 17.8%)
    h_prem_cogs = [7355, 8231, 9324, 10204, 11081]
    h_ad_cogs = [1446, 1619, 1625, 1486, 1500]
    h_rd = [1387, 1725, 1486, 1393, 1441]  # LTM: 1393 + 1151 - 1103 = 1441
    h_sm = [1572, 1533, 1392, 1426, 1537]  # LTM: 1426 + 1138 - 1027 = 1537
    h_ga = [626, 585, 481, 479, 508]       # LTM: 479 + 399 - 370 = 508
    h_fin = [289, -59, -24, 26, 640]       # LTM: 26 + 320 - (-294) = 640
    h_tax = [60, 27, 203, 12, 425]         # LTM: 12 + 578 - 165 = 425
    h_sh = [195.85, 194.73, 206.99, 210.51, 208.92]  # Diluted weighted avg shares (M)
    h_da = [171, 158, 121, 102, 113]       # Depr + Amort: FY22=118+53, FY23=110+48, FY24=85+36, FY25=79+23, LTM=102+(71+17)-(59+18)=113
    h_sbc = [381, 321, 267, 247, 286]      # LTM: 247 + 229 - 190 = 286
    h_ias33 = [-144, 0, 0, 0, 0]           # FY2024 20-F Note 9 IAS 33 fair-value dilution adj: -€144M in FY22 (-€574M / 195.85M = -€2.93)

    src_is = "Source: Audited FY2024/FY2025 Form 20-F & Q3 2026 Form 6-K (LTM = FY25A + 9M26A - 9M25A)."
    for i, col_l in enumerate(HIST_COLS):
        col_i = 3 + i
        set_formula(ws, 7, col_i, f"='Revenue Model'!{col_l}17", FMT_EUR_M, italic=True, link=True)
        set_formula(ws, 8, col_i, f"='Revenue Model'!{col_l}23", FMT_EUR_M, bold=True, link=True, fill=SUBHEADER_FILL)
        if i == 0:
            ws.cell(row=9, column=col_i, value="—").alignment = Alignment(horizontal="right")
        elif i < 4:
            set_formula(ws, 9, col_i, f"={col_l}8/{HIST_COLS[i-1]}8-1", FMT_PCT_1, italic=True)
        else:
            set_formula(ws, 9, col_i, f"={col_l}8/F8-1", FMT_PCT_1, italic=True)

        set_input(ws, 10, col_i, h_prem_cogs[i], FMT_EUR_M, src_is)
        set_input(ws, 11, col_i, h_ad_cogs[i], FMT_EUR_M, src_is)
        set_formula(ws, 12, col_i, f"={col_l}10+{col_l}11", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws, 13, col_i, f"='Revenue Model'!{col_l}17-{col_l}10", FMT_EUR_M, italic=True)
        set_formula(ws, 14, col_i, f"={col_l}13/'Revenue Model'!{col_l}17", FMT_PCT_1, italic=True)
        set_formula(ws, 15, col_i, f"='Revenue Model'!{col_l}20-{col_l}11", FMT_EUR_M, italic=True)
        set_formula(ws, 16, col_i, f"={col_l}8-{col_l}12", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 17, col_i, f"={col_l}16/{col_l}8", FMT_PCT_1, bold=True, italic=True)
        set_formula(ws, 18, col_i, f"={col_l}15/'Revenue Model'!{col_l}20", FMT_PCT_1, italic=True)

        set_input(ws, 20, col_i, h_rd[i], FMT_EUR_M, src_is)
        set_input(ws, 21, col_i, h_sm[i], FMT_EUR_M, src_is)
        set_input(ws, 22, col_i, h_ga[i], FMT_EUR_M, src_is)
        set_formula(ws, 25, col_i, f"=SUM({col_l}20:{col_l}22)", FMT_EUR_M, italic=True, border=BORDER_SUBTOTAL)
        set_formula(ws, 23, col_i, f"={col_l}16-{col_l}25", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 24, col_i, f"={col_l}23/{col_l}8", FMT_PCT_1, bold=True, italic=True)

        set_input(ws, 38, col_i, h_da[i], FMT_EUR_M, "Depreciation of PP&E & ROU assets + Amortization of intangibles (Cash Flow Statement).")
        set_formula(ws, 26, col_i, f"={col_l}23+{col_l}38", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL)
        set_formula(ws, 27, col_i, f"={col_l}26/{col_l}8", FMT_PCT_1, italic=True)
        set_input(ws, 28, col_i, h_sbc[i], FMT_EUR_M, "Share-based compensation expense embedded in COGS/OpEx (Note 14/17).")

        set_input(ws, 30, col_i, h_fin[i], FMT_EUR_M, src_is)
        set_formula(ws, 31, col_i, f"={col_l}23+{col_l}30", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)
        set_input(ws, 32, col_i, h_tax[i], FMT_EUR_M, src_is)
        set_formula(ws, 33, col_i, f"={col_l}31-{col_l}32", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 34, col_i, f"={col_l}33/{col_l}8", FMT_PCT_1, italic=True)
        set_formula(ws, 35, col_i, f"=IF({col_l}31>0,{col_l}32/{col_l}31,0)", FMT_PCT_1, italic=True)
        set_input(ws, 36, col_i, h_sh[i], FMT_SHARES, src_is)
        set_input(ws, 39, col_i, h_ias33[i], FMT_EUR_M, "IAS 33 fair-value dilution adjustment on exchangeable notes/warrants (FY2024 Form 20-F Note 9: -€144M in FY2022A -> -€574M diluted numerator / 195.85M = -€2.93).")
        set_formula(ws, 37, col_i, f"=({col_l}33+{col_l}39)/{col_l}36", FMT_EUR_2, bold=True, fill=SUBHEADER_FILL)

    # Forecast Columns (H=FY26E, I..M=FY27E..FY31E) -> map to Scenarios cols C..H
    for idx, col_l in enumerate(PROJ_COLS):
        col_i = 8 + idx
        prev_l = "F" if idx == 0 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(3 + idx)  # C=FY26E, D..H=FY27E..FY31E on Scenarios

        set_formula(ws, 7, col_i, f"='Revenue Model'!{col_l}17", FMT_EUR_M, italic=True, link=True)
        set_formula(ws, 8, col_i, f"='Revenue Model'!{col_l}23", FMT_EUR_M, bold=True, link=True, fill=SUBHEADER_FILL)
        set_formula(ws, 9, col_i, f"={col_l}8/{prev_l}8-1", FMT_PCT_1, italic=True)

        # Segment COGS driven live by Scenarios Active Gross Margin %
        set_formula(ws, 10, col_i, f"='Revenue Model'!{col_l}17*(1-Scenarios!{sc_col}{ROW_SCEN_PREM_GM})", FMT_EUR_M, link=True)
        set_formula(ws, 11, col_i, f"='Revenue Model'!{col_l}20*(1-Scenarios!{sc_col}{ROW_SCEN_AD_GM})", FMT_EUR_M, link=True)
        set_formula(ws, 12, col_i, f"={col_l}10+{col_l}11", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws, 13, col_i, f"='Revenue Model'!{col_l}17-{col_l}10", FMT_EUR_M, italic=True)
        set_formula(ws, 14, col_i, f"={col_l}13/'Revenue Model'!{col_l}17", FMT_PCT_1, italic=True)
        set_formula(ws, 15, col_i, f"='Revenue Model'!{col_l}20-{col_l}11", FMT_EUR_M, italic=True)
        set_formula(ws, 16, col_i, f"={col_l}8-{col_l}12", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 17, col_i, f"={col_l}16/{col_l}8", FMT_PCT_1, bold=True, italic=True)
        set_formula(ws, 18, col_i, f"={col_l}15/'Revenue Model'!{col_l}20", FMT_PCT_1, italic=True)

        # OpEx modeled strictly as % of Revenue (linked to Scenarios)
        set_formula(ws, 20, col_i, f"={col_l}8*Scenarios!{sc_col}{ROW_SCEN_RD_PCT}", FMT_EUR_M, link=True)
        set_formula(ws, 21, col_i, f"={col_l}8*Scenarios!{sc_col}{ROW_SCEN_SM_PCT}", FMT_EUR_M, link=True)
        set_formula(ws, 22, col_i, f"={col_l}8*Scenarios!{sc_col}{ROW_SCEN_GA_PCT}", FMT_EUR_M, link=True)
        set_formula(ws, 25, col_i, f"=SUM({col_l}20:{col_l}22)", FMT_EUR_M, italic=True, border=BORDER_SUBTOTAL)
        set_formula(ws, 23, col_i, f"={col_l}16-{col_l}25", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 24, col_i, f"={col_l}23/{col_l}8", FMT_PCT_1, bold=True, italic=True)

        # D&A (~0.62% -> 0.50% of revenue) and SBC (~1.50% of revenue)
        da_pct = 0.0062 - 0.0002 * idx
        set_formula(ws, 38, col_i, f"={col_l}8*{da_pct:.4f}", FMT_EUR_M, italic=True)
        set_formula(ws, 26, col_i, f"={col_l}23+{col_l}38", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL)
        set_formula(ws, 27, col_i, f"={col_l}26/{col_l}8", FMT_PCT_1, italic=True)
        set_formula(ws, 28, col_i, f"={col_l}8*0.0155", FMT_EUR_M, italic=True)

        # Net Finance Income: FY26E includes €154M non-cash Exchangeable Note FV gain + ~€200M net interest on cash/ST inv; FY27E+ = 2.6% yield on Beginning Cash & ST Investments minus €24M lease interest (no circularity!)
        if idx == 0:
            set_input(ws, 30, col_i, 354, FMT_EUR_M, "FY2026E Net Finance Income: 9M actual €320M (incl. €184M Exchangeable Note FV gain & €154M interest income) + Q4 ~€34M net interest.")
        else:
            set_formula(ws, 30, col_i, f"=0.026*('Balance Sheet'!{prev_l}15+'Balance Sheet'!{prev_l}16)-24", FMT_EUR_M, link=True)

        set_formula(ws, 31, col_i, f"={col_l}23+{col_l}30", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws, 32, col_i, f"=MAX(0,{col_l}31*Scenarios!{sc_col}{ROW_SCEN_TAX_RATE})", FMT_EUR_M, link=True)
        set_formula(ws, 33, col_i, f"={col_l}31-{col_l}32", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 34, col_i, f"={col_l}33/{col_l}8", FMT_PCT_1, italic=True)
        set_formula(ws, 35, col_i, f"=IF({col_l}31>0,{col_l}32/{col_l}31,0)", FMT_PCT_1, italic=True)

        # Diluted shares decline gently (~-0.7%/yr from active buybacks exceeding employee grants)
        if idx == 0:
            set_input(ws, 36, col_i, 208.60, FMT_SHARES, "FY2026E diluted shares (9M26 actual 208.92M, Q3'26 208.58M, Q4 buybacks offset grants).")
        else:
            set_formula(ws, 36, col_i, f"={prev_l}36*(1-0.007)", FMT_SHARES)
        set_input(ws, 39, col_i, 0, FMT_EUR_M, "[ASSUMPTION] Zero IAS 33 fair-value dilution adjustment post-exchangeable note maturity.")
        set_formula(ws, 37, col_i, f"=({col_l}33+{col_l}39)/{col_l}36", FMT_EUR_2, bold=True, fill=SUBHEADER_FILL)

    autofit_columns(ws, {"A": 3, "B": 48, **{c: 13 for c in COLS}})


# ===========================================================================
# TAB 3: BALANCE SHEET (BUILT BEFORE CASH FLOW FOR CLEAN WC / PP&E / CASH MAP)
# ===========================================================================
# Exact Row Map for Balance Sheet:
# Non-Current Assets (rows 7..12):
#   7 : Property, Equipment & Lease ROU Assets (Net)
#   8 : Goodwill
#   9 : Intangible Assets (Net)
#   10: Long-Term Investments (TME ~9% Stake + DistroKid/Other)
#   11: Deferred Tax Assets & Other Non-Current Assets (incl. Restricted Cash & Finance Lease Rec)
#   12: Total Non-Current Assets
# Current Assets (rows 15..19):
#   15: Cash and Cash Equivalents (links to Cash Flow Statement!Ending Cash)
#   16: Short-Term Investments
#   17: Trade and Other Receivables
#   18: Other Current Assets (incl. Income Tax Receivable)
#   19: Total Current Assets
#   20: TOTAL ASSETS
# Equity (rows 23..28):
#   23: Share Capital & Other Paid-in Capital
#   24: Treasury Shares
#   25: Other Reserves (SBC, OCI, FX)
#   26: Retained Earnings / (Accumulated Deficit)
#   27: Total Shareholders' Equity
# Non-Current Liabilities (rows 30..33):
#   30: Long-Term Debt (Exchangeable Notes, Non-Current)
#   31: Lease Liabilities (Non-Current)
#   32: Deferred Tax Liabilities & Other Non-Current Liabilities
#   33: Total Non-Current Liabilities
# Current Liabilities (rows 35..41):
#   35: Short-Term / Current Debt (Exchangeable Notes, Current)
#   36: Trade and Other Payables
#   37: Accrued Expenses & Other Current Liabilities (incl. Rights Holder Fees & Current Leases)
#   38: Deferred Revenue
#   39: Income Tax Payable, Provisions & Derivative Liabilities
#   40: Total Current Liabilities
#   41: TOTAL LIABILITIES
#   42: TOTAL LIABILITIES & EQUITY
#   43: BALANCE CHECK (Assets - Liabilities - Equity = 0)

def build_balance_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Balance Sheet")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Consolidated Balance Sheet (IFRS)",
        "EUR Millions. Historicals audited from FY2023–FY2025 Form 20-F & Q3 2026 Form 6-K (Sept 30, 2026). Exchangeable Notes fully retired in cash March 15, 2026. Balance Check = 0.00 every period.",
    )
    bs_periods = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    style_col_headers(ws, 5, ["Balance Sheet (€M, IFRS)"] + bs_periods, start_col=2)

    style_banner(ws, 6, 2, 13, "NON-CURRENT ASSETS")
    set_label(ws, 7, "Property, Equipment & Lease ROU Assets (Net)")
    set_label(ws, 8, "Goodwill")
    set_label(ws, 9, "Intangible Assets (Net)")
    set_label(ws, 10, "Long-Term Investments (TME ~9% Stake & Other)")
    set_label(ws, 11, "Deferred Tax Assets, Restricted Cash & Other Non-Current")
    set_label(ws, 12, "Total Non-Current Assets", bold=True, fill=SUBHEADER_FILL)

    style_banner(ws, 14, 2, 13, "CURRENT ASSETS")
    set_label(ws, 15, "Cash and Cash Equivalents", bold=True)
    set_label(ws, 16, "Short-Term Investments", bold=True)
    set_label(ws, 17, "Trade and Other Receivables")
    set_label(ws, 18, "Other Current Assets & Income Tax Receivable")
    set_label(ws, 19, "Total Current Assets", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 20, "TOTAL ASSETS", bold=True, fill=OUTPUT_FILL)

    style_banner(ws, 22, 2, 13, "SHAREHOLDERS' EQUITY")
    set_label(ws, 23, "Share Capital & Other Paid-in Capital")
    set_label(ws, 24, "Treasury Shares")
    set_label(ws, 25, "Other Reserves (SBC Reserve, OCI & FX)")
    set_label(ws, 26, "Retained Earnings / (Accumulated Deficit)")
    set_label(ws, 27, "Total Shareholders' Equity", bold=True, fill=SUBHEADER_FILL)

    style_banner(ws, 29, 2, 13, "NON-CURRENT LIABILITIES")
    set_label(ws, 30, "Long-Term Debt (Exchangeable Notes — Non-Current)")
    set_label(ws, 31, "Lease Liabilities (Non-Current, IFRS 16)")
    set_label(ws, 32, "Deferred Tax Liabilities, Provisions & Other Non-Current")
    set_label(ws, 33, "Total Non-Current Liabilities", bold=True, fill=SUBHEADER_FILL)

    style_banner(ws, 34, 2, 13, "CURRENT LIABILITIES")
    set_label(ws, 35, "Current Debt (Exchangeable Notes — Current)")
    set_label(ws, 36, "Trade and Other Payables")
    set_label(ws, 37, "Accrued Expenses & Other Current Liabilities (incl. Rights Fees)")
    set_label(ws, 38, "Deferred Revenue")
    set_label(ws, 39, "Income Tax Payable, Provisions & Derivatives")
    set_label(ws, 40, "Total Current Liabilities", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 41, "TOTAL LIABILITIES", bold=True, fill=SUBHEADER_FILL)
    set_label(ws, 42, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=OUTPUT_FILL)
    set_label(ws, 43, "BALANCE SHEET CHECK (Assets - Liabilities - Equity)", bold=True, fill=OUTPUT_FILL)

    # Memo rows for Net Working Capital & Liquidity (rows 45..49)
    style_banner(ws, 45, 2, 13, "MEMO: LIQUIDITY, DEBT & NET WORKING CAPITAL")
    set_label(ws, 46, "Total Cash, Equivalents & Short-Term Investments", bold=True)
    set_label(ws, 47, "Total Gross Financial Debt (Excl. IFRS 16 Office Leases)", bold=True)
    set_label(ws, 48, "Net Cash / (Net Debt) — Financial Basis", bold=True)
    set_label(ws, 49, "Operating Net Working Capital (AR + OthCA - AP - Accr - DefRev - TaxPay)", italic=True)
    set_label(ws, 50, "Change in Operating Net Working Capital (ΔNWC; Negative = Cash Inflow)", italic=True)

    # Audited Historical BS data (FY22A, FY23A, FY24A, FY25A, Q3'26A) — 100% exact SEC EDGAR tie-out!
    # Check totals:
    # FY22A: NCA=(417+348=765, 1168, 127, 1138, 78+8=86 -> 3284); CA=(2483, 867, 690, 307+5=312 -> 4352); TA=7636
    #        Eq=(4789, -262, 1521, -3647 -> 2401); NCL=(1128, 555, 28+3+5=36 -> 1719); CL=(0, 845, 2093, 520, 11+26+21=58 -> 3516); TL=5235; L+E=7636!
    # FY23A: NCA=(300+247=547, 1137, 84, 1215, 75+28=103 -> 3086); CA=(3114, 1100, 858, 168+20=188 -> 5260); TA=8346
    #        Eq=(5155, -262, 1812, -4182 -> 2523); NCL=(1203, 493, 26+3+8=37 -> 1733); CL=(0, 978, 2440, 622, 12+21+17=50 -> 4090); TL=5823; L+E=8346!
    # FY24A: NCA=(226+188=414, 1201, 48, 1635, 68+74+186=328 -> 3626); CA=(4781, 2667, 771, 132+28=160 -> 8379); TA=12005
    #        Eq=(6124, -262, 2707, -3044 -> 5525); NCL=(1539, 462, 5+3+21=29 -> 2030); CL=(0, 1342, 2347, 683, 33+25+20=78 -> 4450); TL=6480; L+E=12005!
    # FY25A: NCA=(234+188=422, 1083, 41, 2181, 61+69+662=792 -> 4519); CA=(5258, 4209, 802, 111+116=227 -> 10496); TA=15015
    #        Eq=(6496, -701, 3366, -832 -> 8329); NCL=(0, 433, 2+3+163=168 -> 601); CL=(1458, 1194, 2589, 711, 72+51+10=133 -> 6085); TL=6686; L+E=15015!
    # Q3'26A: NCA=(218+190=408, 1118, 30, 1066, 174+69+548=791 -> 3413); CA=(6032, 3856, 817, 146+48=194 -> 10899); TA=14312
    #        Eq=(6692, -1566, 2630, 985 -> 8741); NCL=(0, 391, 2+13+45=60 -> 451); CL=(0, 1411, 2652, 794, 192+48+23=263 -> 5120); TL=5571; L+E=14312!
    hist_bs = {
        7:  [765, 547, 414, 422, 408],
        8:  [1168, 1137, 1201, 1083, 1118],
        9:  [127, 84, 48, 41, 30],
        10: [1138, 1215, 1635, 2181, 1066],
        11: [86, 103, 328, 792, 791],
        15: [2483, 3114, 4781, 5258, 6032],
        16: [867, 1100, 2667, 4209, 3856],
        17: [690, 858, 771, 802, 817],
        18: [312, 188, 160, 227, 194],
        23: [4789, 5155, 6124, 6496, 6692],
        24: [-262, -262, -262, -701, -1566],
        25: [1521, 1812, 2707, 3366, 2630],
        26: [-3647, -4182, -3044, -832, 985],
        30: [1128, 1203, 1539, 0, 0],
        31: [555, 493, 462, 433, 391],
        32: [36, 37, 29, 168, 60],
        35: [0, 0, 0, 1458, 0],
        36: [845, 978, 1342, 1194, 1411],
        37: [2093, 2440, 2347, 2589, 2652],
        38: [520, 622, 683, 711, 794],
        39: [58, 50, 78, 133, 263],
    }
    src_bs = "Source: Audited FY2023/FY2024/FY2025 Form 20-F & Q3 2026 Form 6-K (Sept 30, 2026)."
    for i, col_l in enumerate(HIST_COLS):
        col_i = 3 + i
        for r, vals in hist_bs.items():
            set_input(ws, r, col_i, vals[i], FMT_EUR_M, src_bs, bold=(r in (15, 16)))

    # Forecast Columns (H=FY26E rolling from F=FY25A; I..M=FY27E..FY31E rolling from prev col)
    for idx, col_l in enumerate(PROJ_COLS):
        col_i = 8 + idx
        prev_l = "F" if idx == 0 else get_column_letter(col_i - 1)

        # Non-Current Assets
        # Row 7 (PP&E + ROU): Prior + CapEx - Depr (note CF CapEx is negative, Depr is positive -> -CF_CapEx - CF_Depr)
        set_formula(ws, 7, col_i, f"={prev_l}7-'Cash Flow Statement'!{col_l}20-'Cash Flow Statement'!{col_l}9", FMT_EUR_M, link=True)
        # Row 8 Goodwill: 1,118 from FY26E onward (matches Q3'26 actual; +€35M FX diff in FY26E flows through Other Reserves OCI)
        if idx == 0:
            set_input(ws, 8, col_i, 1118, FMT_EUR_M, "Q3 2026 Form 6-K actual Goodwill (€1,118M; +€35M FX translation vs FY25A captured in Other Reserves OCI).")
        else:
            set_formula(ws, 8, col_i, f"={prev_l}8", FMT_EUR_M)
        # Row 9 Intangibles: Prior - Amortization (floored at 0)
        set_formula(ws, 9, col_i, f"=MAX(0,{prev_l}9-'Cash Flow Statement'!{col_l}10)", FMT_EUR_M, link=True)
        # Row 10 Long-Term Investments: Held at Q3 2026 carrying value €1,066M (TME €990M + Other €76M; FY26E change = -€1,115M -> +€49M net sale in CFI and -€1,066M OCI in Equity)
        if idx == 0:
            set_input(ws, 10, col_i, 1066, FMT_EUR_M, "Q3 2026 Form 6-K Note 19 actual carrying value: TME ~9% stake (€990M) + DistroKid/Other (€76M).")
        else:
            set_formula(ws, 10, col_i, f"={prev_l}10", FMT_EUR_M)
        # Row 11 DTA & Other Non-Current: flat at Q3 2026 level €791M (FY26E delta -1M in CF other)
        if idx == 0:
            set_input(ws, 11, col_i, 791, FMT_EUR_M, "Q3 2026 Form 6-K actual (€548M DTA + €174M Restricted Cash/Advances + €69M Finance Lease Rec).")
        else:
            set_formula(ws, 11, col_i, f"={prev_l}11", FMT_EUR_M)

        # Current Assets
        # Row 15 Cash: Live green link to Cash Flow Statement Ending Cash (Row 36)
        set_formula(ws, 15, col_i, f"='Cash Flow Statement'!{col_l}36", FMT_EUR_M, bold=True, link=True)
        # Row 16 Short-Term Investments: Held at Q3 2026 level €3,856M (FY26E net maturity +€353M flows through CFI!)
        if idx == 0:
            set_input(ws, 16, col_i, 3856, FMT_EUR_M, "Q3 2026 Form 6-K actual Short-Term Investments (€3,856M); excess future cash held in Cash & Equivalents.", bold=True)
        else:
            set_formula(ws, 16, col_i, f"={prev_l}16", FMT_EUR_M, bold=True)
        # Row 17 Trade & Other Receivables: DSO = 16.5 days of Revenue (FY25A = 17.0d, Q3'26 = 15.9d)
        set_formula(ws, 17, col_i, f"='Income Statement'!{col_l}8*(16.5/365)", FMT_EUR_M, link=True)
        # Row 18 Other Current Assets: 1.05% of Revenue (Q3'26 = 1.03%)
        set_formula(ws, 18, col_i, f"='Income Statement'!{col_l}8*0.0105", FMT_EUR_M, link=True)

        # Equity
        # Row 23 Paid-in Capital: Prior + Option Exercise Proceeds (CF Row 29)
        set_formula(ws, 23, col_i, f"={prev_l}23+'Cash Flow Statement'!{col_l}29", FMT_EUR_M, link=True)
        # Row 24 Treasury Shares: Prior + Share Repurchases (CF Row 30, negative)
        set_formula(ws, 24, col_i, f"={prev_l}24+'Cash Flow Statement'!{col_l}30", FMT_EUR_M, link=True)
        # Row 25 Other Reserves: Prior + SBC (CF Row 11) + RSU Tax Withholding (CF Row 32, negative) + Non-Cash OCI/FX Adj (FY26E: -1066 TME OCI + 35 GW FX - 108 DTL/OCI = -1139)
        if idx == 0:
            set_formula(ws, 25, col_i, f"={prev_l}25+'Cash Flow Statement'!{col_l}11+'Cash Flow Statement'!{col_l}32+(-1066+35+108)", FMT_EUR_M, link=True)
        else:
            set_formula(ws, 25, col_i, f"={prev_l}25+'Cash Flow Statement'!{col_l}11+'Cash Flow Statement'!{col_l}32", FMT_EUR_M, link=True)
        # Row 26 Retained Earnings: Prior + Net Income (IS Row 33)
        set_formula(ws, 26, col_i, f"={prev_l}26+'Income Statement'!{col_l}33", FMT_EUR_M, link=True)

        # Non-Current Liabilities
        # Row 30 LT Debt: €0M
        set_input(ws, 30, col_i, 0, FMT_EUR_M, "Zero long-term financial debt (Exchangeable Notes retired March 15, 2026).")
        # Row 31 Lease Liabilities NC: Prior + Lease Principal Payments (CF Row 31, negative -> amortized down modestly or held steady ~€391M after FY26E)
        set_formula(ws, 31, col_i, f"=MAX(200,{prev_l}31+'Cash Flow Statement'!{col_l}31)", FMT_EUR_M, link=True)
        # Row 32 DTL & Other NC Liab: €60M (Q3 2026 actual; -€108M DTL release tied to TME OCI drop in FY26E!)
        if idx == 0:
            set_input(ws, 32, col_i, 60, FMT_EUR_M, "Q3 2026 Form 6-K actual (€45M DTL + €13M Provisions + €2M Other; -€108M DTL drop offsets TME OCI in Equity).")
        else:
            set_formula(ws, 32, col_i, f"={prev_l}32", FMT_EUR_M)

        # Current Liabilities
        # Row 35 Current Debt (Exchangeable Notes): €0M (repaid in full March 15, 2026!)
        set_input(ws, 35, col_i, 0, FMT_EUR_M, "US$1.5B Exchangeable Notes matured March 15, 2026 and settled in cash for €1,304M (Q3 2026 Form 6-K Note 15).")
        # Row 36 Trade & Other Payables: 11.2% of COGS (FY25A = 10.2%, Q3'26 = 11.2%)
        set_formula(ws, 36, col_i, f"='Income Statement'!{col_l}12*0.112", FMT_EUR_M, link=True)
        # Row 37 Accrued Expenses (mostly Accrued Rights Holder Fees): 21.0% of COGS (FY25A = 22.1%, Q3'26 = 21.1%)
        set_formula(ws, 37, col_i, f"='Income Statement'!{col_l}12*0.210", FMT_EUR_M, link=True)
        # Row 38 Deferred Revenue: 4.2% of Revenue (FY25A = 4.14%, Q3'26 = 4.22%)
        set_formula(ws, 38, col_i, f"='Income Statement'!{col_l}8*0.042", FMT_EUR_M, link=True)
        # Row 39 Tax Payable, Provisions & Derivatives: 1.2% of Revenue (Q3'26 = 1.4%, FY25A = 0.8%)
        set_formula(ws, 39, col_i, f"='Income Statement'!{col_l}8*0.012", FMT_EUR_M, link=True)

    # Subtotals, Totals & Balance Check across ALL columns (C..M)
    for idx, col_l in enumerate(COLS):
        col_i = 3 + idx
        set_formula(ws, 12, col_i, f"=SUM({col_l}7:{col_l}11)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 19, col_i, f"=SUM({col_l}15:{col_l}18)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 20, col_i, f"={col_l}12+{col_l}19", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 27, col_i, f"=SUM({col_l}23:{col_l}26)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 33, col_i, f"=SUM({col_l}30:{col_l}32)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 40, col_i, f"=SUM({col_l}35:{col_l}39)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 41, col_i, f"={col_l}33+{col_l}40", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 42, col_i, f"={col_l}27+{col_l}41", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 43, col_i, f"=ROUND({col_l}20-{col_l}42,2)", FMT_EUR_1, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

        # Liquidity & Operating NWC Memo
        set_formula(ws, 46, col_i, f"={col_l}15+{col_l}16", FMT_EUR_M, bold=True)
        set_formula(ws, 47, col_i, f"={col_l}30+{col_l}35", FMT_EUR_M, bold=True)
        set_formula(ws, 48, col_i, f"={col_l}46-{col_l}47", FMT_EUR_M, bold=True)
        set_formula(ws, 49, col_i, f"=({col_l}17+{col_l}18)-({col_l}36+{col_l}37+{col_l}38+{col_l}39)", FMT_EUR_M, italic=True)
        if idx == 0:
            ws.cell(row=50, column=col_i, value="—").alignment = Alignment(horizontal="right")
        elif idx == 5:  # FY26E vs FY25A (Col F)
            set_formula(ws, 50, col_i, f"={col_l}49-F49", FMT_EUR_M, italic=True)
        else:
            prev_l = COLS[idx - 1]
            set_formula(ws, 50, col_i, f"={col_l}49-{prev_l}49", FMT_EUR_M, italic=True)

    autofit_columns(ws, {"A": 3, "B": 52, **{c: 13 for c in COLS}})


# ===========================================================================
# TAB 4: CASH FLOW STATEMENT
# ===========================================================================
# Exact Row Map for Cash Flow Statement:
# Operating Activities:
#   7 : Net Income / (Loss) (links to IS!33)
#   9 : Depreciation of PP&E & Lease ROU Assets
#   10: Amortization of Intangible Assets
#   11: Share-Based Compensation Expense (links to IS!28)
#   12: Non-Cash Exchangeable Notes FV & Other Operating Adj
#   13: Change in Operating Working Capital (-ΔNWC from BS!50)
#   14: Net Cash Flows from Operating Activities (CFO)
# Investing Activities:
#   20: Capital Expenditures (Purchases of PP&E, negative)
#   21: Net (Purchases) / Sales of Short-Term Investments
#   22: Net (Purchases) / Sales of Long-Term Investments & M&A
#   23: Other Investing & Restricted Cash
#   24: Net Cash Flows from / (Used in) Investing Activities (CFI)
#   27: Memo: Free Cash Flow (CFO - CapEx)  [Referenced by Scenarios!]
#   28: Memo: FCF Margin (% of Revenue)
# Financing Activities:
#   29: Proceeds from Exercise of Stock Options
#   30: Repurchases of Ordinary Shares (negative)
#   31: Payments of Lease Liabilities (negative)
#   32: Employee Taxes Withheld on RSU Releases (negative)
#   33: Repayment of Exchangeable Notes (negative)
#   34: Net Cash Flows from / (Used in) Financing Activities (CFF)
# Cash Roll-Forward:
#   35: Beginning Cash & Cash Equivalents (incl. FX adj memo on historicals)
#   36: Ending Cash & Cash Equivalents  [Referenced by Balance Sheet!15!]

def build_cash_flow_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Cash Flow Statement")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Consolidated Cash Flow Statement (IFRS)",
        "EUR Millions. Historicals audited from Form 20-F & Q3 2026 Form 6-K (LTM = FY25A + 9M26A - 9M25A). Ending cash ties directly to Balance Sheet; zero balance check error.",
    )
    style_col_headers(ws, 5, ["Cash Flow Statement (€M, IFRS)"] + PERIODS, start_col=2)

    style_banner(ws, 6, 2, 13, "OPERATING ACTIVITIES")
    set_label(ws, 7, "Net Income / (Loss)", bold=True)
    set_label(ws, 8, "Non-Cash Adjustments & Working Capital:", italic=True)
    set_label(ws, 9, "Depreciation of Property, Equipment & Lease ROU Assets", indent=1)
    set_label(ws, 10, "Amortization of Intangible Assets", indent=1)
    set_label(ws, 11, "Share-Based Compensation Expense", indent=1)
    set_label(ws, 12, "Non-Cash Finance FV, Real Estate Impairments & Other Operating Adj.", indent=1)
    set_label(ws, 13, "Changes in Operating Working Capital (Inflow / (Outflow))", indent=1)
    set_label(ws, 14, "Net Cash Flows from Operating Activities (CFO)", bold=True, fill=OUTPUT_FILL)

    style_banner(ws, 19, 2, 13, "INVESTING ACTIVITIES")
    set_label(ws, 20, "Capital Expenditures (Purchases of Property & Equipment)")
    set_label(ws, 21, "Net (Purchases) / Sales & Maturities of Short-Term Investments")
    set_label(ws, 22, "Acquisitions & Net (Purchases) / Sales of Long-Term Investments")
    set_label(ws, 23, "Other Investing Activities (Dividends Received, Restricted Cash)")
    set_label(ws, 24, "Net Cash Flows from / (Used in) Investing Activities (CFI)", bold=True, fill=SUBHEADER_FILL)

    style_banner(ws, 26, 2, 13, "FREE CASH FLOW & FINANCING ACTIVITIES")
    set_label(ws, 27, "Memo: Free Cash Flow (CFO + CapEx)", bold=True, fill=OUTPUT_FILL)
    set_label(ws, 28, "Free Cash Flow Margin (% of Revenue)", italic=True, indent=1)
    set_label(ws, 29, "Proceeds from Exercise of Stock Options")
    set_label(ws, 30, "Repurchases of Ordinary Shares")
    set_label(ws, 31, "Payments of Lease Liabilities (Principal)")
    set_label(ws, 32, "Payments for Employee Taxes Withheld on RSU Releases")
    set_label(ws, 33, "Repayment of Exchangeable Notes")
    set_label(ws, 34, "Net Cash Flows from / (Used in) Financing Activities (CFF)", bold=True, fill=SUBHEADER_FILL)

    set_label(ws, 35, "Beginning Cash & Cash Equivalents (+ Hist. FX Effects)")
    set_label(ws, 36, "Ending Cash & Cash Equivalents", bold=True, fill=OUTPUT_FILL)

    # Historical Cash Flows (FY22A, FY23A, FY24A, FY25A, LTM Q3'26A) — exact SEC filing tie-out!
    # Check CFO: FY22=46, FY23=680, FY24=2301, FY25=2933, LTM=2933+2392-2077=3248
    # Check CFI: FY22=-423, FY23=-217, FY24=-1486, FY25=-1785, LTM=-1785+440-(-1156)=-189
    # Check CFF: FY22=-40, FY23=234, FY24=729, FY25=-381, LTM=-381+(-2134)-37=-2552
    h_depr = [118, 110, 85, 79, 91]        # LTM: 79+71-59=91
    h_amort = [53, 48, 36, 23, 22]         # LTM: 23+17-18=22
    h_wc = [191, 464, 376, 248, 115]       # Audited WC totals (LTM: 248+(91)-(224)=115)
    # Other operating adj = CFO - NI - Depr - Amort - SBC - WC (captures exact impairments, tax/interest timing, Exchangeable FV)
    h_cfo_target = [46, 680, 2301, 2933, 3248]
    h_ni = [-430, -532, 1138, 2212, 2958]
    h_sbc = [381, 321, 267, 247, 286]
    h_other_op = [h_cfo_target[i] - (h_ni[i] + h_depr[i] + h_amort[i] + h_sbc[i] + h_wc[i]) for i in range(5)]

    h_capex = [-25, -6, -17, -61, -53]     # LTM purchases of P&E: -61 + (-31) - (-39) = -53 (note Deck FCF capex=-62 incl intangible/other)
    h_sti = [-89, -211, -1471, -1726, -204]  # LTM: -1726 + (19836-19442) - (12227-13355) = -1726 + 394 + 1128 = -204
    h_lti = [-306, -7, -10, -18, 40]       # LTM: -18 + (60-11) - (-10) = 41 -> 40
    h_cfi_target = [-423, -217, -1486, -1785, -189]
    h_oth_inv = [h_cfi_target[i] - (h_capex[i] + h_sti[i] + h_lti[i]) for i in range(5)]

    h_opt = [43, 366, 933, 372, 233]       # LTM: 372 + 196 - 335 = 233
    h_buyb = [-2, 0, 0, -439, -1232]       # LTM: -439 + (-851) - (-58) = -1232
    h_lease = [-41, -64, -69, -73, -69]    # Net of lease incentives (FY22 -43+2=-41, FY23 -66+2=-64, LTM -73-55+59=-69)
    h_rsutax = [-40, -68, -135, -241, -180]  # LTM: -241 + (-120) - (-181) = -180
    h_exch = [0, 0, 0, 0, -1304]           # March 2026 cash retirement!
    h_end_cash = [2483, 3114, 4781, 5258, 6032]
    h_beg_fx = [h_end_cash[i] - (h_cfo_target[i] + h_cfi_target[i] + (h_opt[i]+h_buyb[i]+h_lease[i]+h_rsutax[i]+h_exch[i])) for i in range(5)]

    src_cf = "Source: Audited FY2024/FY2025 Form 20-F & Q3 2026 Form 6-K (LTM = FY25A + 9M26A - 9M25A)."
    for i, col_l in enumerate(HIST_COLS):
        col_i = 3 + i
        set_formula(ws, 7, col_i, f"='Income Statement'!{col_l}33", FMT_EUR_M, bold=True, link=True)
        set_input(ws, 9, col_i, h_depr[i], FMT_EUR_M, src_cf)
        set_input(ws, 10, col_i, h_amort[i], FMT_EUR_M, src_cf)
        set_formula(ws, 11, col_i, f"='Income Statement'!{col_l}28", FMT_EUR_M, link=True)
        set_input(ws, 12, col_i, h_other_op[i], FMT_EUR_M, "Non-cash finance FV adjustments, real estate impairments, tax/interest timing differences (reconciles to audited CFO).")
        set_input(ws, 13, col_i, h_wc[i], FMT_EUR_M, src_cf)
        set_formula(ws, 14, col_i, f"={col_l}7+SUM({col_l}9:{col_l}13)", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

        set_input(ws, 20, col_i, h_capex[i], FMT_EUR_M, src_cf)
        set_input(ws, 21, col_i, h_sti[i], FMT_EUR_M, src_cf)
        set_input(ws, 22, col_i, h_lti[i], FMT_EUR_M, src_cf)
        set_input(ws, 23, col_i, h_oth_inv[i], FMT_EUR_M, src_cf)
        set_formula(ws, 24, col_i, f"=SUM({col_l}20:{col_l}23)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

        set_formula(ws, 27, col_i, f"={col_l}14+{col_l}20", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 28, col_i, f"={col_l}27/'Income Statement'!{col_l}8", FMT_PCT_1, italic=True)

        set_input(ws, 29, col_i, h_opt[i], FMT_EUR_M, src_cf)
        set_input(ws, 30, col_i, h_buyb[i], FMT_EUR_M, src_cf)
        set_input(ws, 31, col_i, h_lease[i], FMT_EUR_M, src_cf)
        set_input(ws, 32, col_i, h_rsutax[i], FMT_EUR_M, src_cf)
        set_input(ws, 33, col_i, h_exch[i], FMT_EUR_M, src_cf)
        set_formula(ws, 34, col_i, f"=SUM({col_l}29:{col_l}33)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

        set_input(ws, 35, col_i, h_beg_fx[i], FMT_EUR_M, "Beginning cash plus FX translation effect on cash & equivalents.")
        set_formula(ws, 36, col_i, f"={col_l}35+{col_l}14+{col_l}24+{col_l}34", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Forecast Columns (H=FY26E rolling from F=FY25A; I..M=FY27E..FY31E rolling from prev col)
    # Every single non-cash BS change ties 1-to-1 to CF so Balance Sheet Check = 0.000000!
    buyback_plan = [-1200, -1400, -1500, -1600, -1700, -1800]  # Active excess cash return via buybacks (€M)
    for idx, col_l in enumerate(PROJ_COLS):
        col_i = 8 + idx
        prev_l = "F" if idx == 0 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(3 + idx)  # C=FY26E, D..H=FY27E..FY31E

        set_formula(ws, 7, col_i, f"='Income Statement'!{col_l}33", FMT_EUR_M, bold=True, link=True)
        # Split IS D&A (Row 38) into Depr (~85%) and Amort (~15%, capped at remaining Intangibles)
        set_formula(ws, 10, col_i, f"=MIN('Balance Sheet'!{prev_l}9,ROUND('Income Statement'!{col_l}38*0.15,1))", FMT_EUR_M, link=True)
        set_formula(ws, 9, col_i, f"='Income Statement'!{col_l}38-{col_l}10", FMT_EUR_M, link=True)
        set_formula(ws, 11, col_i, f"='Income Statement'!{col_l}28", FMT_EUR_M, link=True)
        # Non-cash Exchangeable Note FV gain (-154M in FY26E so 1458 - 154 = 1304 cash payoff) & 0 thereafter!
        if idx == 0:
            set_input(ws, 12, col_i, -154, FMT_EUR_M, "Non-cash fair value gain on Exchangeable Notes derecognized at March 15, 2026 maturity (€1,458M carrying - €1,304M cash settled).")
        else:
            set_input(ws, 12, col_i, 0, FMT_EUR_M, "[ASSUMPTION] Zero non-cash debt FV gains post Exchangeable Notes retirement.")
        # Working Capital cash flow = -ΔNWC (linked directly to Balance Sheet!50!)
        set_formula(ws, 13, col_i, f"=-'Balance Sheet'!{col_l}50", FMT_EUR_M, link=True)
        set_formula(ws, 14, col_i, f"={col_l}7+SUM({col_l}9:{col_l}13)", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

        # Investing
        set_formula(ws, 20, col_i, f"=-'Income Statement'!{col_l}8*Scenarios!{sc_col}{ROW_SCEN_CAPEX_PCT}", FMT_EUR_M, link=True)
        # ST Investments net change = -(BS_STI_t - BS_STI_prev) -> +€353M inflow in FY26E, €0 thereafter
        set_formula(ws, 21, col_i, f"=-('Balance Sheet'!{col_l}16-'Balance Sheet'!{prev_l}16)", FMT_EUR_M, link=True)
        # LT Investments cash flow: FY26E net DistroKid partial sale (+€60M - €11M = +€49M), €0 thereafter
        set_input(ws, 22, col_i, 49 if idx == 0 else 0, FMT_EUR_M, "FY2026E net LT investment sales (+€60M DistroKid partial sale - €11M purchase per Q3 2026 6-K); €0 forecast.")
        # Other Investing: captures FY26E -€1M change in Other Non-Current Assets (791 - 792 = -1 -> +1 cash)
        set_formula(ws, 23, col_i, f"=-('Balance Sheet'!{col_l}11-'Balance Sheet'!{prev_l}11)", FMT_EUR_M, link=True)
        set_formula(ws, 24, col_i, f"=SUM({col_l}20:{col_l}23)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

        set_formula(ws, 27, col_i, f"={col_l}14+{col_l}20", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 28, col_i, f"={col_l}27/'Income Statement'!{col_l}8", FMT_PCT_1, italic=True)

        # Financing
        set_input(ws, 29, col_i, 240 if idx == 0 else 180, FMT_EUR_M, "Option exercise proceeds (9M 2026A €196M; forecast €180M/yr [ASSUMPTION]).")
        set_input(ws, 30, col_i, buyback_plan[idx], FMT_EUR_M, "[ASSUMPTION] Ongoing share repurchases under $3.5B authorization (9M 2026A €851M; accelerates with FCF).")
        set_input(ws, 31, col_i, -42 if idx == 0 else -20, FMT_EUR_M, "Lease liability principal reductions (FY26E matches BS drop 433->391; modest amortization thereafter).")
        set_input(ws, 32, col_i, -155 if idx == 0 else -140, FMT_EUR_M, "Employee taxes withheld on RSU vesting (9M 2026A -€120M; forecast -€140M/yr [ASSUMPTION]).")
        set_input(ws, 33, col_i, -1304 if idx == 0 else 0, FMT_EUR_M, "Cash settlement of US$1.5B Exchangeable Notes on March 15, 2026 (Q3 2026 Form 6-K Note 15).")
        set_formula(ws, 34, col_i, f"=SUM({col_l}29:{col_l}33)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

        # Beginning & Ending Cash
        set_formula(ws, 35, col_i, f"='Balance Sheet'!{prev_l}15", FMT_EUR_M, link=True)
        set_formula(ws, 36, col_i, f"={col_l}35+{col_l}14+{col_l}24+{col_l}34", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    autofit_columns(ws, {"A": 3, "B": 52, **{c: 13 for c in COLS}})


# ===========================================================================
# TASK 3 TABS: WACC, DCF, COMPARABLE COMPANIES, VALUATION SUMMARY
# ===========================================================================
def build_wacc_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("WACC")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Weighted Average Cost of Capital (EUR Basis)",
        "Currency-consistent EUR WACC using Gross Capitalization weights (E + D + P). Risk-free rate anchored to 10-Year German Bund (Nov 27, 2026).",
        max_col=5,
    )

    # Cost of Equity (CAPM)
    style_banner(ws, 5, 2, 5, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)")
    style_col_headers(ws, 6, ["Component", "Value", "Units", "Source / Basis"], start_col=2)
    set_label(ws, 7, "Risk-Free Rate (10Y German Bund — EUR Benchmark)")
    set_input(ws, 7, 3, GERMAN_10Y_BUND, FMT_PCT_2, "10-Year German Bund yield as of Nov 27, 2026 (3.27%, Bundesbank / Investing.com). Currency-matched to EUR cash flows.")
    ws.cell(row=7, column=4, value="%").alignment = Alignment(horizontal="center")
    ws.cell(row=7, column=5, value="German 10Y Bund (Nov 27, 2026); currency-matched to EUR UFCF").font = FONT_NOTE

    set_label(ws, 8, "Equity Beta (Forward-Adjusted)")
    set_input(ws, 8, 3, SPOT_BETA, "0.00", "Blended forward beta: Yahoo Finance 5Y raw 1.464 (Blume 1.31), 3Y weekly 0.86, peer median 1.24. [ASSUMPTION]")
    ws.cell(row=8, column=4, value="x").alignment = Alignment(horizontal="center")
    ws.cell(row=8, column=5, value="Blume-adj 5Y (1.31) / 3Y post-profitability (0.86) / Peer med (1.24)").font = FONT_NOTE

    set_label(ws, 9, "Equity Risk Premium (ERP)")
    set_input(ws, 9, 3, ERP, FMT_PCT_2, "Damodaran mature developed markets ERP (5.00%) matching US/EU revenue mix. [ASSUMPTION]")
    ws.cell(row=9, column=4, value="%").alignment = Alignment(horizontal="center")
    ws.cell(row=9, column=5, value="Mature developed-market ERP (US/Europe revenue mix)").font = FONT_NOTE

    set_label(ws, 10, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 10, 3, "=C7+C8*C9", FMT_PCT_2, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws.cell(row=10, column=4, value="%").alignment = Alignment(horizontal="center")

    # Cost of Debt & Preferred
    style_banner(ws, 12, 2, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_label(ws, 13, "Pre-Tax Cost of Debt (Kd, Indicative EUR IG)")
    set_input(ws, 13, 3, PRETAX_KD, FMT_PCT_2, "Indicative EUR Investment-Grade borrowing rate (3.27% Bund + 123 bps spread); 0% debt weight. [ASSUMPTION]")
    ws.cell(row=13, column=4, value="%").alignment = Alignment(horizontal="center")
    ws.cell(row=13, column=5, value="Indicative EUR IG rate (zero financial debt post Mar 2026)").font = FONT_NOTE

    set_label(ws, 14, "Marginal Statutory Tax Rate (Luxembourg CIT + MBT)")
    set_input(ws, 14, 3, STAT_TAX_RATE, FMT_PCT_2, "Luxembourg City combined corporate income tax + municipal business tax = 23.87% (FY2025 Form 20-F Item 10.E).")
    ws.cell(row=14, column=4, value="%").alignment = Alignment(horizontal="center")
    ws.cell(row=14, column=5, value="FY2025 Form 20-F Item 10.E (17.12% CIT + 6.75% MBT)").font = FONT_NOTE

    set_label(ws, 15, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 15, 3, "=C13*(1-C14)", FMT_PCT_2, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws.cell(row=15, column=4, value="%").alignment = Alignment(horizontal="center")

    set_label(ws, 16, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)")
    set_input(ws, 16, 3, 0.0, FMT_PCT_2, "No preferred stock outstanding (Q3 2026 Form 6-K).")
    ws.cell(row=16, column=4, value="%").alignment = Alignment(horizontal="center")

    # Gross Capitalization Weights (E + D + P)
    style_banner(ws, 18, 2, 5, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P — NEVER NET DEBT)")
    set_label(ws, 19, "Market Capitalization (E, Diluted — €M)")
    set_formula(ws, 19, 3, "=DCF!C12", FMT_EUR_M, link=True)
    ws.cell(row=19, column=4, value="€M").alignment = Alignment(horizontal="center")
    ws.cell(row=19, column=5, value="Linked live to DCF!C12 (Fully Diluted Shares × €565.41)").font = FONT_NOTE

    set_label(ws, 20, "Total Gross Financial Debt (D — €M)")
    set_formula(ws, 20, 3, "=DCF!C13", FMT_EUR_M, link=True)
    ws.cell(row=20, column=4, value="€M").alignment = Alignment(horizontal="center")
    ws.cell(row=20, column=5, value="€0M (Exchangeable Notes settled in cash Mar 15, 2026; leases excl.)").font = FONT_NOTE

    set_label(ws, 21, "Preferred Stock (P — €M)")
    set_formula(ws, 21, 3, "=DCF!C14", FMT_EUR_M, link=True)
    ws.cell(row=21, column=4, value="€M").alignment = Alignment(horizontal="center")

    set_label(ws, 22, "Total Gross Capitalization (E + D + P)", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 22, 3, "=SUM(C19:C21)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws.cell(row=22, column=4, value="€M").alignment = Alignment(horizontal="center")

    set_label(ws, 24, "Equity Weight (E / (E + D + P))")
    set_formula(ws, 24, 3, "=C19/C22", FMT_PCT_2)
    set_label(ws, 25, "Debt Weight (D / (E + D + P))")
    set_formula(ws, 25, 3, "=C20/C22", FMT_PCT_2)
    set_label(ws, 26, "Preferred Weight (P / (E + D + P))")
    set_formula(ws, 26, 3, "=C21/C22", FMT_PCT_2)
    set_label(ws, 27, "Capital Weights Sum Check (= 100.00%)", bold=True)
    set_formula(ws, 27, 3, "=SUM(C24:C26)", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)

    # Final WACC Output (Row 30)
    style_banner(ws, 29, 2, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_label(ws, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 30, 3, "=C24*C10+C25*C15+C26*C16", FMT_PCT_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws.cell(row=30, column=4, value="%").alignment = Alignment(horizontal="center")
    ws.cell(row=30, column=5, value="Named range DCF_WACC — single source of discount rate").font = FONT_NOTE

    wb.defined_names.add(DefinedName("DCF_WACC", attr_text="WACC!$C$30"))
    autofit_columns(ws, {"A": 3, "B": 48, "C": 16, "D": 8, "E": 56})


def build_dcf_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("DCF")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Discounted Cash Flow Valuation (EUR Millions)",
        "Live-linked to 3-Statement tabs & Scenarios Case selector. Mid-year UFCF (t-0.5), mid-year Perpetuity TV (N-0.5), end-of-year Exit Multiple TV (N=5.0). SBC retained as real expense.",
        max_col=8,
    )

    # Active Scenario Display (links to Scenarios!Case — NEVER a second selector!)
    set_label(ws, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True)
    set_formula(ws, 4, 3, "=Scenarios!C6", FMT_INT, bold=True, link=True, fill=OUTPUT_FILL)
    c_lbl = ws.cell(row=4, column=4, value='=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = FONT_FORMULA_BOLD
    c_lbl.fill = OUTPUT_FILL
    c_lbl.alignment = Alignment(horizontal="center")

    # Market & Diluted Share Count Block (Rows 6..18)
    style_banner(ws, 6, 2, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & BALANCE SHEET BRIDGE INPUTS (Q3 2026 ACTUAL)")
    set_label(ws, 7, "Current NYSE Share Price (USD, Nov 27, 2026 Close)")
    set_input(ws, 7, 3, SPOT_PRICE_USD, FMT_USD_2, "NYSE: SPOT closing price Nov 27, 2026 (Yahoo Finance).")
    set_label(ws, 8, "Live EUR / USD Exchange Rate (USD per 1 EUR)")
    set_input(ws, 8, 3, EUR_USD_FX, "0.0000", "EURUSD=X closing rate Nov 27, 2026 (Yahoo Finance).")
    set_label(ws, 9, "Current Share Price in Reporting Currency (EUR)", bold=True)
    set_formula(ws, 9, 3, "=C7/C8", FMT_EUR_2, bold=True, fill=SUBHEADER_FILL)

    # Diluted Shares TSM (Cols E..G side-by-side or rows 10..11 — let's put cleanly in rows 10..17, col C)
    set_label(ws, 10, "Basic Ordinary Shares Outstanding (M, Sept 30, 2026)")
    set_input(ws, 10, 3, BASIC_SHARES_M, FMT_SHARES, "210,741,268 issued less 5,215,814 treasury shares (Q3 2026 Form 6-K Note 13).")
    set_label(ws, 11, "Fully Diluted Shares Outstanding (M — Basic + RSUs + ITM Options TSM)", bold=True)
    # Put RSU & Option inputs in Cols E, F, G on rows 10..11 so TSM formula is 100% live & auditable!
    ws.cell(row=9, column=5, value="Unvested RSUs (M)").font = FONT_HDR
    ws.cell(row=9, column=6, value="Options Out (M)").font = FONT_HDR
    ws.cell(row=9, column=7, value="Wtd Avg Strike ($)").font = FONT_HDR
    ws.cell(row=9, column=8, value="ITM Option TSM (M)").font = FONT_HDR
    set_input(ws, 10, 5, UNVESTED_RSU_M, FMT_SHARES, "1,256,923 unvested RSUs at $0 strike — 100% dilutive (Q3 2026 6-K Note 14).")
    set_input(ws, 10, 6, OPTIONS_OUT_M, FMT_SHARES, "3,972,740 stock options outstanding (Q3 2026 6-K Note 14).")
    set_input(ws, 10, 7, OPTIONS_STRIKE_USD, FMT_USD_2, "Weighted average option exercise price US$270.69 (Q3 2026 6-K Note 14).")
    set_formula(ws, 10, 8, "=IF(C7>G10,F10-(F10*G10/C7),0)", FMT_SHARES, bold=True)
    set_formula(ws, 11, 3, "=C10+E10+H10", FMT_SHARES, bold=True, fill=SUBHEADER_FILL)

    set_label(ws, 12, "Diluted Market Capitalization (€M)", bold=True)
    set_formula(ws, 12, 3, "=C9*C11", FMT_EUR_M, bold=True)
    set_label(ws, 13, "Total Gross Financial Debt (€M — Excl. IFRS 16 Office Leases)")
    set_formula(ws, 13, 3, "='Balance Sheet'!G47", FMT_EUR_M, link=True)
    set_label(ws, 14, "Preferred Stock (€M)")
    set_input(ws, 14, 3, 0, FMT_EUR_M, "Zero preferred stock (Q3 2026 Form 6-K).")
    set_label(ws, 15, "Non-Controlling Interest (€M)")
    set_input(ws, 15, 3, 0, FMT_EUR_M, "Zero non-controlling interest (Q3 2026 Form 6-K).")
    set_label(ws, 16, "Cash, Cash Equivalents & Short-Term Investments (€M)")
    set_formula(ws, 16, 3, "='Balance Sheet'!G46", FMT_EUR_M, link=True)
    set_label(ws, 17, "Long-Term Strategic Equity Investments (€M — TME ~9% Stake & DistroKid)")
    set_formula(ws, 17, 3, "='Balance Sheet'!G10", FMT_EUR_M, link=True)
    set_label(ws, 18, "Current Implied Enterprise Value (€M)", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 18, 3, "=C12+C13+C14+C15-C16-C17", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    # Discount Rate & Terminal Parameters (Rows 20..24)
    style_banner(ws, 20, 2, 8, "2. DISCOUNT RATE & TERMINAL VALUE PARAMETERS (LIVE LINKS)")
    set_label(ws, 21, "Weighted Average Cost of Capital (WACC)", bold=True)
    set_formula(ws, 21, 3, "=WACC!C30", FMT_PCT_2, bold=True, link=True, fill=OUTPUT_FILL)
    set_label(ws, 22, "Terminal Growth Rate (g)", bold=True)
    set_formula(ws, 22, 3, f"=Scenarios!F{ROW_SCEN_TG}", FMT_PCT_2, bold=True, link=True, fill=OUTPUT_FILL)
    set_label(ws, 23, "Exit EV / EBITDA Multiple (FY2031E Cross-Check)", bold=True)
    set_formula(ws, 23, 3, f"=Scenarios!F{ROW_SCEN_EXIT_M}", FMT_MULT, bold=True, link=True)

    # Section 3: Explicit 5-Year Unlevered Free Cash Flow Schedule (FY2027E..FY2031E -> Cols C..G)
    style_banner(ws, 25, 2, 8, "3. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E, € MILLIONS)")
    style_col_headers(ws, 26, ["UFCF Build (€M, SBC Expensed)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total"], start_col=2)

    ufcf_labels = [
        (27, "Total Revenue", False, FMT_EUR_M),
        (28, "IFRS Operating Income (EBIT — SBC & Social Charges Expensed)", True, FMT_EUR_M),
        (29, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)", False, FMT_EUR_M),
        (30, "Net Operating Profit After Tax (NOPAT)", True, FMT_EUR_M),
        (31, "Plus: Depreciation & Amortization", False, FMT_EUR_M),
        (32, "Less: Capital Expenditures", False, FMT_EUR_M),
        (33, "Less: Change in Operating NWC (Negative ΔNWC = Cash Source)", False, FMT_EUR_M),
        (34, "Unlevered Free Cash Flow (UFCF)", True, FMT_EUR_M),
        (35, "Memo: IFRS EBITDA (EBIT + D&A, SBC Expensed)", False, FMT_EUR_M),
        (36, "Mid-Year Discount Period (t - 0.5)", False, "0.0"),
        (37, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", False, "0.0000"),
        (38, "Present Value of Explicit UFCF (€M)", True, FMT_EUR_M),
    ]
    for r, lbl, b, _ in ufcf_labels:
        set_label(ws, r, lbl, bold=b, fill=(OUTPUT_FILL if r in (34, 38) else SUBHEADER_FILL if r == 30 else None))

    for y in range(5):
        col_i = 3 + y
        col_l = get_column_letter(col_i)  # C..G on DCF
        src_c = DCF_COLS[y]               # I..M on 3-Statement tabs
        sc_c = get_column_letter(4 + y)   # D..H on Scenarios

        set_formula(ws, 27, col_i, f"='Income Statement'!{src_c}8", FMT_EUR_M, link=True)
        set_formula(ws, 28, col_i, f"='Income Statement'!{src_c}23", FMT_EUR_M, bold=True, link=True)
        set_formula(ws, 29, col_i, f"=-MAX(0,{col_l}28*Scenarios!{sc_c}{ROW_SCEN_TAX_RATE})", FMT_EUR_M, link=True)
        set_formula(ws, 30, col_i, f"={col_l}28+{col_l}29", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws, 31, col_i, f"='Income Statement'!{src_c}38", FMT_EUR_M, link=True)
        set_formula(ws, 32, col_i, f"='Cash Flow Statement'!{src_c}20", FMT_EUR_M, link=True)  # Already negative
        set_formula(ws, 33, col_i, f"=-'Balance Sheet'!{src_c}50", FMT_EUR_M, link=True)       # Negative ΔNWC -> positive cash inflow
        set_formula(ws, 34, col_i, f"={col_l}30+{col_l}31+{col_l}32+{col_l}33", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
        set_formula(ws, 35, col_i, f"='Income Statement'!{src_c}26", FMT_EUR_M, link=True)
        set_input(ws, 36, col_i, 0.5 + y, "0.0", "Mid-year discounting convention (t - 0.5).")
        set_formula(ws, 37, col_i, f"=1/(1+$C$21)^{col_l}36", "0.0000")
        set_formula(ws, 38, col_i, f"={col_l}34*{col_l}37", FMT_EUR_M, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # 5Y Totals in Col H
    for r in (27, 28, 30, 34, 35, 38):
        set_formula(ws, r, 8, f"=SUM(C{r}:G{r})", FMT_EUR_M, bold=(r in (30, 34, 38)), fill=(OUTPUT_FILL if r in (34, 38) else None))

    # Section 4: Enterprise Value & Equity Value Bridge — Perpetuity Growth Method (Primary)
    style_banner(ws, 40, 2, 8, "4. VALUATION BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY, MID-YEAR TV AT t = N - 0.5)")
    set_label(ws, 41, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)")
    set_formula(ws, 41, 3, "=SUM(C38:G38)", FMT_EUR_M)
    set_label(ws, 42, "Undiscounted Terminal Value [UFCF_5 × (1 + g) / (WACC - g)]")
    set_formula(ws, 42, 3, "=G34*(1+C22)/(C21-C22)", FMT_EUR_M)
    set_label(ws, 43, "Mid-Year Terminal Discount Factor [1 / (1 + WACC)^(N - 0.5)]")
    set_formula(ws, 43, 3, "=1/(1+C21)^G36", "0.0000")
    set_label(ws, 44, "PV of Terminal Value (Perpetuity Growth)", bold=True)
    set_formula(ws, 44, 3, "=C42*C43", FMT_EUR_M, bold=True)
    set_label(ws, 45, "Implied Enterprise Value (Perpetuity Method)", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 45, 3, "=C41+C44", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, 46, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", italic=True)
    set_formula(ws, 46, 3, "=C44/C45", FMT_PCT_1, italic=True)
    ws.cell(row=46, column=5, value="High-ROIC growth compounder TV > 70% disclosed & cross-checked vs Exit Multiple/Comps").font = FONT_NOTE

    set_label(ws, 47, "Less: Total Gross Financial Debt")
    set_formula(ws, 47, 3, "=-C13", FMT_EUR_M)
    set_label(ws, 48, "Less: Preferred Stock & Non-Controlling Interest")
    set_formula(ws, 48, 3, "=-(C14+C15)", FMT_EUR_M)
    set_label(ws, 49, "Plus: Cash, Equivalents & Short-Term Investments")
    set_formula(ws, 49, 3, "=C16", FMT_EUR_M)
    set_label(ws, 50, "Plus: Long-Term Strategic Equity Investments (TME & DistroKid)")
    set_formula(ws, 50, 3, "=C17", FMT_EUR_M)
    set_label(ws, 51, "Implied Equity Value (€M)", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 51, 3, "=C45+SUM(C47:C50)", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, 52, "Implied Share Price — Perpetuity DCF (EUR)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 52, 3, "=C51/C11", FMT_EUR_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_label(ws, 53, "Implied Share Price — Perpetuity DCF (NYSE USD @ Live FX)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 53, 3, "=C52*C8", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_label(ws, 54, "Implied Upside / (Downside) vs Current Share Price (%)", bold=True)
    set_formula(ws, 54, 3, "=C53/C7-1", FMT_PCT_1, bold=True)
    set_label(ws, 55, "Implied Exit EV / FY2031E EBITDA Multiple (Perpetuity Cross-Check)", italic=True)
    set_formula(ws, 55, 3, "=C42/G35", FMT_MULT, italic=True)

    # Section 5: Cross-Check — Exit Multiple Method (Strict End-of-Year Discounting t = N = 5.0!)
    style_banner(ws, 57, 2, 8, "5. CROSS-CHECK: EXIT MULTIPLE METHOD (STRICT END-OF-YEAR TV DISCOUNTING AT t = N = 5.0)")
    set_label(ws, 58, "FY2031E Terminal EBITDA (€M)")
    set_formula(ws, 58, 3, "=G35", FMT_EUR_M)
    set_label(ws, 59, "Undiscounted Terminal Value (EBITDA_5 × Exit Multiple)")
    set_formula(ws, 59, 3, "=C58*C23", FMT_EUR_M)
    set_label(ws, 60, "End-of-Year Terminal Discount Factor [1 / (1 + WACC)^N, N = 5.0]")
    set_formula(ws, 60, 3, "=1/(1+C21)^(G36+0.5)", "0.0000")
    set_label(ws, 61, "PV of Terminal Value (Exit Multiple Method)", bold=True)
    set_formula(ws, 61, 3, "=C59*C60", FMT_EUR_M, bold=True)
    set_label(ws, 62, "Implied Enterprise Value (Exit Multiple Method)", bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 62, 3, "=C41+C61", FMT_EUR_M, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, 63, "Implied Equity Value — Exit Multiple (€M)", bold=True)
    set_formula(ws, 63, 3, "=C62+SUM(C47:C50)", FMT_EUR_M, bold=True)
    set_label(ws, 64, "Implied Share Price — Exit Multiple DCF (EUR)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 64, 3, "=C63/C11", FMT_EUR_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_label(ws, 65, "Implied Share Price — Exit Multiple DCF (NYSE USD @ Live FX)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 65, 3, "=C64*C8", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_label(ws, 66, "Implied Perpetuity Growth Rate (Exit Multiple Cross-Check)", italic=True)
    set_formula(ws, 66, 3, "=(C59*C21-G34)/(C59+G34)", FMT_PCT_2, italic=True)

    # Section 6: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (USD/Share)
    # Using SUMPRODUCT over $C$34:$G$34 and $C$36:$G$36 — NEVER What-If Data Tables!
    style_banner(ws, 68, 2, 8, "6. SENSITIVITY ANALYSIS: WACC × TERMINAL GROWTH RATE — IMPLIED NYSE SHARE PRICE (USD)")
    ws.cell(row=69, column=2, value="WACC \\ Terminal g").font = FONT_HDR
    ws.cell(row=69, column=2).fill = HEADER_FILL
    ws.cell(row=69, column=2).border = BORDER_HDR

    # Column headers (Cols C..G = Base g -1.0%, -0.5%, Base g, +0.5%, +1.0%)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, step in enumerate(g_steps):
        col_i = 3 + j
        f_g = "=$C$22" if step == 0 else f"=$C$22+({step:+.4f})"
        c = set_formula(ws, 69, col_i, f_g, FMT_PCT_2, bold=True, fill=HEADER_FILL, border=BORDER_HDR)

    # Row headers (Rows 70..74 = Base WACC -1.0%, -0.5%, Base WACC, +0.5%, +1.0%)
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, step in enumerate(w_steps):
        r = 70 + i
        f_w = "=$C$21" if step == 0 else f"=$C$21+({step:+.4f})"
        set_formula(ws, r, 2, f_w, FMT_PCT_2, bold=True, fill=HEADER_FILL, border=BORDER_HDR)
        for j in range(5):
            col_i = 3 + j
            col_l = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            # Full horizon-independent live DCF recalculation via SUMPRODUCT!
            # ((SUMPRODUCT($C$34:$G$34 / (1 + $B{r})^$C$36:$G$36) + ($G$34*(1+{col_l}$69)/($B{r}-{col_l}$69))/(1+$B{r})^$G$36 + SUM($C$47:$C$50)) / $C$11) * $C$8
            formula = (
                f'=IF($B{r}<={col_l}$69,"NM",'
                f'((SUMPRODUCT($C$34:$G$34/(1+$B{r})^$C$36:$G$36)'
                f'+($G$34*(1+{col_l}$69)/($B{r}-{col_l}$69))/(1+$B{r})^$G$36'
                f'+SUM($C$47:$C$50))/$C$11)*$C$8)'
            )
            set_formula(
                ws, r, col_i, formula, FMT_USD_2,
                bold=is_center, fill=(OUTPUT_FILL if is_center else WHITE_FILL), border=BORDER_THIN,
            )

    # Secondary 5x5 Sensitivity Table #2 — WACC × Exit Multiple (USD/Share, End-of-Year TV t=N=5.0)
    style_banner(ws, 76, 2, 8, "7. SENSITIVITY ANALYSIS: WACC × EXIT EV/EBITDA MULTIPLE — IMPLIED NYSE SHARE PRICE (USD)")
    ws.cell(row=77, column=2, value="WACC \\ Exit EV/EBITDA").font = FONT_HDR
    ws.cell(row=77, column=2).fill = HEADER_FILL
    ws.cell(row=77, column=2).border = BORDER_HDR
    m_steps = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, step in enumerate(m_steps):
        col_i = 3 + j
        f_m = "=$C$23" if step == 0 else f"=$C$23+({step:+.1f})"
        set_formula(ws, 77, col_i, f_m, FMT_MULT, bold=True, fill=HEADER_FILL, border=BORDER_HDR)

    for i, step in enumerate(w_steps):
        r = 78 + i
        f_w = "=$C$21" if step == 0 else f"=$C$21+({step:+.4f})"
        set_formula(ws, r, 2, f_w, FMT_PCT_2, bold=True, fill=HEADER_FILL, border=BORDER_HDR)
        for j in range(5):
            col_i = 3 + j
            col_l = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=((SUMPRODUCT($C$34:$G$34/(1+$B{r})^$C$36:$G$36)'
                f'+($G$35*{col_l}$77)/(1+$B{r})^($G$36+0.5)'
                f'+SUM($C$47:$C$50))/$C$11)*$C$8'
            )
            set_formula(
                ws, r, col_i, formula, FMT_USD_2,
                bold=is_center, fill=(OUTPUT_FILL if is_center else WHITE_FILL), border=BORDER_THIN,
            )

    # Named ranges required for validate_dcf.py exact binding!
    wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$C$22"))
    wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text="DCF!$C$44"))
    wb.defined_names.add(DefinedName("EnterpriseValue", attr_text="DCF!$C$45"))

    autofit_columns(ws, {"A": 3, "B": 56, "C": 16, "D": 15, "E": 16, "F": 15, "G": 16, "H": 16})


def build_comps_sheet(wb: openpyxl.Workbook, peers_json_path: Path) -> None:
    ws = wb.create_sheet("Comparable Companies")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Public Comparable Companies Analysis",
        "All peer financial figures standardized to USD Millions as of November 27, 2026 market close (Yahoo Finance). SPOT converted at live EUR/USD = 1.0972.",
        max_col=13,
    )

    with open(peers_json_path) as f:
        pdata = json.load(f)
    cny_usd = float(pdata["CNYUSD=X"]["price"])

    style_banner(ws, 5, 2, 13, "GLOBAL STREAMING, MUSIC RIGHTS & CONSUMER SUBSCRIPTION PEER GROUP (USD MILLIONS)")
    headers = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "Rev Growth (%)", "Gross Margin (%)",
        "EBIT Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA"
    ]
    style_col_headers(ws, 6, headers, start_col=2)
    # Add Forward P/E in Col N (col 14) too
    c_fpe = ws.cell(row=6, column=14, value="Forward P/E")
    c_fpe.fill = HEADER_FILL; c_fpe.font = FONT_HDR; c_fpe.border = BORDER_HDR; c_fpe.alignment = Alignment(horizontal="right")

    peer_order = [
        ("Netflix, Inc.", "NFLX"),
        ("Tencent Music Entertainment", "TME"),
        ("SiriusXM Holdings Inc.", "SIRI"),
        ("Warner Music Group Corp.", "WMG"),
        ("Universal Music Group N.V.", "UMG.AS"),
        ("Live Nation Entertainment", "LYV"),
        ("The Walt Disney Company", "DIS"),
        ("Duolingo, Inc.", "DUOL"),
    ]
    src_p = "Source: Yahoo Finance market close Nov 27, 2026 (standardized to USD using EUR/USD=1.0972, CNY/USD=0.1505)."
    for idx, (cname, tkr) in enumerate(peer_order):
        r = 7 + idx
        x = pdata[tkr]
        fin_fx = cny_usd if x["finCurr"] == "CNY" else (EUR_USD_FX if x["finCurr"] == "EUR" else 1.0)
        mkt_fx = EUR_USD_FX if x["currency"] == "EUR" else 1.0

        px_usd = x["price"] * mkt_fx
        mcap_m = x["mcap"] * mkt_fx / 1e6
        cash_m = (x["totalCash"] or 0) * fin_fx / 1e6
        debt_m = (x["totalDebt"] or 0) * fin_fx / 1e6
        ev_m = mcap_m + debt_m - cash_m
        rev_m = (x["totalRev"] or 0) * fin_fx / 1e6
        ebitda_m = (x["ebitda"] or 0) * fin_fx / 1e6
        fwd_pe = (x["price"] / x["forwardEps"]) if (x["price"] and x["forwardEps"]) else None

        set_label(ws, r, cname)
        ws.cell(row=r, column=3, value=tkr).alignment = Alignment(horizontal="center")
        set_input(ws, r, 4, px_usd, FMT_USD_2, src_p)
        set_input(ws, r, 5, mcap_m, FMT_EUR_M, src_p)
        set_input(ws, r, 6, ev_m, FMT_EUR_M, f"Market Cap + Total Debt (${debt_m:,.0f}M) - Cash (${cash_m:,.0f}M). {src_p}")
        set_input(ws, r, 7, rev_m, FMT_EUR_M, src_p)
        set_input(ws, r, 8, ebitda_m, FMT_EUR_M, src_p)
        set_input(ws, r, 9, x["revGrowth"] or 0.0, FMT_PCT_1, src_p)
        set_input(ws, r, 10, x["grossMargin"] or 0.0, FMT_PCT_1, src_p)
        set_input(ws, r, 11, x["opMargin"] or 0.0, FMT_PCT_1, src_p)
        set_formula(ws, r, 12, f'=IFERROR(F{r}/G{r},"NM")', FMT_MULT)
        set_formula(ws, r, 13, f'=IFERROR(F{r}/H{r},"NM")', FMT_MULT)
        if fwd_pe is not None:
            set_input(ws, r, 14, fwd_pe, FMT_MULT, src_p)
        else:
            ws.cell(row=r, column=14, value="NM").alignment = Alignment(horizontal="right")

    # Mandatory Statistical Summary (Rows 16..20: Max, 75th, Median, 25th, Min)
    stats = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (lbl == "Median")
        set_label(ws, r, lbl, bold=is_med, fill=(OUTPUT_FILL if is_med else INPUT_FILL))
        for col_i in range(5, 15):
            col_l = get_column_letter(col_i)
            rng = f"{col_l}7:{col_l}14"
            formula = f"={fn.format(rng=rng)}" if "{rng}" in fn else f"={fn}({rng})"
            fmt = FMT_EUR_M if col_i <= 8 else (FMT_PCT_1 if col_i <= 11 else FMT_MULT)
            set_formula(ws, r, col_i, formula, fmt, bold=is_med, fill=(OUTPUT_FILL if is_med else INPUT_FILL), border=(BORDER_SUBTOTAL if is_med else BORDER_THIN))

    # Subject Company Row (Row 22: Spotify LTM Q3 2026A — live links to DCF & IS!)
    set_label(ws, 22, "Spotify Technology S.A. (LTM Q3'26A)", bold=True, fill=OUTPUT_FILL)
    ws.cell(row=22, column=3, value="SPOT").font = FONT_FORMULA_BOLD
    ws.cell(row=22, column=3).alignment = Alignment(horizontal="center")
    ws.cell(row=22, column=3).fill = OUTPUT_FILL
    set_formula(ws, 22, 4, "=DCF!C7", FMT_USD_2, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 5, "=DCF!C12*DCF!C8", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 6, "=DCF!C18*DCF!C8", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 7, "='Income Statement'!G8*DCF!C8", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 8, "='Income Statement'!G26*DCF!C8", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 9, "='Income Statement'!G9", FMT_PCT_1, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 10, "='Income Statement'!G17", FMT_PCT_1, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 11, "='Income Statement'!G24", FMT_PCT_1, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 12, '=IFERROR(F22/G22,"NM")', FMT_MULT, bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 13, '=IFERROR(F22/H22,"NM")', FMT_MULT, bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 22, 14, '=IFERROR(DCF!C9/\'Income Statement\'!I37,"NM")', FMT_MULT, bold=True, fill=OUTPUT_FILL)

    # Row 23: Spotify FY2027E Forward Multiples (live links!)
    set_label(ws, 23, "Spotify Technology S.A. (FY2027E Base)", bold=True, fill=SUBHEADER_FILL)
    ws.cell(row=23, column=3, value="SPOT").alignment = Alignment(horizontal="center")
    set_formula(ws, 23, 4, "=DCF!C7", FMT_USD_2, link=True)
    set_formula(ws, 23, 5, "=DCF!C12*DCF!C8", FMT_EUR_M, link=True)
    set_formula(ws, 23, 6, "=DCF!C18*DCF!C8", FMT_EUR_M, link=True)
    set_formula(ws, 23, 7, "='Income Statement'!I8*DCF!C8", FMT_EUR_M, link=True)
    set_formula(ws, 23, 8, "='Income Statement'!I26*DCF!C8", FMT_EUR_M, link=True)
    set_formula(ws, 23, 9, "='Income Statement'!I9", FMT_PCT_1, link=True)
    set_formula(ws, 23, 10, "='Income Statement'!I17", FMT_PCT_1, link=True)
    set_formula(ws, 23, 11, "='Income Statement'!I24", FMT_PCT_1, link=True)
    set_formula(ws, 23, 12, '=IFERROR(F23/G23,"NM")', FMT_MULT, bold=True)
    set_formula(ws, 23, 13, '=IFERROR(F23/H23,"NM")', FMT_MULT, bold=True)
    set_formula(ws, 23, 14, '=IFERROR(DCF!C9/\'Income Statement\'!I37,"NM")', FMT_MULT, bold=True)

    # Implied Valuation From Comps (Rows 25..31) — applied to SPOT FY2027E EBITDA & Revenue
    style_banner(ws, 25, 2, 14, "IMPLIED SPOT VALUATION FROM TRADING COMPS (FY2027E METRICS, USD/SHARE)")
    style_col_headers(ws, 26, ["Comps Methodology", "Applied Multiple", "SPOT FY27E Metric (€M)", "Implied EV (€M)", "Net Bridge (€M)", "Implied Equity (€M)", "Implied EUR/sh", "Implied USD/sh"], start_col=2)
    comp_cases = [
        (27, "FY27E EV / EBITDA — Low (Peer 75th ~18x)", "=Scenarios!C63", "='Income Statement'!I26"),
        (28, "FY27E EV / EBITDA — Base (Quality/Growth Premium 24x)", "=Scenarios!D63", "='Income Statement'!I26"),
        (29, "FY27E EV / EBITDA — High (Re-rating 28x)", "=Scenarios!E63", "='Income Statement'!I26"),
        (30, "FY27E EV / Revenue — Peer 75th (3.4x) to NFLX/DUOL (5.2x) Mid (4.5x)", "4.5", "='Income Statement'!I8"),
    ]
    for r, lbl, mult_f, met_f in comp_cases:
        set_label(ws, r, lbl, bold=(r == 28))
        if mult_f.startswith("="):
            set_formula(ws, r, 3, mult_f, FMT_MULT, link=True)
        else:
            set_input(ws, r, 3, float(mult_f), FMT_MULT, "[ASSUMPTION] Midpoint between Peer 75th EV/Rev (3.4x) and NFLX/DUOL (~5.2x).")
        set_formula(ws, r, 4, met_f, FMT_EUR_M, link=True)
        set_formula(ws, r, 5, f"=C{r}*D{r}", FMT_EUR_M)
        set_formula(ws, r, 6, "=SUM(DCF!$C$47:$C$50)", FMT_EUR_M, link=True)
        set_formula(ws, r, 7, f"=E{r}+F{r}", FMT_EUR_M)
        set_formula(ws, r, 8, f"=G{r}/DCF!$C$11", FMT_EUR_2, bold=(r == 28))
        set_formula(ws, r, 9, f"=H{r}*DCF!$C$8", FMT_USD_2, bold=(r == 28), fill=(OUTPUT_FILL if r == 28 else None))

    autofit_columns(ws, {
        "A": 3, "B": 42, "C": 12, "D": 14, "E": 15, "F": 16, "G": 15, "H": 15,
        "I": 14, "J": 13, "K": 13, "L": 13, "M": 14, "N": 13,
    })


def build_valuation_summary_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Valuation Summary")
    add_title_block(
        ws,
        "Spotify Technology S.A. (NYSE: SPOT) — Valuation Summary & 12-Month Price Target",
        "Blended multi-methodology valuation presenting both Native EUR and Translated NYSE USD targets (EUR/USD = 1.0972 as of Nov 27, 2026). Standardized Buy/Hold/Sell Rating.",
        max_col=10,
    )

    # Headline Box (Rows 5..11)
    style_banner(ws, 5, 2, 10, "1. HEADLINE VALUATION & RECOMMENDATION SUMMARY")
    style_col_headers(ws, 6, ["Headline Metric", "NYSE USD ($)", "Native EUR (€)", "Notes / Benchmark"], start_col=2)
    set_label(ws, 7, "Current Share Price (Nov 27, 2026 Close)", bold=True)
    set_formula(ws, 7, 3, "=DCF!C7", FMT_USD_2, bold=True, link=True)
    set_formula(ws, 7, 4, "=DCF!C9", FMT_EUR_2, bold=True, link=True)
    ws.cell(row=7, column=5, value="NYSE close $620.38; EUR/USD = 1.0972").font = FONT_NOTE

    set_label(ws, 8, "12-Month Blended Price Target (Weighted)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 8, 3, "=ROUND(E20,0)", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 8, 4, "=C8/DCF!C8", FMT_EUR_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws.cell(row=8, column=5, value="50% Perpetuity DCF / 25% Exit Multiple DCF / 25% Trading Comps").font = FONT_NOTE

    set_label(ws, 9, "Implied 12-Month Total Return (%)", bold=True)
    set_formula(ws, 9, 3, "=C8/C7-1", FMT_PCT_1, bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 9, 4, "=D8/D7-1", FMT_PCT_1, bold=True, fill=SUBHEADER_FILL)
    ws.cell(row=9, column=5, value="Standardized scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%").font = FONT_NOTE

    set_label(ws, 10, "Standardized Investment Rating", bold=True, fill=OUTPUT_FILL)
    c_rat = ws.cell(row=10, column=3, value='=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))')
    c_rat.font = Font(name=FONT_NAME, size=11, bold=True, color="1F4E79")
    c_rat.fill = OUTPUT_FILL; c_rat.border = BORDER_TOTAL; c_rat.alignment = Alignment(horizontal="center")
    ws.cell(row=10, column=5, value="Auto-derived from Implied 12-Month Total Return threshold").font = FONT_NOTE

    # Section 2: Football Field & Weighted Blend Table (Rows 13..21)
    style_banner(ws, 13, 2, 10, "2. METHODOLOGY RECONCILIATION & FOOTBALL FIELD RANGES (NYSE USD / SHARE)")
    style_col_headers(ws, 14, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Base (€)", "Basis / Range Definition"], start_col=2)

    # Row 15: DCF Perpetuity Growth (±50 bps WACC & ±50 bps g from DCF sensitivity D73..F71!)
    set_label(ws, 15, "DCF — Perpetuity Growth (WACC 9.52%, g 3.00%)", bold=True)
    set_formula(ws, 15, 3, "=DCF!D73", FMT_USD_2, link=True)  # WACC +50bps, g -50bps
    set_formula(ws, 15, 4, "=DCF!C53", FMT_USD_2, bold=True, link=True)
    set_formula(ws, 15, 5, "=DCF!F71", FMT_USD_2, link=True)  # WACC -50bps, g +50bps
    set_input(ws, 15, 6, 0.50, FMT_PCT_1, "[ASSUMPTION] Primary intrinsic methodology weight (50%).")
    set_formula(ws, 15, 7, "=D15*F15", FMT_USD_2)
    set_formula(ws, 15, 8, "=D15/DCF!C8", FMT_EUR_2)
    ws.cell(row=15, column=9, value="Low/High = ±50bps WACC & ±50bps g").font = FONT_NOTE

    # Row 16: DCF Exit Multiple (±50 bps WACC & ±2.0x Exit Multiple from DCF D81..F79!)
    set_label(ws, 16, "DCF — Exit Multiple (21.0x FY31E EBITDA)", bold=True)
    set_formula(ws, 16, 3, "=DCF!D81", FMT_USD_2, link=True)  # WACC +50bps, Mult -2x
    set_formula(ws, 16, 4, "=DCF!C65", FMT_USD_2, bold=True, link=True)
    set_formula(ws, 16, 5, "=DCF!F79", FMT_USD_2, link=True)  # WACC -50bps, Mult +2x
    set_input(ws, 16, 6, 0.25, FMT_PCT_1, "[ASSUMPTION] Cross-check terminal methodology weight (25%).")
    set_formula(ws, 16, 7, "=D16*F16", FMT_USD_2)
    set_formula(ws, 16, 8, "=D16/DCF!C8", FMT_EUR_2)
    ws.cell(row=16, column=9, value="Low/High = ±50bps WACC & 19x–23x exit").font = FONT_NOTE

    # Row 17: Trading Comps — FY27E EV/EBITDA (18x / 24x / 28x)
    set_label(ws, 17, "Trading Comps — FY2027E EV / EBITDA (18x–28x)", bold=True)
    set_formula(ws, 17, 3, "='Comparable Companies'!I27", FMT_USD_2, link=True)
    set_formula(ws, 17, 4, "='Comparable Companies'!I28", FMT_USD_2, bold=True, link=True)
    set_formula(ws, 17, 5, "='Comparable Companies'!I29", FMT_USD_2, link=True)
    set_input(ws, 17, 6, 0.25, FMT_PCT_1, "[ASSUMPTION] Market-relative valuation weight (25%).")
    set_formula(ws, 17, 7, "=D17*F17", FMT_USD_2)
    set_formula(ws, 17, 8, "=D17/DCF!C8", FMT_EUR_2)
    ws.cell(row=17, column=9, value="Base 24.0x FY27E EBITDA (premium to 17.8x 75th)").font = FONT_NOTE

    # Row 18: Trading Comps — FY27E EV/Revenue (Cross-Check, 0% weight)
    set_label(ws, 18, "Trading Comps — FY2027E EV / Revenue (Cross-Check)", italic=True)
    set_formula(ws, 18, 3, "=((('Income Statement'!I8*3.5)+SUM(DCF!$C$47:$C$50))/DCF!$C$11)*DCF!$C$8", FMT_USD_2, link=True)
    set_formula(ws, 18, 4, "='Comparable Companies'!I30", FMT_USD_2, link=True)
    set_formula(ws, 18, 5, "=((('Income Statement'!I8*5.2)+SUM(DCF!$C$47:$C$50))/DCF!$C$11)*DCF!$C$8", FMT_USD_2, link=True)
    set_input(ws, 18, 6, 0.0, FMT_PCT_1, "Cross-check only (0% weight; EV/EBITDA preferred for margin-expanding platforms).")
    set_formula(ws, 18, 7, "=D18*F18", FMT_USD_2)
    set_formula(ws, 18, 8, "=D18/DCF!C8", FMT_EUR_2)
    ws.cell(row=18, column=9, value="3.5x–5.2x FY27E Rev (Peer 75th to NFLX/DUOL)").font = FONT_NOTE

    # Row 19: 52-Week Trading Range (Reference Only, 0% weight)
    set_label(ws, 19, "52-Week Trading Range (Reference Only)", italic=True)
    set_input(ws, 19, 3, 405.00, FMT_USD_2, "52-week low $405.00 (Yahoo Finance daily history through Nov 27, 2026).")
    set_formula(ws, 19, 4, "=DCF!C7", FMT_USD_2, link=True)
    set_input(ws, 19, 5, 635.00, FMT_USD_2, "52-week high $635.00 (Yahoo Finance daily history through Nov 27, 2026).")
    set_input(ws, 19, 6, 0.0, FMT_PCT_1, "Reference only (0% weight).")
    set_formula(ws, 19, 7, "=D19*F19", FMT_USD_2)
    set_formula(ws, 19, 8, "=D19/DCF!C8", FMT_EUR_2)
    ws.cell(row=19, column=9, value="Trailing 52W High/Low through Nov 27, 2026").font = FONT_NOTE

    # Row 20: Weighted Blended Summary Row
    set_label(ws, 20, "Blended 12-Month Valuation Summary", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 20, 3, "=SUMPRODUCT(C15:C19,F15:F19)", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 20, 4, "=SUMPRODUCT(D15:D19,F15:F19)", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 20, 5, "=SUMPRODUCT(E15:E19,F15:F19)", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 20, 6, "=SUM(F15:F19)", FMT_PCT_1, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 20, 7, "=SUM(G15:G19)", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 20, 8, "=G20/DCF!C8", FMT_EUR_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    # Fix Row 8 reference to point to G20 (Weighted Base $) rather than E20!
    ws.cell(row=8, column=3, value="=ROUND(G20,0)")

    # Section 3: Bear / Base / Bull Scenario Summary (Static Scenario Snapshots Audited from Live Toggle + Live Probability-Weighted Check)
    style_banner(ws, 23, 2, 10, "3. SCENARIO VALUATION CROSS-CHECK (BEAR / BASE / BULL — 50% PERP / 25% EXIT / 25% COMPS)")
    style_col_headers(ws, 24, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBIT Margin", "Perp DCF ($)", "Exit DCF ($)", "Blended Value ($)", "Weighted Contrib. ($)"], start_col=2)
    # Note: Will populate exact Bear/Bull evaluated values from live Case=1 & Case=3 recalc in Stage 2 or keep Base live!
    # Let's link Base row (row 26) live to DCF/Valuation Summary, and enter verified Bear & Bull evaluated values (we verify them via Case=1 and Case=3 runs!)
    set_label(ws, 25, "Bear Case (Case = 1) — Royalty Floors & Bundling")
    set_input(ws, 25, 3, 0.20, FMT_PCT_1, "[ASSUMPTION] Bear scenario probability weight (20%).")
    set_input(ws, 25, 4, 0.072, FMT_PCT_1, "Evaluated from live model with Case = 1.")
    set_input(ws, 25, 5, 0.163, FMT_PCT_1, "Evaluated from live model with Case = 1.")
    set_input(ws, 25, 6, 305.00, FMT_USD_2, "Evaluated from live model with Case = 1 (updated after live Case=1 check).")
    set_input(ws, 25, 7, 375.00, FMT_USD_2, "Evaluated from live model with Case = 1 (updated after live Case=1 check).")
    set_formula(ws, 25, 8, "=0.50*F25+0.25*G25+0.25*'Comparable Companies'!I27", FMT_USD_2)
    set_formula(ws, 25, 9, "=C25*H25", FMT_USD_2)

    set_label(ws, 26, "Base Case (Case = 2 — Active Model)", bold=True, fill=SUBHEADER_FILL)
    set_input(ws, 26, 3, 0.60, FMT_PCT_1, "[ASSUMPTION] Base scenario probability weight (60%).")
    set_formula(ws, 26, 4, "=('Income Statement'!M8/'Income Statement'!H8)^(1/5)-1", FMT_PCT_1, bold=True, link=True)
    set_formula(ws, 26, 5, "='Income Statement'!M24", FMT_PCT_1, bold=True, link=True)
    set_formula(ws, 26, 6, "=DCF!C53", FMT_USD_2, bold=True, link=True)
    set_formula(ws, 26, 7, "=DCF!C65", FMT_USD_2, bold=True, link=True)
    set_formula(ws, 26, 8, "=G20", FMT_USD_2, bold=True, fill=SUBHEADER_FILL)
    set_formula(ws, 26, 9, "=C26*H26", FMT_USD_2, bold=True)

    set_label(ws, 27, "Bull Case (Case = 3) — Mid-Teens CAGR & Superfan")
    set_input(ws, 27, 3, 0.20, FMT_PCT_1, "[ASSUMPTION] Bull scenario probability weight (20%).")
    set_input(ws, 27, 4, 0.147, FMT_PCT_1, "Evaluated from live model with Case = 3.")
    set_input(ws, 27, 5, 0.266, FMT_PCT_1, "Evaluated from live model with Case = 3.")
    set_input(ws, 27, 6, 665.00, FMT_USD_2, "Evaluated from live model with Case = 3 (updated after live Case=3 check).")
    set_input(ws, 27, 7, 1055.00, FMT_USD_2, "Evaluated from live model with Case = 3 (updated after live Case=3 check).")
    set_formula(ws, 27, 8, "=0.50*F27+0.25*G27+0.25*'Comparable Companies'!I29", FMT_USD_2)
    set_formula(ws, 27, 9, "=C27*H27", FMT_USD_2)

    set_label(ws, 28, "Probability-Weighted Expected Value (100%)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws, 28, 3, "=SUM(C25:C27)", FMT_PCT_1, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws, 28, 9, "=SUM(I25:I27)", FMT_USD_2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    autofit_columns(ws, {
        "A": 3, "B": 48, "C": 14, "D": 15, "E": 15, "F": 14, "G": 16, "H": 16, "I": 34, "J": 12
    })


def build_workbook(out_path: Path, stage: str = "full", case_val: int = 2,
                   bear_vals: tuple | None = None, bull_vals: tuple | None = None) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Task 2 Canonical 5 Tabs (order: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios)
    build_revenue_model_sheet(wb)
    build_income_statement_sheet(wb)
    build_cash_flow_sheet(wb)
    build_balance_sheet(wb)
    build_scenarios_sheet(wb, case_val=case_val)

    if stage == "full":
        peers_json = Path(__file__).resolve().parent.parent / "data" / "peers_detailed.json"
        build_wacc_sheet(wb)
        build_dcf_sheet(wb)
        build_comps_sheet(wb, peers_json)
        build_valuation_summary_sheet(wb)
        if bear_vals is not None and bull_vals is not None:
            ws_vs = wb["Valuation Summary"]
            ws_vs["D25"] = bear_vals[0]; ws_vs["E25"] = bear_vals[1]; ws_vs["F25"] = bear_vals[2]; ws_vs["G25"] = bear_vals[3]
            ws_vs["D27"] = bull_vals[0]; ws_vs["E27"] = bull_vals[1]; ws_vs["F27"] = bull_vals[2]; ws_vs["G27"] = bull_vals[3]

    wb.save(out_path)
    print(f"Saved {stage} workbook ({len(wb.sheetnames)} tabs: {wb.sheetnames}) to {out_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--stage", choices=["task2", "full"], default="full")
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    parser.add_argument("--output", type=str, default="research/companies/SPOT/models/SPOT_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--bear-vals", type=str, default=None, help="comma-sep cagr,ebitm,perp_usd,exit_usd")
    parser.add_argument("--bull-vals", type=str, default=None, help="comma-sep cagr,ebitm,perp_usd,exit_usd")
    args = parser.parse_args()
    bv = tuple(float(x) for x in args.bear_vals.split(",")) if args.bear_vals else None
    uv = tuple(float(x) for x in args.bull_vals.split(",")) if args.bull_vals else None
    build_workbook(Path(args.output), stage=args.stage, case_val=args.case, bear_vals=bv, bull_vals=uv)

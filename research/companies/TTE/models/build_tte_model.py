#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial Model & Valuation Workbook for TotalEnergies SE (NYSE: TTE / EPA: TTE.PA)
SEC CIK: 0000879764 | IFRS (USD Millions, except per-share & operational KPIs)
Report Date: 2026-11-30 | Market Close: 2026-11-27

Tabs:
  1. Revenue Model          - 5 actual IFRS operating segments + 5 geographic regions + commodity/ops KPIs
  2. Income Statement       - Full IFRS P&L (FY23A-FY25A, LTM 3Q26, FY26E-FY30E) + Adj. NOI reconciliation
  3. Cash Flow Statement    - Full IFRS CFO/CFI/CFF, Organic FCF, >40% CFFO Shareholder Return Policy
  4. Balance Sheet          - Full IFRS BS (FY23A-FY25A, 3Q26A, FY26E-FY30E) with Perpetual Hybrids & 0.00 check
  5. Scenarios              - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) + driver/output matrix
  6. WACC                   - 3-Tranche Gross-Capitalization USD WACC (Equity / Gross Debt / Perpetual Hybrids)
  7. DCF                    - Live-linked EOY DCF (Perpetuity + Exit Multiple), full Hybrid/NCI bridge, 2x 5x5 SUMPRODUCT grids
  8. Comparable Companies   - 10 global integrated oil & gas majors + Max/75th/Median/25th/Min + implied valuation
  9. Valuation Summary      - Blended 50% DCF Perp / 25% DCF Exit / 25% Comps Target, Rating, Football Field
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/TTE")
DATA_DIR = BASE_DIR / "data"
OUT_XLSX = BASE_DIR / "models" / "TTE_Financial_Model_2026-11-30.xlsx"

# Institutional Style Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LABEL_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="444444")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_KEY = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE = Side(style="double", color="000000")

B_DATA = Border(bottom=THIN)
B_SUBTOTAL = Border(top=THIN, bottom=THIN)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HDR = Border(top=DARK_THIN, bottom=DARK_THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Analyst")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_TITLE
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    if subtitle:
        row += 1
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        cs = ws.cell(row, 1, subtitle)
        cs.font = F_SUBTITLE
        cs.fill = FILL_NAVY
        cs.alignment = AL_L
        ws.row_dimensions[row].height = 18
        for col in range(2, max_col + 1):
            ws.cell(row, col).fill = FILL_NAVY
    return row + 1


def style_section(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row, col, h)
        c.font = F_HDR
        c.fill = FILL_SUBHDR
        c.border = B_HDR
        c.alignment = AL_L if idx == 0 else AL_C


def set_cell(ws, r: int, c: int, val, *, font=F_FORMULA, fill=None, border=None, fmt=None, align=AL_R, comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    if fmt is not None:
        cell.number_format = fmt
    cell.alignment = align
    if comment:
        add_comment(cell, comment)
    return cell


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!{coord}" if " " in sheet else f"{sheet}!{coord}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_workbook() -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Column layout for 3-Statement tabs (Cols B..J):
    # Col A: Line Item
    # Col B (2): FY2023A | Col C (3): FY2024A | Col D (4): FY2025A | Col E (5): LTM 3Q26 (or 3Q26A on BS)
    # Col F (6): FY2026E | Col G (7): FY2027E | Col H (8): FY2028E | Col I (9): FY2029E | Col J (10): FY2030E
    PERIODS_FLOW = ["FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS   = ["FY2023A", "FY2024A", "FY2025A", "3Q26A",     "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    COLS = list(range(2, 11))  # B..J
    FC_COLS = [6, 7, 8, 9, 10]  # F..J

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure & Case selector first so coordinates are locked)
    # =========================================================================
    r = style_banner(
        ws_scen, 1, 9,
        "TOTALENERGIES SE (NYSE: TTE) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | IFRS (USD Millions) | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull)"
    )
    r = 4
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_LABEL_B, fill=FILL_KEY, border=B_BOX, align=AL_L)
    set_cell(ws_scen, 4, 2, 2, font=F_INPUT_B, fill=FILL_KEY, border=B_BOX, fmt=FMT_INT, align=AL_C,
             comment="Workbook-wide Case Selector: 1 = Bear Case, 2 = Base Case (Default), 3 = Bull Case. [ASSUMPTION]")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_B, fill=FILL_KEY, border=B_BOX, align=AL_C)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario driver matrix: Columns B..F = FY26E..FY30E
    # Bear block: rows 8-22 | Base block: rows 25-39 | Bull block: rows 42-56 | Active Case: rows 59-73
    DRIVER_SPECS = [
        # (label, fmt, bear_5y, base_5y, bull_5y, comment)
        ("Brent Crude Oil Price ($/bbl)", FMT_PRICE,
         [90.0, 68.0, 65.0, 65.0, 65.0],
         [93.0, 80.0, 75.0, 75.0, 75.0],
         [96.0, 87.0, 85.0, 85.0, 85.0],
         "FY26E anchored to 9M26 actual $93.9/b (Q3 2026 6-K) & Nov 27 spot $95.44/b; FY27E-30E mid-cycle normalization [ASSUMPTION]"),
        ("European TTF Gas Price ($/MMBtu)", FMT_PRICE,
         [15.5, 9.5, 8.0, 8.0, 8.0],
         [16.5, 12.5, 10.5, 9.8, 9.5],
         [17.5, 14.5, 13.0, 12.5, 12.5],
         "FY26E anchored to 9M26 actual $17.0/MMBtu; FY27E-30E reflects global LNG supply wave normalization [ASSUMPTION]"),
        ("European Refining Margin Marker - ERM ($/bbl)", FMT_PRICE,
         [17.5, 7.0, 6.0, 6.0, 6.0],
         [19.0, 9.5, 7.5, 7.5, 7.5],
         [21.0, 12.0, 10.0, 10.0, 10.0],
         "FY26E anchored to 9M26 actual $19.4/b (3Q26 $33.2/b); normalizes sharply to mid-cycle $7.5/b [ASSUMPTION]"),
        ("E&P External Sales Growth (%)", FMT_PCT,
         [0.09, -0.15, -0.04, 0.02, 0.02],
         [0.14, -0.08, -0.02, 0.04, 0.04],
         [0.17, 0.00, 0.03, 0.04, 0.04],
         "Driven by Brent/gas realizations + ~3%/yr upstream volume growth (GranMorgu, Brazil, Iraq, Uganda) [ASSUMPTION]"),
        ("Integrated LNG External Sales Growth (%)", FMT_PCT,
         [0.08, -0.18, -0.06, 0.04, 0.04],
         [0.16, -0.10, -0.03, 0.06, 0.06],
         [0.22, 0.00, 0.04, 0.07, 0.07],
         "4Q26 >$14/MMBtu guidance + volume expansion toward >50 Mtpa (Qatar NFE/NFS, Rio Grande LNG) [ASSUMPTION]"),
        ("Integrated Power External Sales Growth (%)", FMT_PCT,
         [-0.02, 0.08, 0.08, 0.08, 0.08],
         [0.02, 0.14, 0.12, 0.11, 0.10],
         [0.05, 0.16, 0.15, 0.14, 0.13],
         "Scales from 60 TWh (FY26E, incl. EPH/TTEP JV) toward >100 TWh by FY30E [ASSUMPTION]"),
        ("Refining & Chemicals External Sales Growth (%)", FMT_PCT,
         [0.23, -0.19, -0.05, 0.01, 0.01],
         [0.28, -0.14, -0.05, 0.02, 0.02],
         [0.31, -0.08, -0.02, 0.03, 0.03],
         "9M26 +27.7% YoY on oil/ERM spike; normalizes as crude and refining spreads mean-revert [ASSUMPTION]"),
        ("Marketing & Services External Sales Growth (%)", FMT_PCT,
         [0.19, -0.14, -0.04, 0.01, 0.01],
         [0.22, -0.09, -0.03, 0.02, 0.02],
         [0.25, -0.04, 0.00, 0.03, 0.03],
         "9M26 +22.9% YoY; tracks refined product prices + EV charging & lubricant mix growth [ASSUMPTION]"),
        ("Purchases Net of Inventory (% of Net Sales)", FMT_PCT,
         [0.620, 0.648, 0.650, 0.648, 0.646],
         [0.608, 0.630, 0.634, 0.628, 0.625],
         [0.598, 0.612, 0.614, 0.610, 0.607],
         "9M26 actual 59.9% vs FY25 64.0%; mean-reverts toward 62.5%-63.4% mid-cycle in Base Case [ASSUMPTION]"),
        ("Other Operating Expenses (% of Net Sales)", FMT_PCT,
         [0.154, 0.170, 0.171, 0.169, 0.167],
         [0.150, 0.163, 0.164, 0.161, 0.159],
         [0.148, 0.155, 0.154, 0.152, 0.150],
         "9M26 actual 15.1% vs FY25 17.0%; reflects $7.5B 2026-2030 savings program; SBC remains fully expensed [ASSUMPTION]"),
        ("DD&I (% of Net Sales)", FMT_PCT,
         [0.064, 0.078, 0.082, 0.081, 0.081],
         [0.063, 0.072, 0.076, 0.076, 0.075],
         [0.061, 0.066, 0.068, 0.068, 0.067],
         "Capital base expansion from GranMorgu, LNG, and Power assets (~$14.2B-$16.0B/yr) [ASSUMPTION]"),
        ("Equity Affiliates Earnings ($M)", FMT_USD,
         [3200, 2700, 2600, 2750, 2900],
         [3500, 3400, 3600, 3900, 4200],
         [3800, 4000, 4300, 4600, 4900],
         "9M26 actual $2,515M (+40% YoY); reflects full-year EPH/TTEP 50% JV + Qatar NFE/NFS ramp [ASSUMPTION]"),
        ("Effective Income Tax Rate (% of EBT)", FMT_PCT,
         [0.390, 0.395, 0.395, 0.390, 0.390],
         [0.380, 0.385, 0.385, 0.380, 0.375],
         [0.375, 0.375, 0.375, 0.370, 0.370],
         "FY25 40.5%, 9M26 37.8%; trends modestly lower as lower-tax Integrated Power & LNG mix grows [ASSUMPTION]"),
        ("Organic CapEx - PP&E & Intangibles ($M)", FMT_USD,
         [17200, 15800, 15500, 15500, 15800],
         [17600, 17200, 17000, 17200, 17500],
         [17800, 17800, 18000, 18200, 18500],
         "Anchored to FY25 $16,953M & 9M26 $13,302M; aligned with management $15B-$18B net investment guidance [ASSUMPTION]"),
        ("Annual Share Buybacks ($M)", FMT_USD,
         [6000, 4000, 3500, 3500, 3500],
         [7500, 6500, 6000, 6500, 7000],
         [8500, 9000, 9500, 10000, 10500],
         "Anchored to FY25 $7.7B & 9M26 $3.8B; sustains >40% CFFO shareholder return policy across FY26E-30E [ASSUMPTION]"),
    ]

    BLOCK_STARTS = {"Bear": 8, "Base": 26, "Bull": 44, "Active": 62}
    # Write Bear / Base / Bull blocks
    for b_idx, (bname, start_r) in enumerate([("Bear", 8), ("Base", 26), ("Bull", 44)]):
        style_section(ws_scen, start_r - 2, 7, f"CASE {b_idx+1}: {bname.upper()} CASE OPERATING & COMMODITY DRIVERS")
        style_col_headers(ws_scen, start_r - 1, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"])
        for i, (lbl, fmt, v_bear, v_base, v_bull, cmt) in enumerate(DRIVER_SPECS):
            rr = start_r + i
            vals = [v_bear, v_base, v_bull][b_idx]
            set_cell(ws_scen, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
            for j, val in enumerate(vals):
                set_cell(ws_scen, rr, 2 + j, val, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=fmt,
                         comment=cmt if j == 0 else None)
            set_cell(ws_scen, rr, 7, cmt.split("[")[0].strip(), font=F_NOTE, border=B_DATA, align=AL_L)

    # Active Case block (rows 62..76) driven via CHOOSE(INT($B$4), Bear, Base, Bull)
    act_start = BLOCK_STARTS["Active"]
    style_section(ws_scen, act_start - 2, 7, "ACTIVE SCENARIO DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR)")
    style_col_headers(ws_scen, act_start - 1, ["Active Driver (Dynamic)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case"])
    for i, (lbl, fmt, _, _, _, _) in enumerate(DRIVER_SPECS):
        rr = act_start + i
        r_b, r_m, r_u = 8 + i, 26 + i, 44 + i
        set_cell(ws_scen, rr, 1, lbl, font=F_LABEL_B, border=B_DATA, align=AL_L)
        for j in range(5):
            col_ltr = get_column_letter(2 + j)
            f_str = f"=CHOOSE(INT($B$4),{col_ltr}{r_b},{col_ltr}{r_m},{col_ltr}{r_u})"
            set_cell(ws_scen, rr, 2 + j, f_str, font=F_FORMULA_B, fill=FILL_KEY if i < 3 else None, border=B_DATA, fmt=fmt)
        set_cell(ws_scen, rr, 7, "=$C$4", font=F_FORMULA, border=B_DATA, align=AL_C)

    # DCF Terminal Parameters by Scenario on Scenarios tab (Rows 80..84)
    style_section(ws_scen, 79, 7, "SCENARIO TERMINAL VALUATION PARAMETERS (SHARED WITH DCF TAB)")
    style_col_headers(ws_scen, 80, ["Valuation Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Notes", ""])
    set_cell(ws_scen, 81, 1, "Terminal Perpetuity Growth Rate (g)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_scen, 81, 2, 0.015, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2, comment="Bear Case long-term terminal growth rate [ASSUMPTION]")
    set_cell(ws_scen, 81, 3, 0.020, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2, comment="Base Case long-term terminal growth rate (<= long-term nominal GDP; oil & gas + power growth mix) [ASSUMPTION]")
    set_cell(ws_scen, 81, 4, 0.025, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2, comment="Bull Case long-term terminal growth rate [ASSUMPTION]")
    set_cell(ws_scen, 81, 5, "=CHOOSE(INT($B$4),B81,C81,D81)", font=F_FORMULA_B, fill=FILL_KEY, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_scen, 81, 6, "Strictly < WACC and <= 3.5% nominal GDP ceiling", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_scen, 82, 1, "Terminal Exit EV/EBITDA Multiple (x)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_scen, 82, 2, 4.75, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_MULT, comment="Bear Case exit EV/EBITDA multiple (European discount) [ASSUMPTION]")
    set_cell(ws_scen, 82, 3, 5.50, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_MULT, comment="Base Case exit EV/EBITDA multiple (anchored to 10-peer median 5.41x & Integrated Power re-rating) [ASSUMPTION]")
    set_cell(ws_scen, 82, 4, 6.25, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_MULT, comment="Bull Case exit EV/EBITDA multiple (Supermajor median 6.09x+) [ASSUMPTION]")
    set_cell(ws_scen, 82, 5, "=CHOOSE(INT($B$4),B82,C82,D82)", font=F_FORMULA_B, fill=FILL_KEY, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_scen, 82, 6, "Cross-checked vs. 10-peer median 5.41x & Supermajor median 6.09x", font=F_NOTE, border=B_DATA, align=AL_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$81")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$81")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$81")

    # Map Active Driver row numbers on Scenarios tab (rows 62..76)
    SC_BRENT = 62
    SC_TTF   = 63
    SC_ERM   = 64
    SC_G_EP  = 65
    SC_G_LNG = 66
    SC_G_PWR = 67
    SC_G_RC  = 68
    SC_G_MS  = 69
    SC_PURCH = 70
    SC_OPEX  = 71
    SC_DDI   = 72
    SC_EQAFF = 73
    SC_TAX   = 74
    SC_CAPEX = 75
    SC_BUYB  = 76

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 10,
        "TOTALENERGIES SE (NYSE: TTE) — FIVE-SEGMENT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except operational KPIs) | Sources: FY2025 Form 20-F (Notes 3 & 4) & Q3 2026 Form 6-K"
    )
    style_col_headers(ws_rev, 4, ["Line Item (USD Millions)"] + PERIODS_FLOW)

    # Section A: Commodity & Operational KPIs (Rows 5..12)
    style_section(ws_rev, 5, 10, "A. COMMODITY BENCHMARKS & MULTI-ENERGY OPERATIONAL KPIs")
    ops_rows = [
        (6,  "Brent Crude Oil ($/bbl)",       [82.6, 80.8, 69.1, 86.2], FMT_PRICE, SC_BRENT, "FY23-25 20-F Item 5; LTM 3Q26 blended Q4'25-Q3'26 actuals"),
        (7,  "European TTF Gas ($/MMBtu)",    [13.1, 10.9, 12.6, 15.8], FMT_PRICE, SC_TTF,   "FY23-25 20-F; Q3 2026 6-K Table 3"),
        (8,  "European Refining Margin ($/b)",[11.0,  6.2,  6.4, 16.2], FMT_PRICE, SC_ERM,   "FY23-25 20-F; 9M26 actual $19.4/b (3Q26 $33.2/b)"),
    ]
    for rr, lbl, hist4, fmt, sc_r, cmt in ops_rows:
        set_cell(ws_rev, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
        for j, v in enumerate(hist4):
            set_cell(ws_rev, rr, 2 + j, v, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=fmt, comment=cmt if j == 0 else None)
        for j, fc in enumerate(FC_COLS):
            sc_col = get_column_letter(2 + j)
            set_cell(ws_rev, rr, fc, f"=Scenarios!{sc_col}{sc_r}", font=F_LINK, border=B_DATA, fmt=fmt)

    # Physical volume KPIs (Rows 9..11)
    phys_rows = [
        (9,  "Hydrocarbon Production (kboe/d)", [2483, 2434, 2529, 2492, 2540, 2615, 2710, 2810, 2910], FMT_INT, "20-F Item 5 & Q3 2026 6-K Table 17; ~3%/yr growth to ~3.0 Mboe/d [ASSUMPTION]"),
        (10, "Integrated LNG Sales (Mtpa)",     [44.3, 39.8, 42.1, 43.4, 44.0, 45.8, 47.8, 49.5, 51.5], FMT_DEC1, "20-F & Q3 2026 6-K Table 30 (32.9 Mt 9M26); scaling >50 Mtpa [ASSUMPTION]"),
        (11, "Net Power Production (TWh)",      [33.4, 41.1, 48.1, 56.9, 60.0, 74.0, 84.0, 94.0, 104.0], FMT_DEC1, "Q3 2026 6-K Table 35 (44.3 TWh 9M26, 60 TWh FY26E obj); >100 TWh by 2030 [ASSUMPTION]"),
    ]
    for rr, lbl, vals9, fmt, cmt in phys_rows:
        set_cell(ws_rev, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
        for j, v in enumerate(vals9):
            set_cell(ws_rev, rr, 2 + j, v, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=fmt, comment=cmt if j in (0, 4) else None)

    # Section B: External Sales by Actual IFRS Operating Segment (Rows 13..26)
    style_section(ws_rev, 13, 10, "B. EXTERNAL SALES BY ACTUAL IFRS OPERATING SEGMENT (NOTE 3)")
    # Exact historical external sales (FY23A, FY24A, FY25A, LTM 3Q26 = FY25 + 9M26 - 9M25):
    # E&P:   6,561 | 5,655 | 5,590 | 5,590 + 4,593 - 4,330 = 5,853
    # LNG:  12,086 | 9,885 |10,096 | 10,096 + 8,280 - 7,669 = 10,707
    # Pwr:  27,337 |22,127 |19,587 | 19,587 + 13,508 - 13,880 = 19,215
    # R&C: 101,203 |93,515 |87,207 | 87,207 + 83,750 - 65,591 = 105,366
    # M&S:  89,909 |83,341 |78,708 | 78,708 + 72,604 - 59,083 = 92,229
    # Corp:     32 |    27 |     8 | 8 + 18 - 19 = 7
    # Total:237,128|214,550|201,196| 233,377
    SEG_SPECS = [
        (14, "Exploration & Production (E&P)", [6561, 5655, 5590, 5853], SC_G_EP,  "FY2025 20-F Note 3 & Q3 2026 6-K Tables 111/113"),
        (15, "Integrated LNG",                 [12086, 9885, 10096, 10707], SC_G_LNG, "FY2025 20-F Note 3 & Q3 2026 6-K Tables 111/113"),
        (16, "Integrated Power",               [27337, 22127, 19587, 19215], SC_G_PWR, "FY2025 20-F Note 3 & Q3 2026 6-K Tables 111/113"),
        (17, "Refining & Chemicals (R&C)",     [101203, 93515, 87207, 105366], SC_G_RC, "FY2025 20-F Note 3 & Q3 2026 6-K Tables 111/113"),
        (18, "Marketing & Services (M&S)",     [89909, 83341, 78708, 92229], SC_G_MS, "FY2025 20-F Note 3 & Q3 2026 6-K Tables 111/113"),
        (19, "Corporate & Other",              [32, 27, 8, 7], None, "FY2025 20-F Note 3 & Q3 2026 6-K Tables 111/113"),
    ]
    for rr, lbl, hist4, sc_g, cmt in SEG_SPECS:
        set_cell(ws_rev, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
        for j, v in enumerate(hist4):
            set_cell(ws_rev, rr, 2 + j, v, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD, comment=cmt if j == 0 else None)
        for j, fc in enumerate(FC_COLS):
            # FY26E grows off FY25A (Col D); FY27E..30E grow off prior forecast col!
            prev_col = "D" if j == 0 else get_column_letter(fc - 1)
            sc_col = get_column_letter(2 + j)
            if sc_g is not None:
                set_cell(ws_rev, rr, fc, f"={prev_col}{rr}*(1+Scenarios!{sc_col}{sc_g})", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            else:
                set_cell(ws_rev, rr, fc, 20, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)

    # Row 20: Total External Sales (Gross IFRS)
    REV_TOT_ROW = 20
    set_cell(ws_rev, REV_TOT_ROW, 1, "Total External Sales (Gross IFRS)", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    for col in COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, REV_TOT_ROW, col, f"=SUM({cl}14:{cl}19)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)

    # Row 21: YoY Growth %
    set_cell(ws_rev, 21, 1, "Total Sales YoY Growth (%)", font=F_LABEL_I, border=B_DATA, align=AL_L)
    set_cell(ws_rev, 21, 2, "—", font=F_LABEL_I, border=B_DATA, align=AL_C)
    for col in range(3, 11):
        cl = get_column_letter(col)
        # LTM (col 5) vs FY25A (col 4); FY26E (col 6) vs FY25A (col 4); FY27E+ vs prior col
        base_cl = "D" if col in (5, 6) else get_column_letter(col - 1)
        set_cell(ws_rev, 21, col, f"=({cl}20/{base_cl}20)-1", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)

    # Segment Mix % (Rows 22..26)
    for i, (src_r, lbl) in enumerate([(14,"E&P % of External Sales"),(15,"Integrated LNG % of External Sales"),(16,"Integrated Power % of External Sales"),(17,"Refining & Chemicals % of External Sales"),(18,"Marketing & Services % of External Sales")]):
        rr = 22 + i
        set_cell(ws_rev, rr, 1, lbl, font=F_LABEL_I, border=B_DATA, align=AL_L)
        for col in COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, rr, col, f"={cl}{src_r}/{cl}$20", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)

    # Section C: External Sales by Geography (Note 4, Rows 28..35)
    style_section(ws_rev, 28, 10, "C. EXTERNAL SALES BY GEOGRAPHY (FY2025 FORM 20-F, NOTE 4)")
    # Exact 20-F Note 4: France (55610, 49269, 45866), Rest of Europe (97662, 89077, 90558),
    # North America (22219, 17915, 14463), Africa (21709, 21901, 20012), Rest of World (39928, 36388, 30297)
    GEO_SPECS = [
        (29, "France",           [55610, 49269, 45866], [0.226, 0.224, 0.222, 0.220, 0.218, 0.215]),
        (30, "Rest of Europe",   [97662, 89077, 90558], [0.448, 0.446, 0.444, 0.442, 0.440, 0.438]),
        (31, "North America",    [22219, 17915, 14463], [0.075, 0.077, 0.080, 0.083, 0.086, 0.090]),
        (32, "Africa",           [21709, 21901, 20012], [0.099, 0.099, 0.098, 0.098, 0.098, 0.097]),
        (33, "Rest of the World",[39928, 36388, 30297], None),  # Residual formula so Geography ties exactly to Total Sales!
    ]
    for rr, lbl, hist3, shares6 in GEO_SPECS:
        set_cell(ws_rev, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
        for j, v in enumerate(hist3):
            set_cell(ws_rev, rr, 2 + j, v, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="FY2025 Form 20-F Note 4 (Geographical Area)" if j == 0 else None)
        for j, col in enumerate(range(5, 11)):  # LTM + FY26E..30E
            cl = get_column_letter(col)
            if shares6 is not None:
                set_cell(ws_rev, rr, col, f"={cl}$20*{shares6[j]}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD,
                         comment="Geographic share mix projection anchored to FY2025 Note 4 [ASSUMPTION]" if j == 0 else None)
            else:
                set_cell(ws_rev, rr, col, f"={cl}$20-SUM({cl}29:{cl}32)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)

    set_cell(ws_rev, 34, 1, "Total Geographic External Sales", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_rev, 35, 1, "Segment vs. Geography Reconciliation Check (Must = 0)", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    for col in COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"=SUM({cl}29:{cl}33)", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_rev, 35, col, f"={cl}20-{cl}34", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)

    # Section D: Segment Adjusted Net Operating Income (NOI) & Multi-Energy Mix (Rows 37..45)
    style_section(ws_rev, 37, 10, "D. SEGMENT ADJUSTED NET OPERATING INCOME (NOI) — MULTI-ENERGY EARNINGS MIX")
    # Historical Adjusted NOI: FY23A, FY24A, FY25A, LTM 3Q26 (= FY25 + 9M26 - 9M25)
    # E&P:  10942 | 10004 | 8399 | 8399 + 8964 - 6594 = 10769
    # LNG:   6200 |  4869 | 4109 | 4109 + 4010 - 3187 =  4932
    # Pwr:   1853 |  2173 | 2215 | 2215 + 1680 - 1651 =  2244
    # R&C:   4654 |  2160 | 2378 | 2378 + 7000 - 1377 =  8001
    # M&S:   1458 |  1360 | 1373 | 1373 + 1229 - 1032 =  1570
    # Corp:  -423 |  -592 | -647 | -647 - 679 + 456   =  -870
    # Total:24684 | 19974 |17827 | 26646
    # Forecast Adjusted NOI dynamically driven by Commodity Deck (Brent, TTF, ERM) + Volume/Power Growth!
    noi_hist = [
        (38, "Exploration & Production — Adj. NOI", [10942, 10004, 8399, 10769],
         lambda cl, j: f"=ROUND((8400+({cl}6-69.1)*240)*(1+{0.03*j:.2f}),0)"),
        (39, "Integrated LNG — Adj. NOI",           [6200, 4869, 4109, 4932],
         lambda cl, j: f"=ROUND((4100+({cl}7-12.6)*220+({cl}6-69.1)*35)*({cl}10/42.1),0)"),
        (40, "Integrated Power — Adj. NOI",         [1853, 2173, 2215, 2244],
         lambda cl, j: f"=ROUND(2215*({cl}11/48.1)*0.90,0)"),
        (41, "Refining & Chemicals — Adj. NOI",     [4654, 2160, 2378, 8001],
         lambda cl, j: f"=ROUND(1400+({cl}8-5.0)*480,0)"),
        (42, "Marketing & Services — Adj. NOI",     [1458, 1360, 1373, 1570],
         lambda cl, j: f"=ROUND(1450*(1+{0.025*j:.3f}),0)"),
        (43, "Corporate — Adj. NOI",                [-423, -592, -647, -870],
         lambda cl, j: "=-750"),
    ]
    for rr, lbl, h4, f_fn in noi_hist:
        set_cell(ws_rev, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
        for j, v in enumerate(h4):
            set_cell(ws_rev, rr, 2 + j, v, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="FY2025 20-F Note 3 & Q3 2026 6-K Tables 0/111/113" if j == 0 else None)
        for j, fc in enumerate(FC_COLS):
            cl = get_column_letter(fc)
            set_cell(ws_rev, rr, fc, f_fn(cl, j), font=F_FORMULA, border=B_DATA, fmt=FMT_USD)

    set_cell(ws_rev, 44, 1, "Total Adjusted Net Operating Income (NOI)", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_rev, 45, 1, "Integrated Power Share of Total Segment Adj. NOI (%)", font=F_LABEL_I, border=B_DATA, align=AL_L)
    for col in COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 44, col, f"=SUM({cl}38:{cl}43)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        set_cell(ws_rev, 45, col, f"={cl}40/SUM({cl}38:{cl}42)", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS Consolidated P&L)
    # =========================================================================
    style_banner(
        ws_is, 1, 10,
        "TOTALENERGIES SE (NYSE: TTE) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | SBC Fully Expensed Inside Operating Expenses"
    )
    style_col_headers(ws_is, 4, ["Income Statement (IFRS, USD Millions)"] + PERIODS_FLOW)

    # Row map on Income Statement:
    # 5: Revenue (Gross Sales) = 'Revenue Model'!20  [Exact XBRL RevenueFromContractsWithCustomers]
    # 6: Less: Excise Taxes
    # 7: Revenues from Sales (Net of Excise)
    # 8: Purchases, Net of Inventory Variation
    # 9: Gross Profit (Net Sales - Purchases) [Memo Gross Margin]
    # 10: Other Operating Expenses (incl. SBC)
    # 11: Exploration Costs
    # 12: Depreciation, Depletion & Impairment (DD&I)
    # 13: Core Operating Income (Before Other & Eq. Affiliates)
    # 14: Other Operating Income / (Expense), Net
    # 15: Net Income from Equity Affiliates
    # 16: Operating Income (IFRS EBIT incl. Equity Affiliates)
    # 17:   EBIT Margin (% of Gross Sales)
    # 18: Memo: IFRS EBITDA (EBIT + DD&I)
    # 19:   EBITDA Margin (% of Gross Sales)
    # 20: Financial Interest on Debt
    # 21: Financial Income from Cash & Equivalents
    # 22: Cost of Net Debt
    # 23: Other Financial Income / (Expense), Net
    # 24: Pre-Tax Income (EBT)
    # 25: Income Taxes
    # 26:   Effective Tax Rate (%)
    # 27: Consolidated Net Income
    # 28: Less: Non-Controlling Interests (NCI)
    # 29: Net Income — TotalEnergies Share
    # 30:   Net Margin (% of Gross Sales)
    # 31: Memo: Perpetual Hybrid Coupons (Deducted from Equity for EPS)
    # 32: Net Income Available to Common Shareholders (After Hybrid Coupons)
    # 33: Weighted-Average Diluted Shares (Millions)
    # 34: Diluted EPS (USD / Share)
    # 35: Memo: Stock-Based Compensation (Expensed in Row 10)
    # 36: Memo: Adjusted Net Operating Income (NOI)
    # 37: Memo: IFRS-to-Adjusted NOI Variance (Inventory Val. / Fair Value / Special Items)

    IS_REV      = 5
    IS_EXCISE   = 6
    IS_NETREV   = 7
    IS_PURCH    = 8
    IS_GP       = 9
    IS_OPEX     = 10
    IS_EXPL     = 11
    IS_DDI      = 12
    IS_COREEBIT = 13
    IS_OTHEROP  = 14
    IS_EQAFF    = 15
    IS_EBIT     = 16
    IS_EBITM    = 17
    IS_EBITDA   = 18
    IS_EBITDAM  = 19
    IS_INTDEBT  = 20
    IS_INTCASH  = 21
    IS_COSTND   = 22
    IS_OTHFIN   = 23
    IS_EBT      = 24
    IS_TAX      = 25
    IS_TAXR     = 26
    IS_NICONS   = 27
    IS_NCI      = 28
    IS_NITTE    = 29
    IS_NETM     = 30
    IS_HYBCPN   = 31
    IS_NICOM    = 32
    IS_SHARES   = 33
    IS_EPS      = 34
    IS_SBC      = 35
    IS_ADJNOI   = 36
    IS_ADJV     = 37

    is_labels = [
        (IS_REV,      "Revenue (Total Gross Sales, IFRS)", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (IS_EXCISE,   "Less: Excise Taxes", F_LABEL, None, B_DATA),
        (IS_NETREV,   "Revenues from Sales (Net of Excise)", F_LABEL_B, None, B_SUBTOTAL),
        (IS_PURCH,    "Purchases, Net of Inventory Variation", F_LABEL, None, B_DATA),
        (IS_GP,       "Gross Margin Contribution (Net Sales - Purchases)", F_LABEL_B, None, B_SUBTOTAL),
        (IS_OPEX,     "Other Operating Expenses (incl. SBC)", F_LABEL, None, B_DATA),
        (IS_EXPL,     "Exploration Costs", F_LABEL, None, B_DATA),
        (IS_DDI,      "Depreciation, Depletion & Impairment (DD&I)", F_LABEL, None, B_DATA),
        (IS_COREEBIT, "Core Operating Income (Excl. Other & Eq. Affiliates)", F_LABEL_B, None, B_SUBTOTAL),
        (IS_OTHEROP,  "Other Operating Income / (Expense), Net", F_LABEL, None, B_DATA),
        (IS_EQAFF,    "Equity Method Affiliates Earnings", F_LABEL, None, B_DATA),
        (IS_EBIT,     "Operating Income (IFRS EBIT incl. Equity Affiliates)", F_LABEL_B, FILL_KEY, B_SUBTOTAL),
        (IS_EBITM,    "  EBIT Margin (% of Gross Sales)", F_LABEL_I, None, B_DATA),
        (IS_EBITDA,   "EBITDA (IFRS EBIT + DD&I)", F_LABEL_B, FILL_KEY, B_SUBTOTAL),
        (IS_EBITDAM,  "  EBITDA Margin (% of Gross Sales)", F_LABEL_I, None, B_DATA),
        (IS_INTDEBT,  "Financial Interest on Debt", F_LABEL, None, B_DATA),
        (IS_INTCASH,  "Financial Income from Cash & Equivalents", F_LABEL, None, B_DATA),
        (IS_COSTND,   "Cost of Net Debt", F_LABEL_B, None, B_SUBTOTAL),
        (IS_OTHFIN,   "Other Financial Income / (Expense), Net", F_LABEL, None, B_DATA),
        (IS_EBT,      "Pre-Tax Income (EBT)", F_LABEL_B, None, B_SUBTOTAL),
        (IS_TAX,      "Income Taxes", F_LABEL, None, B_DATA),
        (IS_TAXR,     "  Effective Tax Rate (% of EBT)", F_LABEL_I, None, B_DATA),
        (IS_NICONS,   "Consolidated Net Income (IFRS)", F_LABEL_B, None, B_SUBTOTAL),
        (IS_NCI,      "Less: Non-Controlling Interests", F_LABEL, None, B_DATA),
        (IS_NITTE,    "Net Income — TotalEnergies Share", F_LABEL_B, FILL_KEY, B_TOTAL),
        (IS_NETM,     "  Net Income Margin (% of Gross Sales)", F_LABEL_I, None, B_DATA),
        (IS_HYBCPN,   "Memo: Perpetual Hybrid Note Coupons (Deducted from Equity)", F_LABEL_I, None, B_DATA),
        (IS_NICOM,    "Net Income Attributable to Common Shares (EPS Basis)", F_LABEL_B, None, B_SUBTOTAL),
        (IS_SHARES,   "Weighted-Average Diluted Shares (Millions)", F_LABEL, None, B_DATA),
        (IS_EPS,      "Diluted Earnings Per Share (USD)", F_LABEL_B, FILL_KEY, B_TOTAL),
        (IS_SBC,      "Memo: Stock-Based Compensation (Expensed in Other OpEx)", F_LABEL_I, None, B_DATA),
        (IS_ADJNOI,   "Memo: Adjusted Net Operating Income (NOI)", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (IS_ADJV,     "Memo: Special Items, Inventory Valuation & Fair Value Adj.", F_LABEL_I, None, B_DATA),
    ]
    for rr, lbl, fn, fl, bd in is_labels:
        set_cell(ws_is, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    # Historicals (Cols B..E = FY23A, FY24A, FY25A, LTM 3Q26) — exact to $1M from 20-F & Q3 2026 6-K
    hist_is_data = {
        IS_EXCISE:  [-18183, -18940, -18852, -18980],
        IS_PURCH:   [-143041, -127664, -116740, -130396],
        IS_OPEX:    [-30419, -29860, -30914, -33357],
        IS_EXPL:    [-573, -999, -419, -539],
        IS_DDI:     [-12762, -12025, -13312, -14237],
        IS_OTHEROP: [1281, 831, 448, -975],       # oinc + oexp: 3677-2396=1281; 2112-1281=831; 2375-1927=448; 1753-2728=-975
        IS_EQAFF:   [1845, 1575, 2553, 3274],
        IS_INTDEBT: [-2820, -3016, -3182, -3262],
        IS_INTCASH: [1801, 1786, 1115, 966],
        IS_OTHFIN:  [554, 568, 556, 679],         # 1285-731=554; 1403-835=568; 1437-881=556; LTM=679
        IS_TAX:     [-13301, -10775, -9092, -13852],
        IS_NCI:     [-126, -273, -230, -281],
        IS_HYBCPN:  [-294, -314, -320, -363],     # FY23-25 20-F Note 9; LTM = 320 + 281 - 238 = 363
        IS_SHARES:  [2433.8, 2314.6, 2214.4, 2202.0],
        IS_SBC:     [291, 556, 585, 600],         # 20-F Note 10 / XBRL ShareBasedPayment
        IS_ADJV:    [-2066, -2583, -2556, -1908], # 20-F Note 3 & Q3 2026 6-K Table 111/113
    }
    # Actual IFRS Diluted EPS for historical periods (exact 20-F / LTM)
    hist_eps_exact = [8.67, 6.69, 5.78, 10.02]

    for col in COLS:
        cl = get_column_letter(col)
        is_hist = col <= 5
        j = col - 2  # 0..3 for hist, 4..8 for forecast (fc_idx = col - 6)
        fc_idx = col - 6
        sc_col = get_column_letter(2 + fc_idx) if not is_hist else ""

        # Row 5: Revenue linked from Revenue Model!Row 20
        set_cell(ws_is, IS_REV, col, f"='Revenue Model'!{cl}20", font=F_LINK_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)

        if is_hist:
            for rr, arr in hist_is_data.items():
                fmt = FMT_SHARES if rr == IS_SHARES else FMT_USD
                set_cell(ws_is, rr, col, arr[j], font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=fmt,
                         comment="FY2025 Form 20-F & Q3 2026 Form 6-K (IFRS)" if j == 0 else None)
            set_cell(ws_is, IS_EPS, col, hist_eps_exact[j], font=F_INPUT_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD_DEC,
                     comment="Reported IFRS Diluted EPS (USD) per Form 20-F / Q3 2026 Form 6-K" if j == 0 else None)
        else:
            # Forecast formulas (FY26E..FY30E)
            # Excise taxes: ~8.5% of M&S + R&C external sales (~$19B/yr)
            set_cell(ws_is, IS_EXCISE, col, f"=-ROUND('Revenue Model'!{cl}18*0.215,0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Purchases: % of Net Sales from Scenarios
            set_cell(ws_is, IS_PURCH, col, f"=-ROUND({cl}{IS_NETREV}*Scenarios!{sc_col}{SC_PURCH},0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Other OpEx: % of Net Sales from Scenarios (SBC fully expensed inside)
            set_cell(ws_is, IS_OPEX, col, f"=-ROUND({cl}{IS_NETREV}*Scenarios!{sc_col}{SC_OPEX},0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Exploration costs: ~$550M/yr
            set_cell(ws_is, IS_EXPL, col, -550, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Normalized upstream exploration expense [ASSUMPTION]" if fc_idx == 0 else None)
            # DD&I: % of Net Sales from Scenarios
            set_cell(ws_is, IS_DDI, col, f"=-ROUND({cl}{IS_NETREV}*Scenarios!{sc_col}{SC_DDI},0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Other Operating Income/(Expense) net: $0 normalized in forecast
            set_cell(ws_is, IS_OTHEROP, col, 0, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Normalized non-recurring other operating items = $0 in forecast [ASSUMPTION]" if fc_idx == 0 else None)
            # Equity Affiliates income from Scenarios
            set_cell(ws_is, IS_EQAFF, col, f"=Scenarios!{sc_col}{SC_EQAFF}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            # Interest Expense: Beginning-of-period total gross debt (from BS prev col) * 5.25% effective rate (non-circular!)
            # For FY26E (col F), beginning debt is FY25A (col D on BS = $61,421M)! For FY27E+ prev col on BS!
            bs_beg_col = "D" if fc_idx == 0 else get_column_letter(col - 1)
            set_cell(ws_is, IS_INTDEBT, col, f"=-ROUND(('Balance Sheet'!{bs_beg_col}24+'Balance Sheet'!{bs_beg_col}28)*0.0525,0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Interest Income: Beginning-of-period cash & ST fin assets * 3.8% yield (non-circular!)
            set_cell(ws_is, IS_INTCASH, col, f"=ROUND(('Balance Sheet'!{bs_beg_col}6+'Balance Sheet'!{bs_beg_col}7)*0.038,0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Other financial income net: $500M
            set_cell(ws_is, IS_OTHFIN, col, 500, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Normalized other financial income (dividends from non-consolidated investments & FX) [ASSUMPTION]" if fc_idx == 0 else None)
            # Income Taxes: Effective Tax Rate from Scenarios * MAX(0, EBT)
            set_cell(ws_is, IS_TAX, col, f"=-ROUND(MAX(0,{cl}{IS_EBT})*Scenarios!{sc_col}{SC_TAX},0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # NCI: ~1.5% of Consolidated Net Income
            set_cell(ws_is, IS_NCI, col, f"=-ROUND(MAX(0,{cl}{IS_NICONS})*0.015,0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Hybrid coupons: rises modestly from $360M to $420M as low-coupon 2027/2028 EUR hybrids reset
            hyb_c = [-360, -380, -400, -410, -420][fc_idx]
            set_cell(ws_is, IS_HYBCPN, col, hyb_c, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Perpetual subordinated hybrid note coupons (deducted from equity; rises gently on 2027-28 call resets) [ASSUMPTION]" if fc_idx == 0 else None)
            # Diluted shares: shrinks via live buybacks (Buybacks / Assumed avg repurchase price ~$90-$105) + 8M/yr employee grants
            if fc_idx == 0:
                set_cell(ws_is, IS_SHARES, col, 2213.5, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_SHARES,
                         comment="FY26E avg diluted shares post-EPH 95.4M issuance & FY26 buybacks [ASSUMPTION]")
            else:
                prev_cl = get_column_letter(col - 1)
                rep_px = [90, 95, 100, 105, 110][fc_idx]
                set_cell(ws_is, IS_SHARES, col, f"={prev_cl}{IS_SHARES}-(Scenarios!{sc_col}{SC_BUYB}/{rep_px})+8", font=F_FORMULA, border=B_DATA, fmt=FMT_SHARES)
            # Diluted EPS formula
            set_cell(ws_is, IS_EPS, col, f"={cl}{IS_NICOM}/{cl}{IS_SHARES}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD_DEC)
            # SBC memo (expensed in Other OpEx)
            set_cell(ws_is, IS_SBC, col, 600 + 20 * fc_idx, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Stock-based compensation (already expensed inside Other Operating Expenses) [ASSUMPTION]" if fc_idx == 0 else None)
            # Special/Inventory Adjustments = 0 normalized in forecast
            set_cell(ws_is, IS_ADJV, col, 0, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)

        # Common subtotal & margin formulas (ALL columns B..J!)
        set_cell(ws_is, IS_NETREV, col, f"={cl}{IS_REV}+{cl}{IS_EXCISE}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_GP, col, f"={cl}{IS_NETREV}+{cl}{IS_PURCH}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_COREEBIT, col, f"={cl}{IS_GP}+{cl}{IS_OPEX}+{cl}{IS_EXPL}+{cl}{IS_DDI}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_EBIT, col, f"={cl}{IS_COREEBIT}+{cl}{IS_OTHEROP}+{cl}{IS_EQAFF}", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_EBITM, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_is, IS_EBITDA, col, f"={cl}{IS_EBIT}-{cl}{IS_DDI}", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_EBITDAM, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_is, IS_COSTND, col, f"={cl}{IS_INTDEBT}+{cl}{IS_INTCASH}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}+{cl}{IS_COSTND}+{cl}{IS_OTHFIN}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_TAXR, col, f"=IF({cl}{IS_EBT}>0,-{cl}{IS_TAX}/{cl}{IS_EBT},0)", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_is, IS_NICONS, col, f"={cl}{IS_EBT}+{cl}{IS_TAX}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_NITTE, col, f"={cl}{IS_NICONS}+{cl}{IS_NCI}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_NETM, col, f"={cl}{IS_NITTE}/{cl}{IS_REV}", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_is, IS_NICOM, col, f"={cl}{IS_NITTE}+{cl}{IS_HYBCPN}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_is, IS_ADJNOI, col, f"='Revenue Model'!{cl}44", font=F_LINK_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row numbers before Cash Flow so WC & Debt tie seamlessly)
    # =========================================================================
    style_banner(
        ws_bs, 1, 10,
        "TOTALENERGIES SE (NYSE: TTE) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Perpetual Subordinated Hybrid Notes Explicitly Segregated Inside Equity"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet (IFRS, USD Millions)"] + PERIODS_BS)

    # Row map on Balance Sheet:
    # 5: Section ASSETS - Current Assets
    # 6: Cash and Cash Equivalents
    # 7: Current Financial Assets
    # 8: Accounts Receivable, Net
    # 9: Inventories, Net
    # 10: Other Current Assets & Assets Held for Sale
    # 11: Total Current Assets
    # 12: Property, Plant & Equipment, Net
    # 13: Intangible Assets, Net (incl. Goodwill)
    # 14: Equity Affiliates: Investments and Loans
    # 15: Other Non-Current Assets & Deferred Taxes
    # 16: Total Non-Current Assets
    # 17: TOTAL ASSETS
    # 19: Section LIABILITIES & SHAREHOLDERS' EQUITY
    # 20: Accounts Payable
    # 21: Other Creditors & Accrued Liabilities
    # 22: Current Borrowings (incl. Current Leases & Reclassified Oct-26 Hybrids)
    # 23: Other Current Financial & HFS Liabilities
    # 24: Total Current Liabilities (Wait: let's keep Current Debt cleanly separated for Net Debt!)
    # Let's make row numbers ultra-clean:
    BS_CASH    = 6
    BS_CFA     = 7
    BS_AR      = 8
    BS_INV     = 9
    BS_OCA     = 10
    BS_TOTCA   = 11
    BS_PPE     = 12
    BS_INTANG  = 13
    BS_EQAFF   = 14
    BS_ONCA    = 15
    BS_TOTNCA  = 16
    BS_TOTASS  = 17

    BS_AP      = 20
    BS_ACCR    = 21
    BS_STDEBT  = 22  # Current borrowings + Other current financial liabilities (9590+446=10036; 10024+664=10688; 12038+388=12426; 3Q26: 13901+180=14081)
    BS_HFSL    = 23  # Liabilities held for sale
    BS_TOTCL   = 24
    BS_LTDEBT  = 25  # Non-current financial debt (incl. non-current leases): 40478; 43533; 48995; 3Q26: 49090
    BS_DTL     = 26  # Deferred income taxes
    BS_PROV    = 27  # Provisions, employee benefits & other non-current liabilities
    BS_TOTNCL  = 28
    BS_TOTLIAB = 29

    BS_COMSH   = 31  # Common shares
    BS_RE      = 32  # Paid-in surplus & retained earnings (ex-Perpetual Hybrids)
    BS_HYBRID  = 33  # Perpetual Subordinated Hybrid Notes (IFRS IAS 32 Equity)
    BS_CTA     = 34  # Currency translation adjustment
    BS_TREAS   = 35  # Treasury shares
    BS_EQ_TTE  = 36  # Total Shareholders' Equity — TotalEnergies Share
    BS_NCI     = 37  # Non-Controlling Interests
    BS_TOTEQ   = 38  # Total Shareholders' Equity
    BS_TOTLE   = 39  # TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    BS_CHECK   = 40  # Balance Check (Assets - L&E = 0.00)

    # Credit & Net Debt Reconciliation Memo Block (Rows 42..50)
    BS_M_GDEBT = 43  # Total Gross Financial Debt (incl. IFRS 16 Leases) = STDEBT + LTDEBT
    BS_M_LEASE = 44  # Less: IFRS 16 Lease Liabilities & Debt Hedging Adj.
    BS_M_GEXL  = 45  # Gross Financial Debt (Ex-Leases, Table 91 Basis)
    BS_M_CASH  = 46  # Less: Cash & Current Financial Assets
    BS_M_NDINC = 47  # Net Debt (Incl. Leases)
    BS_M_NDEXL = 48  # Net Debt (Ex-Leases, Management Basis)
    BS_M_GEAR  = 49  # Gearing Ratio (Ex-Leases: Net Debt / (Net Debt + Equity))
    BS_M_NDEBT = 50  # Net Debt (Incl. Leases) / EBITDA (x)

    # Wait: on IS Interest Expense (Row 20), we referenced BS cols for Gross Debt!
    # Let's update IS Interest Expense formula to reference BS_STDEBT (row 22) + BS_LTDEBT (row 25)!
    for fc_idx, col in enumerate(FC_COLS):
        bs_beg_col = "D" if fc_idx == 0 else get_column_letter(col - 1)
        set_cell(ws_is, IS_INTDEBT, col, f"=-ROUND(('Balance Sheet'!{bs_beg_col}{BS_STDEBT}+'Balance Sheet'!{bs_beg_col}{BS_LTDEBT})*0.0525,0)",
                 font=F_FORMULA, border=B_DATA, fmt=FMT_USD)

    style_section(ws_bs, 5, 10, "ASSETS")
    bs_asset_rows = [
        (BS_CASH,   "Cash and Cash Equivalents", F_LABEL, None, B_DATA),
        (BS_CFA,    "Current Financial Assets (Short-Term Investments)", F_LABEL, None, B_DATA),
        (BS_AR,     "Accounts Receivable, Net", F_LABEL, None, B_DATA),
        (BS_INV,    "Inventories, Net", F_LABEL, None, B_DATA),
        (BS_OCA,    "Other Current Assets & Assets Held for Sale", F_LABEL, None, B_DATA),
        (BS_TOTCA,  "Total Current Assets", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_PPE,    "Property, Plant & Equipment, Net", F_LABEL, None, B_DATA),
        (BS_INTANG, "Intangible Assets, Net (incl. Goodwill)", F_LABEL, None, B_DATA),
        (BS_EQAFF,  "Equity Affiliates: Investments and Loans", F_LABEL, None, B_DATA),
        (BS_ONCA,   "Other Non-Current Assets, Investments & Deferred Taxes", F_LABEL, None, B_DATA),
        (BS_TOTNCA, "Total Non-Current Assets", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_TOTASS, "TOTAL ASSETS", F_LABEL_B, FILL_KEY, B_TOTAL),
    ]
    for rr, lbl, fn, fl, bd in bs_asset_rows:
        set_cell(ws_bs, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    style_section(ws_bs, 19, 10, "LIABILITIES & SHAREHOLDERS' EQUITY")
    bs_liab_rows = [
        (BS_AP,      "Accounts Payable", F_LABEL, None, B_DATA),
        (BS_ACCR,    "Other Creditors & Accrued Liabilities", F_LABEL, None, B_DATA),
        (BS_STDEBT,  "Current Borrowings & Current Financial Liabilities", F_LABEL, None, B_DATA),
        (BS_HFSL,    "Liabilities Directly Associated with Assets Held for Sale", F_LABEL, None, B_DATA),
        (BS_TOTCL,   "Total Current Liabilities", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_LTDEBT,  "Non-Current Financial Debt (incl. Non-Current Leases)", F_LABEL, None, B_DATA),
        (BS_DTL,     "Deferred Income Tax Liabilities", F_LABEL, None, B_DATA),
        (BS_PROV,    "Provisions, Employee Benefits & Other Non-Current Liab.", F_LABEL, None, B_DATA),
        (BS_TOTNCL,  "Total Non-Current Liabilities", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_TOTLIAB, "Total Liabilities", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_COMSH,   "Common Shares", F_LABEL, None, B_DATA),
        (BS_RE,      "Paid-In Surplus & Retained Earnings (Excl. Perpetual Hybrids)", F_LABEL, None, B_DATA),
        (BS_HYBRID,  "Perpetual Subordinated Hybrid Notes (IFRS IAS 32 Equity)", F_LABEL_B, FILL_INPUT, B_DATA),
        (BS_CTA,     "Currency Translation Adjustment (CTA)", F_LABEL, None, B_DATA),
        (BS_TREAS,   "Treasury Shares", F_LABEL, None, B_DATA),
        (BS_EQ_TTE,  "Total Shareholders' Equity — TotalEnergies Share", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_NCI,     "Non-Controlling Interests (NCI)", F_LABEL, None, B_DATA),
        (BS_TOTEQ,   "Total Shareholders' Equity", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (BS_TOTLE,   "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", F_LABEL_B, FILL_KEY, B_TOTAL),
        (BS_CHECK,   "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0)", F_LABEL_B, FILL_KEY, B_TOTAL),
    ]
    for rr, lbl, fn, fl, bd in bs_liab_rows:
        set_cell(ws_bs, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    style_section(ws_bs, 42, 10, "MEMO: GROSS DEBT, IFRS 16 LEASES, NET DEBT & GEARING RECONCILIATION")
    for rr, lbl, fn, fl in [
        (BS_M_GDEBT, "Total Gross Financial Debt (IFRS Carrying, incl. Leases)", F_LABEL_B, None),
        (BS_M_LEASE, "Less: IFRS 16 Lease Liabilities & Debt Hedging Adj.", F_LABEL, None),
        (BS_M_GEXL,  "Gross Financial Debt (Ex-Leases, Mgmt Basis)", F_LABEL_B, None),
        (BS_M_CASH,  "Less: Cash & Current Financial Assets", F_LABEL, None),
        (BS_M_NDINC, "Net Financial Debt (Incl. Leases)", F_LABEL_B, FILL_SUBHDR),
        (BS_M_NDEXL, "Net Debt (Ex-Leases, Mgmt Table 91 Basis)", F_LABEL_B, FILL_KEY),
        (BS_M_GEAR,  "Gearing Ratio — Ex-Leases (Net Debt / (Net Debt + Equity))", F_LABEL_B, None),
        (BS_M_NDEBT, "Net Debt (Incl. Leases) / IFRS EBITDA (x)", F_LABEL_B, None),
    ]:
        set_cell(ws_bs, rr, 1, lbl, font=fn, fill=fl, border=B_DATA, align=AL_L)

    # Exact Historical BS numbers (FY23A, FY24A, FY25A, 3Q26A) from 20-F & Q3 2026 6-K Table 101
    # Note on Perpetual Subordinated Hybrid Notes inside Paid-In Surplus & RE:
    # FY25A = $10,994M (20-F Note 9); FY24A = $10,994 + 1,139 (FY25 net repayment) = $12,133M;
    # FY23A = $12,133 + 457 (FY24 net repayment) = $12,590M; 3Q26A = $10,994 + 91 (9M26 eq change) = $11,085M!
    # Paid-in surplus & RE (ex-Hybrids) = Reported Paid-in surplus & RE - Hybrids -> sums identically to TotalEnergies Share!
    hist_bs = {
        BS_CASH:   [27263, 25844, 26202, 34208],
        BS_CFA:    [6585, 6914, 3332, 3595],
        BS_AR:     [23442, 19281, 18559, 24712],
        BS_INV:    [19317, 18868, 16663, 26887],
        BS_OCA:    [22922, 25664, 24713, 44930],   # Other current + HFS: 20821+2101=22922; 23687+1977=25664; 20437+4276=24713; 40474+4456=44930
        BS_PPE:    [108916, 109095, 114694, 115021],
        BS_INTANG: [33083, 34238, 37345, 34488],
        BS_EQAFF:  [30457, 34405, 38090, 47632],
        BS_ONCA:   [11669, 11178, 11457, 10455],   # Other inv + NC fin + DTA + Other NC: 1543+2395+3418+4313=11669; 1665+2305+3202+4006=11178; 1914+3270+3358+2915=11457; 1977+3551+2111+2816=10455
        BS_AP:     [41335, 39932, 38065, 47176],
        BS_ACCR:   [36727, 35961, 36344, 57374],
        BS_STDEBT: [10036, 10688, 12426, 14081],   # Current borrowings + Other curr fin liab: 9590+446; 10024+664; 12038+388; 13901+180
        BS_HFSL:   [687, 1379, 5728, 2333],
        BS_LTDEBT: [40478, 43533, 48995, 49090],
        BS_DTL:    [11688, 12114, 12634, 14181],
        BS_PROV:   [23250, 21625, 19340, 20727],   # Employee benefits + Provisions: 1993+21257=23250; 1753+19872=21625; 2018+17322=19340; 2006+18721=20727
        BS_COMSH:  [7616, 7577, 7059, 7280],
        BS_HYBRID: [12590, 12133, 10994, 11085],
        BS_RE:     [126857-12590, 135496-12133, 125860-10994, 146280-11085],
        BS_CTA:    [-13701, -15259, -14033, -14182],
        BS_TREAS:  [-4019, -9956, -4003, -6680],
        BS_NCI:    [2700, 2397, 2640, 4268],
        BS_M_LEASE:[9477, 9917, 9927, 10065],      # Total leases + debt hedging adj to tie ex-lease gross debt
    }

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Build simultaneously with BS forecast links!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 10,
        "TOTALENERGIES SE (NYSE: TTE) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Includes Organic FCF & >40% CFFO Shareholder Return Policy"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement (IFRS, USD Millions)"] + PERIODS_FLOW)

    CF_NI      = 6
    CF_DDI     = 7
    CF_SBC     = 8
    CF_DEFOTH  = 9
    CF_WC      = 10
    CF_CFO     = 11
    CF_CFFO    = 12  # Memo: CFFO ex-WC
    CF_CAPEX   = 15
    CF_ACQDIV  = 16
    CF_CFI     = 17
    CF_FCF     = 18  # Memo: Organic FCF = CFO + CapEx (CapEx is negative)
    CF_FCFM    = 19
    CF_BUYB    = 22
    CF_DIVPAR  = 23
    CF_DIVNCI  = 24
    CF_HYBNET  = 25  # Net issuance / (repayment) & coupons on perpetual hybrid notes
    CF_DEBTNET = 26  # Net debt issuance / (repayment) + other financing
    CF_CFF     = 27
    CF_FX      = 29
    CF_NETCHG  = 30
    CF_BEGCASH = 31
    CF_ENDCASH = 32
    CF_TIEOUT  = 33  # Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)
    CF_PAYOUT  = 35  # Memo: Shareholder Payout % of CFFO ((Dividends + Buybacks) / CFFO)

    style_section(ws_cf, 5, 10, "OPERATING ACTIVITIES")
    for rr, lbl, fn, fl, bd in [
        (CF_NI,     "Consolidated Net Income", F_LABEL, None, B_DATA),
        (CF_DDI,    "Depreciation, Depletion, Amortization & Impairment", F_LABEL, None, B_DATA),
        (CF_SBC,    "Stock-Based Compensation (Non-Cash Add-Back)", F_LABEL, None, B_DATA),
        (CF_DEFOTH, "Deferred Taxes, Disposals, Affiliates & Other Non-Cash", F_LABEL, None, B_DATA),
        (CF_WC,     "(Increase) / Decrease in Working Capital", F_LABEL, None, B_DATA),
        (CF_CFO,    "Cash Flow from Operating Activities (CFO)", F_LABEL_B, FILL_KEY, B_SUBTOTAL),
        (CF_CFFO,   "Memo: Cash Flow from Operations Excl. Working Capital (CFFO)", F_LABEL_I, FILL_SUBHDR, B_DATA),
    ]:
        set_cell(ws_cf, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    style_section(ws_cf, 14, 10, "INVESTING ACTIVITIES")
    for rr, lbl, fn, fl, bd in [
        (CF_CAPEX,  "Capital Expenditures (PP&E & Intangible Additions)", F_LABEL, None, B_DATA),
        (CF_ACQDIV, "Acquisitions, Equity Affiliates & Divestments, Net", F_LABEL, None, B_DATA),
        (CF_CFI,    "Cash Flow Used in Investing Activities (CFI)", F_LABEL_B, FILL_KEY, B_SUBTOTAL),
        (CF_FCF,    "Memo: Organic Free Cash Flow (CFO - Organic CapEx)", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (CF_FCFM,   "  Organic FCF Margin (% of Gross Sales)", F_LABEL_I, None, B_DATA),
    ]:
        set_cell(ws_cf, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    style_section(ws_cf, 21, 10, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    for rr, lbl, fn, fl, bd in [
        (CF_BUYB,    "Share Repurchases (Treasury Shares)", F_LABEL, None, B_DATA),
        (CF_DIVPAR,  "Dividends Paid — Parent Shareholders", F_LABEL, None, B_DATA),
        (CF_DIVNCI,  "Dividends Paid — Non-Controlling Interests", F_LABEL, None, B_DATA),
        (CF_HYBNET,  "Perpetual Subordinated Hybrid Notes (Net Issuance & Coupons)", F_LABEL, None, B_DATA),
        (CF_DEBTNET, "Net Debt Issuance / (Repayment) & Other Financing", F_LABEL, None, B_DATA),
        (CF_CFF,     "Cash Flow from / (Used in) Financing Activities (CFF)", F_LABEL_B, FILL_KEY, B_SUBTOTAL),
        (CF_FX,      "Effect of Exchange Rates on Cash", F_LABEL, None, B_DATA),
        (CF_NETCHG,  "Net Increase / (Decrease) in Cash & Equivalents", F_LABEL_B, None, B_SUBTOTAL),
        (CF_BEGCASH, "Cash & Cash Equivalents — Beginning of Period", F_LABEL, None, B_DATA),
        (CF_ENDCASH, "Cash & Cash Equivalents — End of Period", F_LABEL_B, FILL_KEY, B_TOTAL),
        (CF_TIEOUT,  "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0)", F_LABEL_B, FILL_KEY, B_TOTAL),
        (CF_PAYOUT,  "Memo: Total Shareholder Distribution / CFFO (Target >40%)", F_LABEL_B, FILL_SUBHDR, B_DATA),
    ]:
        set_cell(ws_cf, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    # Exact Historical CF data (FY23A, FY24A, FY25A, LTM 3Q26) from 20-F & Q3 2026 6-K Table 103
    # CFO check: 21510+13818+291-1031+6091=40679; 16031+13107+556-1204+2364=30854; 13357+13847+585-1730+1284=27343; LTM: 22698+15584+600+1715-517=40080
    hist_cf = {
        CF_DDI:     [13818, 13107, 13847, 15584],
        CF_SBC:     [291, 556, 585, 600],
        CF_DEFOTH:  [-1031, -1204, -1730, 1715],   # Non-curr liab/def tax + disposals + undist affil + other - SBC so CFO sums identically!
        CF_WC:      [6091, 2364, 1284, -517],      # LTM WC = 1284 + (-4384) - (-2583) = -517
        CF_CAPEX:   [-16478, -14909, -16953, -17455],  # FY23A PP&E additions $16,478M per 20-F Note 7 / XBRL; FY23 intang ($1,244M) in Acq/Intang/Div line
        CF_ACQDIV:  [24, -2423, -1178, 1471],          # CFI - CapEx: FY23A -16,454+16,478=+24 (incl. -$1,244M intang +$1,268M net div); FY24-LTM exact!
        CF_BUYB:    [-9167, -7995, -7714, -5297],  # LTM: -7714 - 3791 + 6208 = -5297
        CF_DIVPAR:  [-7517, -7717, -8121, -8532],  # LTM: -8121 - 6372 + 5961 = -8532
        CF_DIVNCI:  [-311, -322, -482, -392],      # LTM: -482 - 311 + 401 = -392
        CF_HYBNET:  [-1395, -771, -1442, 1413],    # FY23: -1081-314; FY24: -457-314; FY25: -1139-303; LTM: -1442 + (1751-216) - (-1139-181) = +1413
        CF_DEBTNET: [-11340, 2380, 7825, 105],     # Residual financing so CFF matches exact reported (-29730, -14425, -9934, LTM -12703)
        CF_FX:      [-258, -516, 1080, -600],
        CF_BEGCASH: [33026, 27263, 25844, 23415],  # LTM beginning cash = 09/30/2025 ($23,415M) -> ends at 09/30/2026 ($34,208M)!
    }

    # Populate Balance Sheet AND Cash Flow Statement together across all columns!
    for col in COLS:
        cl = get_column_letter(col)
        is_hist = col <= 5
        j = col - 2
        fc_idx = col - 6
        sc_col = get_column_letter(2 + fc_idx) if not is_hist else ""
        # On BS/CF, FY26E (col F, col=6) rolls forward from FY25A (col D, col=4) so full-year 2026 cash flow reconciles to full-year 2026 BS!
        # Wait: let's verify! Col E is LTM 3Q26A (flow) / 3Q26A (BS), while Col F is FY2026E (full 12M 2026)!
        # So for FY2026E (col=6), Beginning Cash & Beginning BS balances MUST come from FY2025A (col=4 = 'D')!
        # Then FY2027E (col=7) rolls forward from FY2026E (col=6 = 'F'), etc.!
        prev_cl = "D" if col == 6 else get_column_letter(col - 1)

        # --- BALANCE SHEET ---
        if is_hist:
            for rr, arr in hist_bs.items():
                set_cell(ws_bs, rr, col, arr[j], font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                         comment="FY2025 Form 20-F & Q3 2026 Form 6-K Table 101" if j == 0 else None)
        else:
            # Forecast Balance Sheet (exact double-entry tie to IS & CF!)
            set_cell(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_ENDCASH}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_CFA, col, f"={prev_cl}{BS_CFA}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Working capital balances driven by DSO (36 days), DIO (54 days), DPO (118 days)
            set_cell(ws_bs, BS_AR, col, f"=ROUND('Income Statement'!{cl}{IS_REV}*(36/365),0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_INV, col, f"=ROUND(-'Income Statement'!{cl}{IS_PURCH}*(54/365),0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_OCA, col, f"={prev_cl}{BS_OCA}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Net PP&E rolls forward cleanly: Prior PP&E + CapEx - DD&I (note: CapEx on CF is negative, DD&I on IS is negative!)
            set_cell(ws_bs, BS_PPE, col, f"={prev_cl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}+'Income Statement'!{cl}{IS_DDI}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_INTANG, col, f"={prev_cl}{BS_INTANG}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Equity affiliates rolls forward by Net Acquisitions/Affiliates investment (-CF_ACQDIV)
            # Wait: in FY26E, EPH/TTEP added ~$5,650M via share issuance ($5,147.5M EUR = ~$5,650M USD equity issue in April 2026!)
            # Let's include EPH share issuance cleanly in FY26E Common/RE AND Equity Affiliates so FY26E reflects TTEP accurately and balances to 0.00!
            eph_eq_add = 5650 if fc_idx == 0 else 0
            set_cell(ws_bs, BS_EQAFF, col, f"={prev_cl}{BS_EQAFF}-'Cash Flow Statement'!{cl}{CF_ACQDIV}+{eph_eq_add}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_ONCA, col, f"={prev_cl}{BS_ONCA}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)

            set_cell(ws_bs, BS_AP, col, f"=ROUND(-'Income Statement'!{cl}{IS_PURCH}*(118/365),0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_ACCR, col, f"={prev_cl}{BS_ACCR}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_STDEBT, col, f"={prev_cl}{BS_STDEBT}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_HFSL, col, f"={prev_cl}{BS_HFSL}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Long-Term Debt rolls forward by Net Debt Issuance/Repayment on CF
            set_cell(ws_bs, BS_LTDEBT, col, f"={prev_cl}{BS_LTDEBT}+'Cash Flow Statement'!{cl}{CF_DEBTNET}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Deferred Tax Liabilities rolls forward by Deferred Taxes / Non-Cash CF line
            set_cell(ws_bs, BS_DTL, col, f"={prev_cl}{BS_DTL}+'Cash Flow Statement'!{cl}{CF_DEFOTH}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_PROV, col, f"={prev_cl}{BS_PROV}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)

            # Equity Roll-Forward (Exact double-entry!)
            set_cell(ws_bs, BS_COMSH, col, f"={prev_cl}{BS_COMSH}+{221 if fc_idx==0 else 0}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Hybrids: $11,085M in FY26E (+91M net change vs FY25 $10,994M), held steady at $11,085M in FY27E-30E (rolled at call dates)
            set_cell(ws_bs, BS_HYBRID, col, f"={prev_cl}{BS_HYBRID}+'Cash Flow Statement'!{cl}{CF_HYBNET}-'Income Statement'!{cl}{IS_HYBCPN}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Retained Earnings + Paid-In Surplus (ex-Hybrids):
            # Prior RE + NI (TTE share) + Parent Divs (neg) + Hybrid Coupons (neg) + SBC (pos) + EPH share premium (5650-221=5429 in FY26E)
            eph_prem = 5429 if fc_idx == 0 else 0
            set_cell(ws_bs, BS_RE, col, f"={prev_cl}{BS_RE}+'Income Statement'!{cl}{IS_NITTE}+'Cash Flow Statement'!{cl}{CF_DIVPAR}+'Income Statement'!{cl}{IS_HYBCPN}+'Income Statement'!{cl}{IS_SBC}+{eph_prem}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_bs, BS_CTA, col, f"={prev_cl}{BS_CTA}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Treasury shares: Prior Treasury + Buybacks (neg cash flow reduces equity / makes treasury more negative!)
            set_cell(ws_bs, BS_TREAS, col, f"={prev_cl}{BS_TREAS}+'Cash Flow Statement'!{cl}{CF_BUYB}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # NCI: Prior NCI + NI_NCI (IS_NCI is negative, so -IS_NCI) + Div_NCI (neg)
            set_cell(ws_bs, BS_NCI, col, f"={prev_cl}{BS_NCI}-'Income Statement'!{cl}{IS_NCI}+'Cash Flow Statement'!{cl}{CF_DIVNCI}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Lease memo held steady at ~$10,000M
            set_cell(ws_bs, BS_M_LEASE, col, 10065, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)

        # Common BS Subtotal & Check formulas (all cols B..J)
        set_cell(ws_bs, BS_TOTCA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_OCA})", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTNCA, col, f"=SUM({cl}{BS_PPE}:{cl}{BS_ONCA})", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTASS, col, f"={cl}{BS_TOTCA}+{cl}{BS_TOTNCA}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTCL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_HFSL})", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTNCL, col, f"=SUM({cl}{BS_LTDEBT}:{cl}{BS_PROV})", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTLIAB, col, f"={cl}{BS_TOTCL}+{cl}{BS_TOTNCL}", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_EQ_TTE, col, f"=SUM({cl}{BS_COMSH}:{cl}{BS_TREAS})", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTEQ, col, f"={cl}{BS_EQ_TTE}+{cl}{BS_NCI}", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_TOTLE, col, f"={cl}{BS_TOTLIAB}+{cl}{BS_TOTEQ}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_CHECK, col, f"={cl}{BS_TOTASS}-{cl}{BS_TOTLE}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)

        # BS Credit & Net Debt Memo formulas
        set_cell(ws_bs, BS_M_GDEBT, col, f"={cl}{BS_STDEBT}+{cl}{BS_LTDEBT}", font=F_FORMULA_B, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_bs, BS_M_GEXL, col, f"={cl}{BS_M_GDEBT}-{cl}{BS_M_LEASE}", font=F_FORMULA_B, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_bs, BS_M_CASH, col, f"=-({cl}{BS_CASH}+{cl}{BS_CFA})", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_bs, BS_M_NDINC, col, f"={cl}{BS_M_GDEBT}+{cl}{BS_M_CASH}", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_M_NDEXL, col, f"={cl}{BS_M_GEXL}+{cl}{BS_M_CASH}", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_bs, BS_M_GEAR, col, f"={cl}{BS_M_NDEXL}/({cl}{BS_M_NDEXL}+{cl}{BS_TOTEQ})", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_bs, BS_M_NDEBT, col, f"={cl}{BS_M_NDINC}/'Income Statement'!{cl}{IS_EBITDA}", font=F_FORMULA_B, border=B_DATA, fmt=FMT_MULT)

        # --- CASH FLOW STATEMENT ---
        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NICONS}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
        if is_hist:
            for rr, arr in hist_cf.items():
                set_cell(ws_cf, rr, col, arr[j], font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                         comment="FY2025 Form 20-F & Q3 2026 Form 6-K Table 103" if j == 0 else None)
        else:
            # Forecast CF lines (100% double-entry linked to IS, BS, Scenarios!)
            set_cell(ws_cf, CF_DDI, col, f"=-'Income Statement'!{cl}{IS_DDI}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_cf, CF_DEFOTH, col, 400, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Normalized deferred tax liability build (ties to BS DTL roll-forward) [ASSUMPTION]" if fc_idx == 0 else None)
            # Working Capital Change: -(AR_t - AR_{t-1}) - (Inv_t - Inv_{t-1}) + (AP_t - AP_{t-1})
            set_cell(ws_cf, CF_WC, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev_cl}{BS_AR})-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{prev_cl}{BS_INV})+('Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev_cl}{BS_AP})",
                     font=F_LINK, border=B_DATA, fmt=FMT_USD)
            # CapEx from Scenarios (negative)
            set_cell(ws_cf, CF_CAPEX, col, f"=-Scenarios!{sc_col}{SC_CAPEX}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            # Net acquisitions / equity affiliate investments / farm-down divestments (~$0M net post-2026 farm-downs; +$2,000M net divestments in FY26E per 9M26 actual!)
            acq_v = [1800, -500, -500, -500, -500][fc_idx]
            set_cell(ws_cf, CF_ACQDIV, col, acq_v, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="FY26E reflects net divestments (+$2.9B in 9M26); FY27E-30E modest net equity affiliate additions [ASSUMPTION]" if fc_idx == 0 else None)
            # Buybacks from Scenarios (negative)
            set_cell(ws_cf, CF_BUYB, col, f"=-Scenarios!{sc_col}{SC_BUYB}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            # Progressive ordinary dividend: €3.60 (FY26E -> ~$3.95/sh) growing +4.5%/yr on shrinking diluted shares!
            dps_usd = [3.95, 4.12, 4.30, 4.48, 4.68][fc_idx]
            set_cell(ws_cf, CF_DIVPAR, col, f"=-ROUND('Income Statement'!{cl}{IS_SHARES}*{dps_usd},0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD,
                     comment="Progressive EUR ordinary dividend (€3.60 FY26E = $3.95/sh at 1.0972 EUR/USD, growing ~4.5%/yr) [ASSUMPTION]" if fc_idx == 0 else None)
            # NCI dividends: ~60% of NCI net income
            set_cell(ws_cf, CF_DIVNCI, col, f"=ROUND('Income Statement'!{cl}{IS_NCI}*0.60,0)", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
            # Hybrid net issuance + coupons: FY26E includes +$91M net equity change + coupon; FY27E+ rolls hybrids flat (only coupon paid)
            hyb_iss = 91 if fc_idx == 0 else 0
            set_cell(ws_cf, CF_HYBNET, col, f"='Income Statement'!{cl}{IS_HYBCPN}+{hyb_iss}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
            # Net Debt Issuance / (Repayment): Modest gradual deleveraging (-$2,000M/yr in FY26E-27E, -$1,000M/yr FY28E-30E)
            debt_pay = [-2000, -2000, -1000, -1000, -1000][fc_idx]
            set_cell(ws_cf, CF_DEBTNET, col, debt_pay, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD,
                     comment="Modest disciplined gross debt reduction preserving Aa3/A+ credit profile [ASSUMPTION]" if fc_idx == 0 else None)
            set_cell(ws_cf, CF_FX, col, 0, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
            set_cell(ws_cf, CF_BEGCASH, col, f"='Balance Sheet'!{prev_cl}{BS_CASH}", font=F_LINK, border=B_DATA, fmt=FMT_USD)

        # Common CF subtotal & check formulas (all cols B..J)
        set_cell(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_WC})", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_CFFO, col, f"={cl}{CF_CFO}-{cl}{CF_WC}", font=F_FORMULA, fill=FILL_SUBHDR, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_cf, CF_CFI, col, f"={cl}{CF_CAPEX}+{cl}{CF_ACQDIV}", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_FCFM, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_BUYB}:{cl}{CF_DEBTNET})", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_NETCHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_ENDCASH, col, f"={cl}{CF_BEGCASH}+{cl}{CF_NETCHG}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_TIEOUT, col, f"={cl}{CF_ENDCASH}-'Balance Sheet'!{cl}{BS_CASH}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        set_cell(ws_cf, CF_PAYOUT, col, f"=IF({cl}{CF_CFFO}>0,-({cl}{CF_BUYB}+{cl}{CF_DIVPAR})/{cl}{CF_CFFO},0)", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_DATA, fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization USD WACC)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "TOTALENERGIES SE (NYSE: TTE) — 3-TRANCHE GROSS-CAPITALIZATION USD WACC",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Explicitly Models Common Equity + Gross Financial Debt + Perpetual Subordinated Hybrid Notes"
    )
    style_col_headers(ws_wacc, 4, ["Component / Input", "Value", "Units", "Source / Methodology", "Notes"])

    # Section 1: Cost of Equity (CAPM) (Rows 5..10)
    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (USD CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (US 10-Year Treasury, ^TNX)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 6, 2, 0.04936, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2,
             comment="US 10Y Treasury Yield (^TNX) close on 2026-11-27 = 4.936% (Yahoo Finance)")
    set_cell(ws_wacc, 6, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 6, 4, "Yahoo Finance ^TNX (Close 2026-11-27)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 6, 5, "USD reporting & DCF currency", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")

    set_cell(ws_wacc, 7, 1, "Raw Through-Cycle Equity Beta (Integrated Major)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 7, 2, 0.775, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt="0.000",
             comment="Through-cycle Integrated Oil & Gas Major raw equity beta (0.775 -> Blume 0.850). Note: 5Y raw 0.165 / 10Y raw 0.522 are depressed by 2022 & 2026 oil-inflation shocks [ASSUMPTION]")
    set_cell(ws_wacc, 7, 3, "x", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 7, 4, "Through-Cycle Integrated Major Benchmark [ASSUMPTION]", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 7, 5, "5Y raw 0.165 / 10Y raw 0.522 distorted by oil shocks", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Beta (2/3 * Raw + 1/3 * 1.00)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 8, 2, "=(2/3)*B7+(1/3)*1", font=F_FORMULA_B, border=B_DATA, fmt="0.000")
    set_cell(ws_wacc, 8, 3, "x", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 8, 4, "Standard institutional Blume mean-reversion adjustment", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 8, 5, "Conservative cyclical beta vs. 10Y Blume 0.682", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (ERP)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 9, 2, 0.0500, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2,
             comment="Institutional developed-market USD Equity Risk Premium = 5.00% [ASSUMPTION]")
    set_cell(ws_wacc, 9, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 9, 4, "Damodaran / Institutional USD ERP Standard [ASSUMPTION]", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 9, 5, "Prompt-specified 5.0% ERP benchmark", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 10, 2, "=B6+B8*B9", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_PCT2)
    set_cell(ws_wacc, 10, 3, "%", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_wacc, 10, 4, "Live CAPM Formula", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 10, 5, "", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)

    # Section 2: Cost of Senior Debt & Perpetual Subordinated Hybrid Notes (Rows 12..19)
    style_section(ws_wacc, 12, 5, "2. COST OF SENIOR DEBT (Aa3 / A+) & PERPETUAL SUBORDINATED HYBRID NOTES")
    set_cell(ws_wacc, 13, 1, "Senior Unsecured Credit Spread (Moody's Aa3 / S&P A+)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 13, 2, 0.00764, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2,
             comment="Aa3/A+ 10Y USD corporate spread (~76 bps over UST) -> 5.70% pre-tax Kd (FY25 actual interest cost 5.58%) [ASSUMPTION]")
    set_cell(ws_wacc, 13, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 13, 4, "Moody's Aa3 / S&P A+ (Final Terms July 2025; 20-F Note 15)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 13, 5, "Strongest credit rating among European majors", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 14, 1, "Pre-Tax Cost of Senior Debt (Kd = Rf + Credit Spread)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 14, 2, "=B6+B13", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_wacc, 14, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 14, 4, "Market USD refinancing yield (5.70%)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 14, 5, "Cross-checked vs. FY25 interest / avg debt (5.58%)", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 15, 1, "Marginal Corporate Tax Shield Rate (France Statutory CIT)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 15, 2, 0.2583, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2,
             comment="French statutory corporate income tax rate = 25.83% (25.0% CIT + 3.3% social surtax) per FY2025 Form 20-F Note 11")
    set_cell(ws_wacc, 15, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 15, 4, "FY2025 Form 20-F Note 11 (Corporate Treasury Debt Shield)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 15, 5, "Group treasury debt issued at SE holding level", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 16, 1, "After-Tax Cost of Senior Debt (Kd * (1 - Tax))", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 16, 2, "=B14*(1-B15)", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_PCT2)
    set_cell(ws_wacc, 16, 3, "%", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_wacc, 16, 4, "Live Formula", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 16, 5, "", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)

    set_cell(ws_wacc, 17, 1, "Perpetual Hybrid Subordination Spread over Senior Debt", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 17, 2, 0.0080, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT2,
             comment="80 bps subordination spread for Aa3/A+ deeply subordinated perpetual hybrid notes (Feb 2026 €1.5B issue @ 3.79% EUR ≈ 5.5-6.5% USD equiv) [ASSUMPTION]")
    set_cell(ws_wacc, 17, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 17, 4, "Q3 2026 6-K Note 9 (Feb 2026 €1.5B @ 3.79% EUR) [ASSUMPTION]", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 17, 5, "Weighted-avg EUR coupon 2.925% on €9,750M nominal", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 18, 1, "Cost of Perpetual Subordinated Hybrid Notes (Kp, USD)", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 18, 2, "=B14+B17", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_PCT2)
    set_cell(ws_wacc, 18, 3, "%", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_wacc, 18, 4, "Conservatively unshielded preferred-equivalent USD cost (6.50%)", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 18, 5, "Note 9 notes French tax deduction; unshielded is conservative", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)

    # Section 3: 3-Tranche Gross Capitalization & WACC (Rows 20..30)
    style_section(ws_wacc, 20, 5, "3. 3-TRANCHE GROSS CAPITALIZATION STRUCTURE & WACC BUILD")
    set_cell(ws_wacc, 21, 1, "Market Capitalization — Common Equity (E)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 21, 2, "=DCF!C14", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_wacc, 21, 3, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 21, 4, "Linked to DCF!C14 ($85.83 × 2,213.52M TSM diluted shares)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 21, 5, "NYSE: TTE Close 2026-11-27", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 22, 1, "Total Gross Financial Debt — Incl. IFRS 16 Leases (D)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 22, 2, "=DCF!C15", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_wacc, 22, 3, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 22, 4, "Linked to DCF!C15 / Balance Sheet 3Q26A ($49,090 + $14,081)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 22, 5, "Gross-debt weighting (never Net Debt/EV)", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 23, 1, "Perpetual Subordinated Hybrid Notes (P)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 23, 2, "=DCF!C16", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_wacc, 23, 3, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 23, 4, "Linked to DCF!C16 / BS 3Q26A ($10,994M FY25 + $91M 9M26)", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 23, 5, "IAS 32 Equity tranche; NCI ($4,268M) excluded per dcf-model", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 24, 2, "=SUM(B21:B23)", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
    set_cell(ws_wacc, 24, 3, "$M", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_wacc, 24, 4, "Sum of 3 parent capital tranches", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 24, 5, "", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)

    set_cell(ws_wacc, 25, 1, "Equity Weight (E / Total Cap)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 25, 2, "=B21/B24", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 25, 4, "Bounded 0%–100%", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 25, 5, "", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 26, 1, "Gross Debt Weight (D / Total Cap)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 26, 2, "=B22/B24", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 26, 4, "Bounded 0%–100%", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 26, 5, "", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 27, 1, "Perpetual Hybrid Notes Weight (P / Total Cap)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 27, 2, "=B23/B24", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 3, "%", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_wacc, 27, 4, "Bounded 0%–100%", font=F_NOTE, border=B_DATA, align=AL_L)
    set_cell(ws_wacc, 27, 5, "", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_wacc, 28, 1, "Capital Weight Sum Check (Must = 100.00%)", font=F_LABEL_B, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 28, 2, "=SUM(B25:B27)", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_PCT2)
    set_cell(ws_wacc, 28, 3, "%", font=F_LABEL_B, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_wacc, 28, 4, "Exact 100.00% check", font=F_NOTE, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 28, 5, "", font=F_NOTE, border=B_SUBTOTAL, align=AL_L)

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 30, 2, "=B25*B10+B26*B16+B27*B18", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PCT2)
    set_cell(ws_wacc, 30, 3, "%", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_C)
    set_cell(ws_wacc, 30, 4, "3-Tranche Gross-Cap USD WACC (Single Source for DCF)", font=F_NOTE, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 30, 5, "Named Range: DCF_WACC", font=F_NOTE, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    add_defined_name(wb, "DCF_WACC", "WACC", "$B$30")

    # =========================================================================
    # TAB 7: DCF (Live-linked to 3-Statement Tabs, Scenarios Case, & WACC; EOY Discounting; 2x 5x5 SUMPRODUCT Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "TOTALENERGIES SE (NYSE: TTE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | EOY Discounting | SBC Strictly Expensed | Hybrid Notes & NCI Deducted"
    )

    # Active Scenario Link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4)", font=F_LABEL_B, fill=FILL_KEY, border=B_BOX, align=AL_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LINK_B, fill=FILL_KEY, border=B_BOX, fmt=FMT_INT, align=AL_C)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_B, fill=FILL_KEY, border=B_BOX, align=AL_C)
    set_cell(ws_dcf, 4, 4, "Market Close Date:", font=F_LABEL_B, border=B_BOX, align=AL_R)
    set_cell(ws_dcf, 4, 5, "2026-11-27", font=F_INPUT_B, fill=FILL_INPUT, border=B_BOX, align=AL_C,
             comment="Market close valuation anchor date: Friday, November 27, 2026")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Snapshot, Diluted Shares & Balance Sheet Bridge Inputs (Rows 6..23)
    style_section(ws_dcf, 6, 8, "1. MARKET SNAPSHOT, TSM DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (AS OF 2026-11-27 / 3Q26)")
    style_col_headers(ws_dcf, 7, ["Item", "Input / Link", "Value ($M / $)", "Units", "Source / Reference", "", "", ""])

    # Rows 8..22 (keeping C14=Market Cap, C15=Gross Debt, C16=Hybrids, C21=WACC aligned to WACC links!)
    set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: TTE, 1:1 Ordinary Share)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 8, 3, 85.83, font=F_INPUT_B, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PRICE,
             comment="NYSE: TTE closing price on 2026-11-27 = $85.83 (Yahoo Finance); TTE.PA close €78.56 at EUR/USD 1.0972")
    set_cell(ws_dcf, 8, 4, "$/sh", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 8, 5, "Yahoo Finance NYSE: TTE Close 2026-11-27 (TTE.PA €78.56)", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    set_cell(ws_dcf, 9, 1, "Basic Shares Outstanding (Post-Oct 2026 Buybacks)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 9, 3, 2190.57, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_SHARES,
             comment="Basic shares outstanding net of treasury shares post-Oct 2026 buybacks (Yahoo Finance & Form 6-K Nov 2, 2026)")
    set_cell(ws_dcf, 9, 4, "M shs", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 9, 5, "Q3 2026 6-K (2,206.7M at 9/30) less Oct 2026 buybacks (yf: 2,190.57M)", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_dcf, 10, 1, "Unvested Performance Shares / Employee Grants ($0 Strike)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 10, 3, 22.95, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_SHARES,
             comment="FY2025 Form 20-F Note 9: 21.03M performance shares + 1.92M employee share grants ($0 strike -> 100% dilutive)")
    set_cell(ws_dcf, 10, 4, "M shs", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 10, 5, "FY2025 20-F Note 9 (100% dilutive RSUs/performance shares; 0 options)", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_dcf, 11, 1, "In-the-Money Options Dilution (TSM)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 11, 3, 0.0, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_SHARES,
             comment="TotalEnergies uses performance shares rather than stock options per FY2025 Form 20-F Note 9")
    set_cell(ws_dcf, 11, 4, "M shs", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 11, 5, "No stock options outstanding (FY2025 20-F Note 9)", font=F_NOTE, border=B_DATA, align=AL_L)

    set_cell(ws_dcf, 12, 1, "Fully Diluted Shares Outstanding (TSM)", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_dcf, 12, 3, "=SUM(C9:C11)", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_SHARES)
    set_cell(ws_dcf, 12, 4, "M shs", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_dcf, 12, 5, "Basic + 100% Unvested Performance Shares", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")

    set_cell(ws_dcf, 13, 1, "Spot EUR/USD FX Rate (2026-11-27) & NYSE Share Ratio", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 13, 2, 1.0, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt="0.0",
             comment="1:1 Direct Ordinary Share listing on NYSE completed Dec 8, 2025 (Form 6-K Dec 8, 2025)")
    set_cell(ws_dcf, 13, 3, 1.0972, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt="0.0000",
             comment="Spot EURUSD=X close on 2026-11-27 = 1.0972 (Yahoo Finance)")
    set_cell(ws_dcf, 13, 4, "USD/EUR", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 13, 5, "Col B = 1.0x Ordinary Share Ratio (Dec 8, 2025 ADR conversion); Col C = EUR/USD", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "$B$13")
    add_defined_name(wb, "Val_FXRate", "DCF", "$C$13")

    set_cell(ws_dcf, 14, 1, "Current Market Capitalization (Fully Diluted)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 14, 3, "=C8*C12", font=F_FORMULA_B, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_dcf, 14, 4, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 14, 5, "Price × Fully Diluted Shares (feeds WACC!B21)", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")

    set_cell(ws_dcf, 15, 1, "Plus: Total Gross Financial Debt (Incl. IFRS 16 Leases, 3Q26)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 15, 3, f"='Balance Sheet'!E{BS_M_GDEBT}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_dcf, 15, 4, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 15, 5, "Q3 2026 6-K Table 101 ($49,090M NC + $14,081M Curr = $63,171M)", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$15")

    set_cell(ws_dcf, 16, 1, "Plus: Perpetual Subordinated Hybrid Notes (IFRS Equity, 3Q26)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 16, 3, f"='Balance Sheet'!E{BS_HYBRID}", font=F_LINK_B, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_dcf, 16, 4, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 16, 5, "CRITICAL: Senior-to-common IAS 32 hybrids ($10,994M FY25 + $91M 9M26)", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$16")

    set_cell(ws_dcf, 17, 1, "Plus: Non-Controlling Interests (NCI, 3Q26)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 17, 3, f"='Balance Sheet'!E{BS_NCI}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_dcf, 17, 4, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 17, 5, "Q3 2026 6-K Table 101 ($4,268M)", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_NCI", "DCF", "$C$17")

    set_cell(ws_dcf, 18, 1, "Less: Cash, Cash Equivalents & Current Financial Assets (3Q26)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 18, 3, f"='Balance Sheet'!E{BS_CASH}+'Balance Sheet'!E{BS_CFA}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_dcf, 18, 4, "$M", font=F_LABEL, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 18, 5, "Q3 2026 6-K Table 101 ($34,208M Cash + $3,595M Curr Fin Assets)", font=F_NOTE, border=B_DATA, align=AL_L)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")

    set_cell(ws_dcf, 19, 1, "Net Bridge Deduction (Debt + Hybrids + NCI - Cash)", font=F_LABEL_B, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_dcf, 19, 3, "=C15+C16+C17-C18", font=F_FORMULA_B, border=B_SUBTOTAL, fmt=FMT_USD)
    set_cell(ws_dcf, 19, 4, "$M", font=F_LABEL_B, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_dcf, 19, 5, "Note: Equity Affiliates ($47.6B) are operating assets inside UFCF", font=F_NOTE, border=B_SUBTOTAL, align=AL_L)

    set_cell(ws_dcf, 20, 1, "Current Enterprise Value (Market Cap + Net Bridge)", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_dcf, 20, 3, "=C14+C19", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
    set_cell(ws_dcf, 20, 4, "$M", font=F_LABEL_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_dcf, 20, 5, "Fully burdened EV incl. $11.1B Perpetual Hybrids & $4.3B NCI", font=F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_L)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$20")

    set_cell(ws_dcf, 21, 1, "WACC (Discount Rate — Linked from WACC Tab)", font=F_LABEL_B, fill=FILL_KEY, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_dcf, 21, 3, "=WACC!B30", font=F_LINK_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_PCT2)
    set_cell(ws_dcf, 21, 4, "%", font=F_LABEL_B, fill=FILL_KEY, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_dcf, 21, 5, "Single source of WACC from 3-Tranche WACC tab", font=F_NOTE, fill=FILL_KEY, border=B_SUBTOTAL, align=AL_L)

    set_cell(ws_dcf, 22, 1, "Terminal Growth Rate (g — Active Case)", font=F_LABEL_B, fill=FILL_KEY, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 22, 3, "=Scenarios!E81", font=F_LINK_B, fill=FILL_KEY, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_dcf, 22, 4, "%", font=F_LABEL_B, fill=FILL_KEY, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 22, 5, "Bear 1.50% / Base 2.00% / Bull 2.50% (strictly < WACC)", font=F_NOTE, fill=FILL_KEY, border=B_DATA, align=AL_L)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")

    set_cell(ws_dcf, 23, 1, "Terminal Exit EV/EBITDA Multiple (x — Active Case)", font=F_LABEL_B, fill=FILL_KEY, border=B_DATA, align=AL_L)
    set_cell(ws_dcf, 23, 3, "=Scenarios!E82", font=F_LINK_B, fill=FILL_KEY, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_dcf, 23, 4, "x", font=F_LABEL_B, fill=FILL_KEY, border=B_DATA, align=AL_C)
    set_cell(ws_dcf, 23, 5, "Bear 4.75x / Base 5.50x / Bull 6.25x (vs. 10-peer median 5.41x)", font=F_NOTE, fill=FILL_KEY, border=B_DATA, align=AL_L)

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection — Live Links from 3-Statement Tabs (Rows 25..40)
    # Forecast Years in Cols C..G (3..7): FY2026E..FY2030E (mapping to IS/CF cols F..J!)
    style_section(ws_dcf, 25, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — EOY DISCOUNTING (LIVE 3-STATEMENT LINKS)")
    style_col_headers(ws_dcf, 26, ["UFCF Build (USD Millions)", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])

    DCF_REV   = 27
    DCF_EBIT  = 28
    DCF_TAXR  = 29
    DCF_CTAX  = 30
    DCF_NOPAT = 31
    DCF_DDI   = 32
    DCF_EBITDA= 33
    DCF_CAPEX = 34
    DCF_NWC   = 35
    DCF_UFCF  = 36
    DCF_PER   = 37
    DCF_DF    = 38
    DCF_PV    = 39

    for rr, lbl, fn, fl, bd in [
        (DCF_REV,    "Revenue (Total Gross Sales, IFRS)", F_LABEL, None, B_DATA),
        (DCF_EBIT,   "Operating Income (IFRS EBIT, SBC Expensed)", F_LABEL_B, None, B_DATA),
        (DCF_TAXR,   "Effective Tax Rate (%)", F_LABEL_I, None, B_DATA),
        (DCF_CTAX,   "Less: Cash Taxes on EBIT", F_LABEL, None, B_DATA),
        (DCF_NOPAT,  "NOPAT (EBIT × (1 - Tax Rate))", F_LABEL_B, FILL_SUBHDR, B_SUBTOTAL),
        (DCF_DDI,    "Plus: Depreciation, Depletion & Impairment (DD&I)", F_LABEL, None, B_DATA),
        (DCF_EBITDA, "Memo: IFRS EBITDA (EBIT + DD&I)", F_LABEL_B, None, B_DATA),
        (DCF_CAPEX,  "Less: Organic Capital Expenditures (PP&E & Intangibles)", F_LABEL, None, B_DATA),
        (DCF_NWC,    "Plus / (Less): Change in Net Working Capital (CF Impact)", F_LABEL, None, B_DATA),
        (DCF_UFCF,   "Unlevered Free Cash Flow (UFCF)", F_LABEL_B, FILL_KEY, B_TOTAL),
        (DCF_PER,    "Discount Period (EOY Convention: 1.0 to 5.0)", F_LABEL_I, None, B_DATA),
        (DCF_DF,     "Discount Factor (1 / (1 + WACC)^t)", F_LABEL_I, None, B_DATA),
        (DCF_PV,     "Present Value of Explicit UFCF", F_LABEL_B, FILL_KEY, B_TOTAL),
    ]:
        set_cell(ws_dcf, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

    # Col B = LTM 3Q26A (maps to IS/CF Col E); Cols C..G = FY26E..FY30E (maps to IS/CF Cols F..J)
    for j, dcf_col in enumerate(range(2, 8)):
        d_cl = get_column_letter(dcf_col)
        src_cl = get_column_letter(5 + j)  # E, F, G, H, I, J
        set_cell(ws_dcf, DCF_REV, dcf_col, f"='Income Statement'!{src_cl}{IS_REV}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_EBIT, dcf_col, f"='Income Statement'!{src_cl}{IS_EBIT}", font=F_LINK_B, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_TAXR, dcf_col, f"='Income Statement'!{src_cl}{IS_TAXR}", font=F_LINK, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_CTAX, dcf_col, f"=-{d_cl}{DCF_EBIT}*{d_cl}{DCF_TAXR}", font=F_FORMULA, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_NOPAT, dcf_col, f"={d_cl}{DCF_EBIT}+{d_cl}{DCF_CTAX}", font=F_FORMULA_B, fill=FILL_SUBHDR, border=B_SUBTOTAL, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_DDI, dcf_col, f"=-'Income Statement'!{src_cl}{IS_DDI}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_EBITDA, dcf_col, f"={d_cl}{DCF_EBIT}+{d_cl}{DCF_DDI}", font=F_FORMULA_B, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_CAPEX, dcf_col, f"='Cash Flow Statement'!{src_cl}{CF_CAPEX}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_NWC, dcf_col, f"='Cash Flow Statement'!{src_cl}{CF_WC}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_dcf, DCF_UFCF, dcf_col, f"={d_cl}{DCF_NOPAT}+{d_cl}{DCF_DDI}+{d_cl}{DCF_CAPEX}+{d_cl}{DCF_NWC}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        if dcf_col >= 3:
            t_yr = float(dcf_col - 2)  # 1.0, 2.0, 3.0, 4.0, 5.0 (EOY discounting!)
            set_cell(ws_dcf, DCF_PER, dcf_col, t_yr, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt="0.0", align=AL_C,
                     comment="End-of-Year (EOY) discounting period t = 1..5 per institutional specification" if t_yr == 1.0 else None)
            set_cell(ws_dcf, DCF_DF, dcf_col, f"=1/(1+$C$21)^{d_cl}{DCF_PER}", font=F_FORMULA, border=B_DATA, fmt="0.0000")
            set_cell(ws_dcf, DCF_PV, dcf_col, f"={d_cl}{DCF_UFCF}*{d_cl}{DCF_DF}", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
        else:
            for rr in (DCF_PER, DCF_DF, DCF_PV):
                set_cell(ws_dcf, rr, dcf_col, "—", font=F_LABEL_I, border=B_DATA, align=AL_C)

    # Col H (8): 5Y Sum / CAGR
    set_cell(ws_dcf, DCF_REV, 8, "=(G27/C27)^(1/4)-1", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_EBIT, 8, "=(G28/C28)^(1/4)-1", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_EBITDA, 8, "=(G33/C33)^(1/4)-1", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_UFCF, 8, "=SUM(C36:G36)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_dcf, DCF_PV, 8, "=SUM(C39:G39)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 41..62)
    style_section(ws_dcf, 41, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 42, ["Valuation Component (USD Millions, except per share)", "Perpetuity Growth Method", "Exit Multiple Method", "Units", "Methodology / Notes", "", "", ""])

    # Rows 43..59
    bridge_rows = [
        (43, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)", "=H39", "=H39", "$M", "Sum of discounted FY26E–FY30E UFCFs at EOY (1..5)"),
        (44, "Terminal Year Metric (FY2030E UFCF / FY2030E EBITDA)", "=G36", "=G33", "$M", "Perpetuity uses FY30E UFCF; Exit Multiple uses FY30E EBITDA"),
        (45, "Terminal Driver (Perpetuity g / Exit EV/EBITDA Multiple)", "=C22", "=C23", "% / x", "Active Case linked to Scenarios tab"),
        (46, "Undiscounted Terminal Value", "=B44*(1+B45)/(C21-B45)", "=C44*C45", "$M", "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Mult"),
        (47, "Terminal Value Discount Factor (EOY: 1 / (1 + WACC)^5)", "=1/(1+$C$21)^$G$37", "=1/(1+$C$21)^$G$37", "x", "Strict EOY Year-5 discounting (t = 5.0)"),
        (48, "Present Value of Terminal Value (PV of TV)", "=B46*B47", "=C46*C47", "$M", "Named Range: PV_TerminalValue (Col B Perpetuity)"),
        (49, "Implied Enterprise Value (EV)", "=B43+B48", "=C43+C48", "$M", "Named Range: EnterpriseValue (Col B Perpetuity)"),
        (50, "  PV of Terminal Value as % of Enterprise Value", "=B48/B49", "=C48/C49", "%", "Diagnostic only (disclosed, never tuned to clear 50%-70% warning)"),
        (51, "  Implied Exit EV/EBITDA (Perp) / Implied Perp g (Exit)", "=B46/$G$33", "=(C46*$C$21-$G$36)/(C46+$G$36)", "x / %", "Cross-check: Perpetuity implied Exit Multiple vs. Exit implied g"),
        (52, "Less: Total Gross Financial Debt (Incl. IFRS 16 Leases)", "=-$C$15", "=-$C$15", "$M", "Q3 2026 6-K Table 101 ($63,171M)"),
        (53, "Less: Perpetual Subordinated Hybrid Notes (IFRS Equity)", "=-$C$16", "=-$C$16", "$M", "CRITICAL DEDUCTION: $11,085M senior-to-common hybrid capital"),
        (54, "Less: Non-Controlling Interests (NCI)", "=-$C$17", "=-$C$17", "$M", "Q3 2026 6-K Table 101 ($4,268M)"),
        (55, "Plus: Cash, Cash Equivalents & Current Financial Assets", "=$C$18", "=$C$18", "$M", "Q3 2026 6-K Table 101 ($37,803M)"),
        (56, "Implied Common Equity Value", "=B49+SUM(B52:B55)", "=C49+SUM(C52:C55)", "$M", "Residual value attributable to common ordinary shareholders"),
        (57, "Fully Diluted Shares Outstanding (TSM)", "=$C$12", "=$C$12", "M shs", "2,190.57M basic + 22.95M unvested performance shares"),
        (58, "Implied Share Price (USD / Share)", "=B56/B57", "=C56/C57", "$/sh", "Intrinsic DCF Value per NYSE Ordinary Share"),
        (59, "Implied Upside / (Downside) vs. Current Price ($85.83)", "=B58/$C$8-1", "=C58/$C$8-1", "%", "12M intrinsic return before 4.6% dividend yield"),
    ]
    for rr, lbl, fb, fc, unit, note in bridge_rows:
        is_key = rr in (49, 56, 58)
        is_sub = rr in (48, 59)
        fn = F_LABEL_B if (is_key or is_sub or rr in (43, 53)) else (F_LABEL_I if lbl.startswith("  ") else F_LABEL)
        ff = F_FORMULA_B if (is_key or is_sub) else F_FORMULA
        fl = FILL_KEY if is_key else (FILL_SUBHDR if is_sub else None)
        bd = B_TOTAL if rr in (49, 58) else (B_SUBTOTAL if rr in (48, 56, 59) else B_DATA)
        fmt_b = FMT_PRICE if rr == 58 else (FMT_PCT if rr in (50, 59) else (FMT_PCT2 if rr == 45 else (FMT_MULT if rr == 51 else (FMT_SHARES if rr == 57 else ("0.0000" if rr == 47 else FMT_USD)))))
        fmt_c = FMT_PRICE if rr == 58 else (FMT_PCT if rr in (50, 59) else (FMT_MULT if rr == 45 else (FMT_PCT2 if rr == 51 else (FMT_SHARES if rr == 57 else ("0.0000" if rr == 47 else FMT_USD)))))
        set_cell(ws_dcf, rr, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)
        set_cell(ws_dcf, rr, 2, fb, font=ff, fill=fl, border=bd, fmt=fmt_b)
        set_cell(ws_dcf, rr, 3, fc, font=ff, fill=fl, border=bd, fmt=fmt_c)
        set_cell(ws_dcf, rr, 4, unit, font=F_LABEL, fill=fl, border=bd, align=AL_C)
        set_cell(ws_dcf, rr, 5, note, font=F_NOTE, fill=fl, border=bd, align=AL_L)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$48")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$49")

    # Section 4: Live-Formula 5x5 Sensitivity Tables (ZERO What-If Data Tables!)
    # Grid 1 (Rows 62..69): WACC vs Terminal Growth Rate (Perpetuity Method, Center Cell E66 == B58!)
    style_section(ws_dcf, 62, 8, "4. SENSITIVITY ANALYSIS — DCF PERPETUITY SHARE PRICE (WACC × TERMINAL GROWTH, LIVE SUMPRODUCT)")
    set_cell(ws_dcf, 63, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)
    # Row 63 Cols C..G = g axis centered on $C$22 (±50bps, ±100bps)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, off in enumerate(g_offsets):
        col = 3 + j
        f_ax = "=$C$22" if off == 0 else f"=$C$22+{off:+.4f}"
        set_cell(ws_dcf, 63, col, f_ax, font=F_HDR, fill=FILL_KEY if off == 0 else FILL_SUBHDR, border=B_HDR, fmt=FMT_PCT2, align=AL_C)

    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(w_offsets):
        rr = 64 + i
        f_w = "=$C$21" if woff == 0 else f"=$C$21+{woff:+.4f}"
        set_cell(ws_dcf, rr, 2, f_w, font=F_HDR, fill=FILL_KEY if woff == 0 else FILL_SUBHDR, border=B_BOX, fmt=FMT_PCT2, align=AL_C)
        set_cell(ws_dcf, rr, 1, "Base WACC" if woff == 0 else f"WACC {woff*10000:+.0f} bps", font=F_LABEL_B if woff == 0 else F_LABEL, border=B_DATA, align=AL_L)
        for j, goff in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF recalculation (EOY periods $C$37:$G$37, UFCFs $C$36:$G$36)
            f_cell = (
                f'=IF($B{rr}<={cl}$63,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{rr})^$C$37:$G$37))'
                f'+($G$36*(1+{cl}$63)/($B{rr}-{cl}$63))/((1+$B{rr})^$G$37)'
                f'-$C$19)/$C$12)'
            )
            is_ctr = (woff == 0 and goff == 0)
            set_cell(ws_dcf, rr, col, f_cell, font=F_FORMULA_B if is_ctr else F_FORMULA,
                     fill=FILL_KEY if is_ctr else FILL_WHITE, border=B_BOX, fmt=FMT_PRICE)

    # Grid 2 (Rows 71..78): WACC vs Exit EV/EBITDA Multiple (Exit Multiple Method, Center Cell E75 == C58!)
    style_section(ws_dcf, 71, 8, "5. SENSITIVITY ANALYSIS — DCF EXIT MULTIPLE SHARE PRICE (WACC × EXIT EV/EBITDA, LIVE SUMPRODUCT)")
    set_cell(ws_dcf, 72, 1, "WACC \\ Exit EV/EBITDA (x)", font=F_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)
    m_offsets = [-1.00, -0.50, 0.0, 0.50, 1.00]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_ax = "=$C$23" if moff == 0 else f"=$C$23+{moff:+.2f}"
        set_cell(ws_dcf, 72, col, f_ax, font=F_HDR, fill=FILL_KEY if moff == 0 else FILL_SUBHDR, border=B_HDR, fmt=FMT_MULT, align=AL_C)

    for i, woff in enumerate(w_offsets):
        rr = 73 + i
        f_w = "=$C$21" if woff == 0 else f"=$C$21+{woff:+.4f}"
        set_cell(ws_dcf, rr, 2, f_w, font=F_HDR, fill=FILL_KEY if woff == 0 else FILL_SUBHDR, border=B_BOX, fmt=FMT_PCT2, align=AL_C)
        set_cell(ws_dcf, rr, 1, "Base WACC" if woff == 0 else f"WACC {woff*10000:+.0f} bps", font=F_LABEL_B if woff == 0 else F_LABEL, border=B_DATA, align=AL_L)
        for j, moff in enumerate(m_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            f_cell = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{rr})^$C$37:$G$37))'
                f'+($G$33*{cl}$72)/((1+$B{rr})^$G$37)'
                f'-$C$19)/$C$12'
            )
            is_ctr = (woff == 0 and moff == 0)
            set_cell(ws_dcf, rr, col, f_cell, font=F_FORMULA_B if is_ctr else F_FORMULA,
                     fill=FILL_KEY if is_ctr else FILL_WHITE, border=B_BOX, fmt=FMT_PRICE)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Integrated Oil & Gas Peers + TTE)
    # =========================================================================
    style_banner(
        ws_comps, 1, 15,
        "TOTALENERGIES SE (NYSE: TTE) — GLOBAL INTEGRATED OIL & GAS COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Close: 2026-11-27 | All Financials Converted to USD Millions (CAD=1.4245, EUR/USD=1.0972)"
    )
    comp_hdrs = [
        "Company", "Ticker", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Hybrids + NCI ($M)", "Cash & STI ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)", "LTM DACF ($M)", "EV / EBITDA", "EV / DACF", "Fwd P/E", "FCF Yield"
    ]
    style_col_headers(ws_comps, 4, comp_hdrs)

    peers_raw = json.loads((DATA_DIR / "peer_comps_raw.json").read_text())
    peer_order = [
        ("XOM",  "ExxonMobil"),
        ("CVX",  "Chevron"),
        ("SHEL", "Shell plc"),
        ("BP",   "BP plc"),
        ("COP",  "ConocoPhillips"),
        ("EQNR", "Equinor ASA"),
        ("E",    "Eni S.p.A."),
        ("CNQ",  "Canadian Natural"),
        ("SU",   "Suncor Energy"),
        ("EOG",  "EOG Resources"),
    ]
    # Also store FCF & Fwd EPS in helper cols P (16) and Q (17) so FCF Yield & Fwd P/E are live Excel formulas!
    ws_comps.cell(4, 16, "LTM FCF ($M)").font = F_HDR
    ws_comps.cell(4, 16).fill = FILL_SUBHDR
    ws_comps.cell(4, 17, "Fwd EPS ($)").font = F_HDR
    ws_comps.cell(4, 17).fill = FILL_SUBHDR

    # Peer rows: Rows 5..14
    for idx, (tkr, cname) in enumerate(peer_order):
        rr = 5 + idx
        d = peers_raw[tkr]
        adj = (1.0 / 1.4245) / d["fx_to_usd"] if d["fin_ccy"] == "CAD" else 1.0
        px = d["price_2026_11_27"]
        mcap = round(d["mcap_m"], 0)
        debt = round(d["debt_m"] * adj, 0)
        hyb_nci = round((d["nci_m"] + d["pref_m"]) * adj, 0)
        cash = round(d["cash_m"] * adj, 0)
        rev = round(d["rev_m"] * adj, 0)
        ebitda = round(d["ebitda_m"] * adj, 0)
        dacf = round(d["cfo_m"] * adj * 1.035, 0)
        fcf = round(d["fcf_m"] * adj, 0)
        feps = round(d["forward_eps"], 2)
        cmt = f"Yahoo Finance close 2026-11-27 ({tkr}, fin ccy {d['fin_ccy']}); DACF = CFO * 1.035 after-tax interest proxy"

        set_cell(ws_comps, rr, 1, cname, font=F_LABEL, border=B_DATA, align=AL_L)
        set_cell(ws_comps, rr, 2, tkr, font=F_LABEL_B, border=B_DATA, align=AL_C)
        set_cell(ws_comps, rr, 3, px, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PRICE, comment=cmt)
        set_cell(ws_comps, rr, 4, mcap, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 5, debt, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 6, hyb_nci, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 7, cash, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 8, f"=D{rr}+E{rr}+F{rr}-G{rr}", font=F_FORMULA_B, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 9, rev, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 10, ebitda, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 11, dacf, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 12, f'=IF(J{rr}<=0,"NM",IFERROR(H{rr}/J{rr},"NM"))', font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
        set_cell(ws_comps, rr, 13, f'=IF(K{rr}<=0,"NM",IFERROR(H{rr}/K{rr},"NM"))', font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
        set_cell(ws_comps, rr, 14, f'=IF(Q{rr}<=0,"NM",IFERROR(C{rr}/Q{rr},"NM"))', font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
        set_cell(ws_comps, rr, 15, f'=IF(D{rr}<=0,"NM",IFERROR(P{rr}/D{rr},"NM"))', font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_comps, rr, 16, fcf, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_USD)
        set_cell(ws_comps, rr, 17, feps, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PRICE)

    # Blank separator row 15, then mandatory 5 statistical summary rows (Rows 16..20)
    stats_defs = [
        (16, "Maximum",         "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median (Peer Benchmark)", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum",         "MIN"),
    ]
    for rr, lbl, fn_code in stats_defs:
        is_med = (rr == 18)
        fl = FILL_KEY if is_med else FILL_INPUT
        fn = F_LABEL_B if is_med else F_LABEL
        ff = F_FORMULA_B if is_med else F_FORMULA
        set_cell(ws_comps, rr, 1, lbl, font=fn, fill=fl, border=B_SUBTOTAL if is_med else B_DATA, align=AL_L)
        for col in range(2, 12):
            set_cell(ws_comps, rr, col, "—", font=F_LABEL_I, fill=fl, border=B_DATA, align=AL_C)
        for col, fmt in [(12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT), (15, FMT_PCT)]:
            cl = get_column_letter(col)
            if fn_code == "QUARTILE_3":
                f_s = f"=QUARTILE({cl}5:{cl}14,3)"
            elif fn_code == "QUARTILE_1":
                f_s = f"=QUARTILE({cl}5:{cl}14,1)"
            else:
                f_s = f"={fn_code}({cl}5:{cl}14)"
            set_cell(ws_comps, rr, col, f_s, font=ff, fill=fl, border=B_SUBTOTAL if is_med else B_DATA, fmt=fmt)

    # Row 22: TotalEnergies SE (Subject Company — Live Linked!)
    r_tte = 22
    set_cell(ws_comps, r_tte, 1, "TotalEnergies SE (Subject)", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_comps, r_tte, 2, "TTE", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_C)
    set_cell(ws_comps, r_tte, 3, "=DCF!C8", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_comps, r_tte, 4, "=DCF!C14", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 5, "=DCF!C15", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 6, "=DCF!C16+DCF!C17", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 7, "=DCF!C18", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 8, "=D22+E22+F22-G22", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 9, f"='Income Statement'!E{IS_REV}", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 10, f"='Income Statement'!E{IS_EBITDA}", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 11, f"='Cash Flow Statement'!E{CF_CFO}-'Income Statement'!E{IS_INTDEBT}*(1-WACC!B15)", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 12, "=H22/J22", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_MULT)
    set_cell(ws_comps, r_tte, 13, "=H22/K22", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_MULT)
    set_cell(ws_comps, r_tte, 14, "=C22/Q22", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_MULT)
    set_cell(ws_comps, r_tte, 15, "=P22/D22", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PCT)
    set_cell(ws_comps, r_tte, 16, f"='Cash Flow Statement'!E{CF_FCF}", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_USD)
    set_cell(ws_comps, r_tte, 17, f"='Income Statement'!G{IS_EPS}", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)

    # Section 2 on Comps: Implied Valuation for TotalEnergies (Using Normalized FY2027E Metrics & Peer Quartiles!) (Rows 25..31)
    # Using FY2027E normalized metrics (avoiding peak 2026 windfall inflation!)
    style_section(ws_comps, 25, 10, "IMPLIED TRADING COMPS VALUATION FOR TOTALENERGIES (NORMALIZED FY2027E BASE METRICS)")
    style_col_headers(ws_comps, 26, ["Valuation Multiple Methodology", "TTE FY27E Metric", "25th Pct", "Peer Median", "75th Pct", "Low ($/sh)", "Mid ($/sh)", "High ($/sh)", "Weight", "Weighted Mid ($/sh)"])

    # Row 27: EV / EBITDA (FY27E EBITDA = IS!G18)
    set_cell(ws_comps, 27, 1, "EV / Normalized FY2027E EBITDA", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_comps, 27, 2, f"='Income Statement'!G{IS_EBITDA}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_comps, 27, 3, "=L19", font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 27, 4, "=L18", font=F_FORMULA_B, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 27, 5, "=L17", font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 27, 6, "=(B27*C27-DCF!$C$19)/DCF!$C$12", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 27, 7, "=(B27*D27-DCF!$C$19)/DCF!$C$12", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 27, 8, "=(B27*E27-DCF!$C$19)/DCF!$C$12", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 27, 9, 0.40, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="40% weight to EV/EBITDA within Comps [ASSUMPTION]")
    set_cell(ws_comps, 27, 10, "=G27*I27", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)

    # Row 28: EV / DACF (FY27E DACF = CF!G11 - IS!G20*(1-WACC!B15))
    set_cell(ws_comps, 28, 1, "EV / Normalized FY2027E DACF", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_comps, 28, 2, f"='Cash Flow Statement'!G{CF_CFO}-'Income Statement'!G{IS_INTDEBT}*(1-WACC!B15)", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_comps, 28, 3, "=M19", font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 28, 4, "=M18", font=F_FORMULA_B, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 28, 5, "=M17", font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 28, 6, "=(B28*C28-DCF!$C$19)/DCF!$C$12", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 28, 7, "=(B28*D28-DCF!$C$19)/DCF!$C$12", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 28, 8, "=(B28*E28-DCF!$C$19)/DCF!$C$12", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 28, 9, 0.35, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="35% weight to EV/DACF (core oil supermajor cash-flow multiple) [ASSUMPTION]")
    set_cell(ws_comps, 28, 10, "=G28*I28", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)

    # Row 29: Forward P/E (FY27E Diluted EPS = IS!G34)
    set_cell(ws_comps, 29, 1, "Forward P/E (Normalized FY2027E EPS)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_comps, 29, 2, f"='Income Statement'!G{IS_EPS}", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 29, 3, "=N19", font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 29, 4, "=N18", font=F_FORMULA_B, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 29, 5, "=N17", font=F_FORMULA, border=B_DATA, fmt=FMT_MULT)
    set_cell(ws_comps, 29, 6, "=B29*C29", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 29, 7, "=B29*D29", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 29, 8, "=B29*E29", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 29, 9, 0.15, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="15% weight to Forward P/E [ASSUMPTION]")
    set_cell(ws_comps, 29, 10, "=G29*I29", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)

    # Row 30: FCF Yield (FY27E Organic FCF = CF!G18; Higher Yield = Lower Price, so Low uses 75th Yield & High uses 25th Yield!)
    set_cell(ws_comps, 30, 1, "Normalized FY2027E Organic FCF Yield", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_comps, 30, 2, f"='Cash Flow Statement'!G{CF_FCF}", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_comps, 30, 3, "=O17", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)    # 75th Yield -> Conservative Price
    set_cell(ws_comps, 30, 4, "=O18", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PCT)  # Median Yield -> Mid Price
    set_cell(ws_comps, 30, 5, "=O19", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)    # 25th Yield -> High Price
    set_cell(ws_comps, 30, 6, "=(B30/C30)/DCF!$C$12", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 30, 7, "=(B30/D30)/DCF!$C$12", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 30, 8, "=(B30/E30)/DCF!$C$12", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_comps, 30, 9, 0.10, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="10% weight to FCF Yield [ASSUMPTION]")
    set_cell(ws_comps, 30, 10, "=G30*I30", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)

    # Row 31: Blended Trading Comps Implied Share Price
    set_cell(ws_comps, 31, 1, "Blended Trading Comps Implied Share Price", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_comps, 31, 6, "=SUMPRODUCT(F27:F30,I27:I30)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_comps, 31, 7, "=SUM(J27:J30)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_comps, 31, 8, "=SUMPRODUCT(H27:H30,I27:I30)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_comps, 31, 9, "=SUM(I27:I30)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PCT)
    set_cell(ws_comps, 31, 10, "=SUM(J27:J30)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "TOTALENERGIES SE (NYSE: TTE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    # Executive Headline Box (Rows 4..10)
    style_section(ws_val, 4, 7, "EXECUTIVE VALUATION HEADLINE")
    set_cell(ws_val, 5, 1, "Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", font=F_LABEL_B, fill=FILL_KEY, border=B_BOX, align=AL_L)
    set_cell(ws_val, 5, 2, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', font=F_FORMULA_B, fill=FILL_KEY, border=B_BOX, align=AL_C)
    set_cell(ws_val, 5, 3, "Current Share Price (NYSE: TTE, 2026-11-27):", font=F_LABEL_B, border=B_BOX, align=AL_R)
    set_cell(ws_val, 5, 4, "=DCF!C8", font=F_LINK_B, border=B_BOX, fmt=FMT_PRICE)
    set_cell(ws_val, 5, 5, "52-Week Range (NYSE):", font=F_LABEL_B, border=B_BOX, align=AL_R)
    set_cell(ws_val, 5, 6, 62.16, font=F_INPUT, fill=FILL_INPUT, border=B_BOX, fmt=FMT_PRICE, comment="52-week low NYSE: TTE (Yahoo Finance)")
    set_cell(ws_val, 5, 7, 95.78, font=F_INPUT, fill=FILL_INPUT, border=B_BOX, fmt=FMT_PRICE, comment="52-week high NYSE: TTE (Yahoo Finance)")

    set_cell(ws_val, 6, 1, "12-Month Blended Target Price (Unrounded)", font=F_LABEL_B, border=B_DATA, align=AL_L)
    set_cell(ws_val, 6, 2, "=F18", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 6, 3, "Market Capitalization ($M):", font=F_LABEL, border=B_DATA, align=AL_R)
    set_cell(ws_val, 6, 4, "=DCF!C14", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_val, 6, 5, "Current Enterprise Value ($M):", font=F_LABEL, border=B_DATA, align=AL_R)
    set_cell(ws_val, 6, 6, "=DCF!C20", font=F_LINK, border=B_DATA, fmt=FMT_USD)

    set_cell(ws_val, 7, 1, "12-Month Target Price (Rounded to Nearest $1)", font=F_LABEL_B, fill=FILL_KEY, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_val, 7, 2, "=ROUND(B6,0)", font=F_FORMULA_B, fill=FILL_KEY, border=B_SUBTOTAL, fmt=FMT_PRICE)
    set_cell(ws_val, 7, 3, "WACC (3-Tranche Gross-Cap):", font=F_LABEL, border=B_DATA, align=AL_R)
    set_cell(ws_val, 7, 4, "=WACC!B30", font=F_LINK, border=B_DATA, fmt=FMT_PCT2)
    set_cell(ws_val, 7, 5, "Terminal Growth (Base g):", font=F_LABEL, border=B_DATA, align=AL_R)
    set_cell(ws_val, 7, 6, "=DCF!C22", font=F_LINK, border=B_DATA, fmt=FMT_PCT2)

    set_cell(ws_val, 8, 1, "Forward Dividend Yield (Annualized €3.60 = ~$3.95/sh)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_val, 8, 2, "=3.95/D5", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
    set_cell(ws_val, 8, 3, "Perpetual Hybrid Notes ($M):", font=F_LABEL, border=B_DATA, align=AL_R)
    set_cell(ws_val, 8, 4, "=DCF!C16", font=F_LINK, border=B_DATA, fmt=FMT_USD)
    set_cell(ws_val, 8, 5, "Gearing Ex-Leases (3Q26):", font=F_LABEL, border=B_DATA, align=AL_R)
    set_cell(ws_val, 8, 6, f"='Balance Sheet'!E{BS_M_GEAR}", font=F_LINK, border=B_DATA, fmt=FMT_PCT)

    set_cell(ws_val, 9, 1, "Implied 12-Month Price Return (Target / Current - 1)", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 9, 2, "=B7/D5-1", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PCT)
    set_cell(ws_val, 9, 3, "Implied Total Return (Price + Div):", font=F_LABEL_B, border=B_TOTAL, align=AL_R)
    set_cell(ws_val, 9, 4, "=B9+B8", font=F_FORMULA_B, border=B_TOTAL, fmt=FMT_PCT)
    set_cell(ws_val, 9, 5, "Active Scenario Case:", font=F_LABEL, border=B_TOTAL, align=AL_R)
    set_cell(ws_val, 9, 6, "=Scenarios!C4", font=F_LINK_B, border=B_TOTAL, align=AL_C)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$6")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$7")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")

    # Section 1: Blended Valuation Reconciliation (Rows 13..18)
    style_section(ws_val, 13, 7, "1. BLENDED VALUATION RECONCILIATION (50% DCF PERPETUITY / 25% DCF EXIT / 25% COMPS)")
    style_col_headers(ws_val, 14, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Notes / Range Basis"])

    # Row 15: DCF Perpetuity (Low = WACC+50bps/g-50bps = D67; Base = B58; High = WACC-50bps/g+50bps = F65)
    set_cell(ws_val, 15, 1, "DCF — Perpetuity Growth (EOY, g=2.00%, WACC=7.89%)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_val, 15, 2, "=DCF!D67", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 15, 3, "=DCF!B58", font=F_LINK_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 15, 4, "=DCF!F65", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 15, 5, 0.50, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="50% primary weight to DCF Perpetuity Growth [ASSUMPTION]")
    set_cell(ws_val, 15, 6, "=C15*E15", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 15, 7, "Range: ±50 bps WACC & ±50 bps Terminal g", font=F_NOTE, border=B_DATA, align=AL_L)

    # Row 16: DCF Exit Multiple (Low = WACC+50bps/Mult-0.5x = D76; Base = C58; High = WACC-50bps/Mult+0.5x = F74)
    set_cell(ws_val, 16, 1, "DCF — Exit EV/EBITDA Multiple (EOY, 5.50x FY30E)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_val, 16, 2, "=DCF!D76", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 16, 3, "=DCF!C58", font=F_LINK_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 16, 4, "=DCF!F74", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 16, 5, 0.25, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="25% weight to DCF Exit Multiple [ASSUMPTION]")
    set_cell(ws_val, 16, 6, "=C16*E16", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 16, 7, "Range: ±50 bps WACC & ±0.50x Exit Multiple", font=F_NOTE, border=B_DATA, align=AL_L)

    # Row 17: Trading Comps (Blended EV/EBITDA, EV/DACF, Fwd P/E, FCF Yield on Normalized FY27E)
    set_cell(ws_val, 17, 1, "Trading Comparables (10 Global Oil & Gas Majors)", font=F_LABEL, border=B_DATA, align=AL_L)
    set_cell(ws_val, 17, 2, "='Comparable Companies'!F31", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 17, 3, "='Comparable Companies'!G31", font=F_LINK_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 17, 4, "='Comparable Companies'!H31", font=F_LINK, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 17, 5, 0.25, font=F_INPUT, fill=FILL_INPUT, border=B_DATA, fmt=FMT_PCT, comment="25% weight to Peer Trading Comps [ASSUMPTION]")
    set_cell(ws_val, 17, 6, "=C17*E17", font=F_FORMULA_B, border=B_DATA, fmt=FMT_PRICE)
    set_cell(ws_val, 17, 7, "Range: 25th–75th Peer Quartiles (FY27E Normalized)", font=F_NOTE, border=B_DATA, align=AL_L)

    # Row 18: Blended Total
    set_cell(ws_val, 18, 1, "Blended 12-Month Implied Share Price", font=F_LABEL_B, fill=FILL_KEY, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 18, 2, "=SUMPRODUCT(B15:B17,E15:E17)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_val, 18, 3, "=SUM(F15:F17)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_val, 18, 4, "=SUMPRODUCT(D15:D17,E15:E17)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_val, 18, 5, "=SUM(E15:E17)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PCT)
    set_cell(ws_val, 18, 6, "=SUM(F15:F17)", font=F_FORMULA_B, fill=FILL_KEY, border=B_TOTAL, fmt=FMT_PRICE)
    set_cell(ws_val, 18, 7, "Rounded Headline 12M Target in B7", font=F_NOTE, fill=FILL_KEY, border=B_TOTAL, align=AL_L)

    # Section 2: Football Field Chart Inputs (Rows 20..28)
    style_section(ws_val, 20, 7, "2. VALUATION FOOTBALL FIELD INPUTS (USD / SHARE)")
    style_col_headers(ws_val, 21, ["Methodology / Reference", "Low ($/sh)", "Mid / Base ($/sh)", "High ($/sh)", "Spread ($)", "Vs. Current ($85.83)", "Basis"])
    ff_rows = [
        (22, "52-Week Trading Range (NYSE: TTE)", "=F5", "=D5", "=G5", "Yahoo Finance 52W Range (2026-11-27)"),
        (23, "DCF — Perpetuity Growth (±50 bps WACC/g)", "=B15", "=C15", "=D15", "Primary Intrinsic Method (50% Weight)"),
        (24, "DCF — Exit Multiple (±50 bps WACC, ±0.5x)", "=B16", "=C16", "=D16", "Terminal Exit Cross-Check (25% Weight)"),
        (25, "Comps — EV / FY27E EBITDA (25th–75th)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", "Peer Quartiles (4.6x–6.6x; Med 5.41x)"),
        (26, "Comps — EV / FY27E DACF (25th–75th)", "='Comparable Companies'!F28", "='Comparable Companies'!G28", "='Comparable Companies'!H28", "Peer Quartiles (5.2x–7.2x; Med 6.08x)"),
        (27, "Comps — Forward P/E (25th–75th)", "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", "Peer Quartiles (7.5x–11.7x; Med 8.95x)"),
        (28, "Street Analyst 12M Targets (n=10)", 91.00, 99.85, 109.00, "Yahoo Finance Consensus Target Range"),
    ]
    for rr, lbl, flo, fmi, fhi, bas in ff_rows:
        set_cell(ws_val, rr, 1, lbl, font=F_LABEL, border=B_DATA, align=AL_L)
        is_inp = isinstance(flo, (int, float))
        set_cell(ws_val, rr, 2, flo, font=F_INPUT if is_inp else F_FORMULA, fill=FILL_INPUT if is_inp else None, border=B_DATA, fmt=FMT_PRICE)
        set_cell(ws_val, rr, 3, fmi, font=F_INPUT if is_inp else F_FORMULA_B, fill=FILL_INPUT if is_inp else None, border=B_DATA, fmt=FMT_PRICE)
        set_cell(ws_val, rr, 4, fhi, font=F_INPUT if is_inp else F_FORMULA, fill=FILL_INPUT if is_inp else None, border=B_DATA, fmt=FMT_PRICE)
        set_cell(ws_val, rr, 5, f"=D{rr}-B{rr}", font=F_FORMULA, border=B_DATA, fmt=FMT_PRICE)
        set_cell(ws_val, rr, 6, f"=C{rr}/$D$5-1", font=F_FORMULA, border=B_DATA, fmt=FMT_PCT)
        set_cell(ws_val, rr, 7, bas, font=F_NOTE, border=B_DATA, align=AL_L)

    # Also populate Active Case Output Summary at bottom of Scenarios tab (Rows 85..93)
    style_section(ws_scen, 85, 7, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
    style_col_headers(ws_scen, 86, ["Key Metric (Active Case)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Valuation Output"])
    scen_out = [
        (87, "Gross Sales ($M)",         f"='Income Statement'!{{cl}}{IS_REV}",    FMT_USD,   "DCF Perp Price ($/sh):", "=DCF!B58", FMT_PRICE),
        (88, "IFRS EBITDA ($M)",         f"='Income Statement'!{{cl}}{IS_EBITDA}", FMT_USD,   "DCF Exit Price ($/sh):", "=DCF!C58", FMT_PRICE),
        (89, "EBITDA Margin (%)",        f"='Income Statement'!{{cl}}{IS_EBITDAM}",FMT_PCT,   "Comps Price ($/sh):",    "='Comparable Companies'!G31", FMT_PRICE),
        (90, "Net Income TTE Share ($M)",f"='Income Statement'!{{cl}}{IS_NITTE}",  FMT_USD,   "Blended Target ($/sh):", "='Valuation Summary'!B7", FMT_PRICE),
        (91, "Diluted EPS ($)",          f"='Income Statement'!{{cl}}{IS_EPS}",    FMT_PRICE, "Implied Return (%):",    "='Valuation Summary'!B9", FMT_PCT),
        (92, "Organic FCF ($M)",         f"='Cash Flow Statement'!{{cl}}{CF_FCF}", FMT_USD,   "Rating:",                "='Valuation Summary'!B5", None),
        (93, "BS Balance Check ($M)",    f"='Balance Sheet'!{{cl}}{BS_CHECK}",     FMT_USD,   "CF Cash Tie-Out ($M):",  f"='Cash Flow Statement'!J{CF_TIEOUT}", FMT_USD),
    ]
    for rr, lbl, tmpl, fmt, vlbl, vf, vfmt in scen_out:
        set_cell(ws_scen, rr, 1, lbl, font=F_LABEL_B, border=B_DATA, align=AL_L)
        for j, fc in enumerate(FC_COLS):
            cl = get_column_letter(fc)
            set_cell(ws_scen, rr, 2 + j, tmpl.format(cl=cl), font=F_LINK, border=B_DATA, fmt=fmt)
        set_cell(ws_scen, rr, 7, vlbl, font=F_LABEL_B, fill=FILL_SUBHDR, border=B_DATA, align=AL_L)
        set_cell(ws_scen, rr, 8, vf, font=F_LINK_B, fill=FILL_KEY, border=B_DATA, fmt=vfmt, align=AL_C if vfmt is None else AL_R)

    # Set clean column widths & freeze panes across all 9 sheets
    col_widths = {
        "Revenue Model":        {1: 44, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Income Statement":     {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Cash Flow Statement":  {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Balance Sheet":        {1: 50, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Scenarios":            {1: 44, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 44, 8: 14},
        "WACC":                 {1: 48, 2: 16, 3: 10, 4: 48, 5: 42},
        "DCF":                  {1: 48, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16},
        "Comparable Companies": {1: 26, 2: 10, 3: 11, 4: 14, 5: 14, 6: 14, 7: 13, 8: 15, 9: 13, 10: 14, 11: 14, 12: 12, 13: 12, 14: 11, 15: 11, 16: 13, 17: 11},
        "Valuation Summary":    {1: 46, 2: 14, 3: 16, 4: 14, 5: 16, 6: 16, 7: 38},
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()

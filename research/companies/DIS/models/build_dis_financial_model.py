#!/usr/bin/env python3
"""
Build institutional 9-tab integrated financial & valuation model for The Walt Disney Company (NYSE: DIS).
Report Date: 2026-11-30 | Market Data Close: 2026-11-27 | Primary Filing: FY2026 Form 10-K (filed 2026-11-17)

Tabs (9 canonical):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary (includes transparent SOTP cross-check)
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/DIS/data"
OUT_XLSX = REPO_ROOT / "research/companies/DIS/models/DIS_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_INPUT = "0000FF"
BLACK_FORMULA = "000000"
GREEN_LINK = "008000"
DARK_GREY_TXT = "595959"

FONT_FAMILY = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_COL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE)
FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color=NAVY)
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=9, italic=True, color=DARK_GREY_TXT)
FONT_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color=BLACK_FORMULA)
FONT_SEC_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
FONT_INPUT = Font(name=FONT_FAMILY, size=10, color=BLUE_INPUT)
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color=BLUE_INPUT)
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, color=BLACK_FORMULA)
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color=BLACK_FORMULA)
FONT_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color=DARK_GREY_TXT)
FONT_LINK = Font(name=FONT_FAMILY, size=10, color=GREEN_LINK)
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color=GREEN_LINK)

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color=NAVY)
DOUBLE_BOTTOM = Side(border_style="double", color=BLACK_FORMULA)
TOP_THIN = Side(border_style="thin", color=BLACK_FORMULA)

BORDER_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOTTOM)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""

ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 10-column period map: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=FY26A | G=FY27E, H=FY28E, I=FY29E, J=FY30E, K=FY31E
PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
           "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
HIST_COLS = [2, 3, 4, 5, 6]   # B..F
PROJ_COLS = [7, 8, 9, 10, 11]  # G..K
ALL_COLS = HIST_COLS + PROJ_COLS


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "EquityResearchHarness")


def style_sheet_banner(ws, title: str, subtitle: str, max_col: int = 11) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.cell(1, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | THE WALT DISNEY COMPANY (NYSE: DIS)")
    for c in range(1, max_col + 1):
        cell = ws.cell(1, c)
        cell.fill = FILL_NAVY
        cell.font = FONT_BANNER
    ws.row_dimensions[1].height = 22
    ws.cell(2, 1, title).font = FONT_TITLE
    ws.row_dimensions[2].height = 20
    ws.cell(3, 1, subtitle).font = FONT_SUBTITLE
    ws.row_dimensions[3].height = 16


def style_section_bar(ws, row: int, label: str, max_col: int = 11) -> None:
    ws.cell(row, 1, label)
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = FILL_NAVY
        cell.font = FONT_SEC_HDR
        cell.alignment = ALIGN_LEFT if c == 1 else ALIGN_CENTER
    ws.row_dimensions[row].height = 19


def style_period_headers(ws, row: int, col_start: int = 2, headers: list[str] | None = None, col1_label: str = "($ in millions, except per-share data)") -> None:
    hdrs = headers if headers is not None else PERIODS
    c1 = ws.cell(row, 1, col1_label)
    c1.fill = FILL_COL_HDR
    c1.font = FONT_COL_HDR
    c1.alignment = ALIGN_LEFT
    c1.border = BORDER_HDR
    for i, h in enumerate(hdrs):
        cell = ws.cell(row, col_start + i, h)
        cell.fill = FILL_COL_HDR
        cell.font = FONT_COL_HDR
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_HDR
    ws.row_dimensions[row].height = 20


def set_row_label(ws, row: int, label: str, bold: bool = False, italic: bool = False, fill=None, border=None, indent: int = 0) -> None:
    cell = ws.cell(row, 1, ("  " * indent) + label)
    cell.font = FONT_FORMULA_BOLD if bold else (FONT_FORMULA_ITALIC if italic else FONT_FORMULA)
    cell.alignment = ALIGN_LEFT
    if fill:
        cell.fill = fill
    if border:
        cell.border = border


def write_input(ws, row: int, col: int, val, fmt: str = FMT_INT, comment: str | None = None, bold: bool = False, shaded: bool = True):
    cell = ws.cell(row, col, val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    cell.number_format = fmt
    cell.alignment = ALIGN_RIGHT
    if shaded:
        cell.fill = FILL_INPUT
    cell.border = BORDER_DATA
    if comment:
        add_comment(cell, comment)
    return cell


def write_formula(ws, row: int, col: int, formula: str, fmt: str = FMT_INT, link: bool = False, bold: bool = False, italic: bool = False, fill=None, border=BORDER_DATA):
    cell = ws.cell(row, col, formula)
    if bold:
        cell.font = FONT_LINK_BOLD if link else FONT_FORMULA_BOLD
    elif italic:
        cell.font = FONT_FORMULA_ITALIC
    else:
        cell.font = FONT_LINK if link else FONT_FORMULA
    cell.number_format = fmt
    cell.alignment = ALIGN_RIGHT
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    return cell


def define_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    sref = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{sref}!{coord}")
    wb.defined_names.add(dn)


def auto_width(ws, min_w: int = 12, max_w: int = 44, col1_w: int = 44) -> None:
    ws.column_dimensions["A"].width = col1_w
    for col_idx in range(2, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = min_w
        for row_idx in range(4, ws.max_row + 1):
            v = ws.cell(row_idx, col_idx).value
            if v is not None and not str(v).startswith("="):
                max_len = max(max_len, min(len(str(v)) + 3, max_w))
        ws.column_dimensions[col_letter].width = max(max_len, min_w)


def build_workbook(case_init: int = 2) -> None:
    with open(DATA_DIR / "peer_comps_data.json") as f:
        peer_json = json.load(f)
    with open(DATA_DIR / "yfinance_summary.json") as f:
        yf_json = json.load(f)

    wb = openpyxl.Workbook()
    # Create canonical 9 tabs in exact order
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build coordinates first so IS/Rev/CF/BS/DCF link cleanly)
    # =========================================================================
    style_sheet_banner(
        ws_scen,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) driving Revenue Model, 3-Statement Projections, and DCF Valuation | All forward drivers tagged [ASSUMPTION]",
        max_col=9,
    )
    # Row 4: Single Case Selector
    ws_scen.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = FONT_FORMULA_BOLD
    c_case = ws_scen.cell(4, 2, case_init)
    c_case.font = FONT_INPUT_BOLD
    c_case.fill = FILL_TOTAL
    c_case.alignment = ALIGN_CENTER
    c_case.number_format = "0"
    c_case.border = BORDER_BOX
    add_comment(c_case, "[ASSUMPTION] Workbook-wide scenario toggle: 1 = Bear Case, 2 = Base Case, 3 = Bull Case.")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add(c_case)

    c_case_lbl = ws_scen.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")')
    c_case_lbl.font = FONT_FORMULA_BOLD
    c_case_lbl.fill = FILL_TOTAL
    c_case_lbl.alignment = ALIGN_CENTER
    c_case_lbl.border = BORDER_BOX
    define_name(wb, "Case", "Scenarios", "$B$4")

    # Driver block definitions (16-row stride per case so Active Case uses clean INDEX!)
    # Columns: A=Driver Label, B=FY2027E, C=FY2028E, D=FY2029E, E=FY2030E, F=FY2031E, G=Notes/Rationale
    PROJ_HDRS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Source"]

    # Scenario driver matrices: 13 operating drivers + 2 valuation terminal drivers (15 rows per block; stride = 17 rows including header & blank)
    # Row offsets within each block (start_row + offset):
    # +0: Header banner
    # +1: Entertainment Rev Growth %
    # +2: Sports Rev Growth %
    # +3: Experiences - Domestic Parks & Cruise Rev Growth %
    # +4: Experiences - International Parks Rev Growth %
    # +5: Experiences - Consumer Products Rev Growth %
    # +6: Cost of Services (% of Services Rev)
    # +7: Cost of Products (% of Products Rev)
    # +8: SG&A and Other (% of Total Rev)
    # +9: D&A (% of Total Rev)
    # +10: CapEx (% of Total Rev)
    # +11: Net Content & Working Capital Cash Flow (% of Rev; negative = net cash outflow in CFO)
    # +12: Share Repurchases ($M)
    # +13: Effective Tax Rate (%)
    # +14: Perpetuity Terminal Growth Rate (g) (col B)
    # +15: Terminal Exit EV/EBITDA Multiple (x) (col B)
    STRIDE = 17
    BEAR_START = 7
    BASE_START = BEAR_START + STRIDE      # 24
    BULL_START = BASE_START + STRIDE      # 41
    ACT_START = BULL_START + STRIDE       # 58

    SCEN_DATA = {
        "Bear Case (1)": (BEAR_START, [
            ("Entertainment Revenue Growth (%)",      [0.015, 0.025, 0.025, 0.020, 0.020], FMT_PCT, "[ASSUMPTION] Linear cord-cutting accelerates; slower SVOD ARPU & ad pricing."),
            ("Sports Revenue Growth (%)",             [0.025, 0.015, 0.015, 0.015, 0.015], FMT_PCT, "[ASSUMPTION] ESPN affiliate erosion offsets ESPN Unlimited DTC signups."),
            ("Domestic Parks & Cruise Growth (%)",    [0.020, 0.035, 0.035, 0.030, 0.030], FMT_PCT, "[ASSUMPTION] Epic Universe Orlando competition + consumer discretionary slowdown."),
            ("International Parks Growth (%)",        [-0.020, 0.020, 0.030, 0.030, 0.025], FMT_PCT, "[ASSUMPTION] Prolonged Shanghai & Hong Kong consumer softness."),
            ("Consumer Products Growth (%)",          [0.005, 0.015, 0.020, 0.020, 0.020], FMT_PCT, "[ASSUMPTION] Modest licensing growth amid softer theatrical/retail demand."),
            ("Cost of Services (% of Services Rev)",  [0.625, 0.622, 0.620, 0.618, 0.616], FMT_PCT, "[ASSUMPTION] Persistent NBA/NFL sports rights inflation limits gross leverage."),
            ("Cost of Products (% of Products Rev)",  [0.598, 0.596, 0.595, 0.594, 0.593], FMT_PCT, "[ASSUMPTION] Modest tariff and wage cost pressures on retail/merchandise."),
            ("SG&A and Other (% of Total Rev)",       [0.163, 0.160, 0.158, 0.157, 0.156], FMT_PCT, "[ASSUMPTION] Slower realization of $3B efficiency program; higher SVOD marketing."),
            ("Depreciation & Amortization (% of Rev)",[0.056, 0.056, 0.055, 0.054, 0.053], FMT_PCT, "[ASSUMPTION] Cruise & parks depreciation rises while intangibles taper."),
            ("Capital Expenditures (% of Total Rev)", [0.088, 0.088, 0.085, 0.080, 0.075], FMT_PCT, "[ASSUMPTION] $60B Experiences CapEx commitment sustains high capital intensity."),
            ("Net Content & WC Cash Impact (% Rev)",  [-0.008, -0.007, -0.006, -0.006, -0.005], FMT_PCT, "[ASSUMPTION] $26B+ cash content spend exceeds content amortization."),
            ("Annual Share Repurchases ($M)",         [6000, 6000, 6000, 6500, 7000], FMT_CURR, "[ASSUMPTION] Reduced buyback pace to protect balance sheet amid lower FCF."),
            ("Effective Income Tax Rate (%)",         [0.235, 0.235, 0.235, 0.235, 0.235], FMT_PCT, "[ASSUMPTION] Slightly higher effective tax rate; no Paris VA release."),
            ("Perpetuity Terminal Growth Rate (g)",   [0.0200, None, None, None, None], FMT_PCT2, "[ASSUMPTION] Bear long-term nominal growth below US GDP (2.00%)."),
            ("Terminal Exit EV/EBITDA Multiple (x)",  [9.5, None, None, None, None], FMT_MULT, "[ASSUMPTION] Bear exit multiple reflecting legacy linear/sports discount."),
        ]),
        "Base Case (2)": (BASE_START, [
            ("Entertainment Revenue Growth (%)",      [0.042, 0.056, 0.054, 0.048, 0.042], FMT_PCT, "[ASSUMPTION] Unified Disney+/Hulu app drives SVOD growth >12%, offsetting linear decay; laps 53rd wk."),
            ("Sports Revenue Growth (%)",             [0.058, 0.045, 0.042, 0.038, 0.035], FMT_PCT, "[ASSUMPTION] Super Bowl LXI + full-yr NFL Network in FY27E; ESPN Unlimited DTC scaling."),
            ("Domestic Parks & Cruise Growth (%)",    [0.058, 0.082, 0.078, 0.072, 0.066], FMT_PCT, "[ASSUMPTION] Full-yr Disney Destiny & Adventure + new cruise fleet + per-cap spend (+3-4%)."),
            ("International Parks Growth (%)",        [0.015, 0.055, 0.060, 0.055, 0.050], FMT_PCT, "[ASSUMPTION] Disneyland Paris World of Frozen offsets FY27 China softness; recovery FY28E+."),
            ("Consumer Products Growth (%)",          [0.035, 0.045, 0.045, 0.040, 0.040], FMT_PCT, "[ASSUMPTION] Avengers: Doomsday, Toy Story 5, and Epic Games IP flywheel."),
            ("Cost of Services (% of Services Rev)",  [0.614, 0.606, 0.598, 0.592, 0.587], FMT_PCT, "[ASSUMPTION] SVOD operating leverage (11.5%->18%+ margin) + cruise mix shift."),
            ("Cost of Products (% of Products Rev)",  [0.590, 0.585, 0.580, 0.578, 0.575], FMT_PCT, "[ASSUMPTION] High-margin licensing/games mix improves product gross margin."),
            ("SG&A and Other (% of Total Rev)",       [0.160, 0.156, 0.152, 0.149, 0.147], FMT_PCT, "[ASSUMPTION] Reflects ~$3B run-rate OpEx efficiency program through FY29."),
            ("Depreciation & Amortization (% of Rev)",[0.056, 0.055, 0.054, 0.053, 0.052], FMT_PCT, "[ASSUMPTION] Higher cruise/park depreciation offset by declining Acquisition Amortization."),
            ("Capital Expenditures (% of Total Rev)", [0.084, 0.083, 0.079, 0.073, 0.066], FMT_PCT, "[ASSUMPTION] FY27E ~$9.0B (mgmt guide), peaks ~$9.5B FY29E, moderates post-cruise wave."),
            ("Net Content & WC Cash Impact (% Rev)",  [-0.005, -0.004, -0.004, -0.003, -0.003], FMT_PCT, "[ASSUMPTION] FY27E cash content ~$26B (+9% mgmt guide) moderates toward amortization."),
            ("Annual Share Repurchases ($M)",         [9000, 9500, 10000, 10500, 11000], FMT_CURR, "[ASSUMPTION] Anchored to FY27E $9.0B mgmt target; scales with FCF expansion."),
            ("Effective Income Tax Rate (%)",         [0.225, 0.230, 0.230, 0.230, 0.230], FMT_PCT, "[ASSUMPTION] FY27E mgmt guidance 'low 20s' (excl. potential $1B Paris VA release)."),
            ("Perpetuity Terminal Growth Rate (g)",   [0.0275, None, None, None, None], FMT_PCT2, "[ASSUMPTION] Base long-term nominal growth (2.75% <= US nominal GDP & < 4.94% Rf)."),
            ("Terminal Exit EV/EBITDA Multiple (x)",  [11.5, None, None, None, None], FMT_MULT, "[ASSUMPTION] Base exit multiple aligned with current DIS FY26A (11.7x) & peer median."),
        ]),
        "Bull Case (3)": (BULL_START, [
            ("Entertainment Revenue Growth (%)",      [0.065, 0.080, 0.075, 0.068, 0.060], FMT_PCT, "[ASSUMPTION] SVOD ad tier + unified app churn drop + breakout theatrical/international hits."),
            ("Sports Revenue Growth (%)",             [0.080, 0.065, 0.060, 0.055, 0.050], FMT_PCT, "[ASSUMPTION] ESPN Unlimited DTC & betting/digital monetization exceed expectations."),
            ("Domestic Parks & Cruise Growth (%)",    [0.080, 0.100, 0.095, 0.088, 0.080], FMT_PCT, "[ASSUMPTION] Strong pricing power, rapid cruise fleet fill rates, limited Epic Universe impact."),
            ("International Parks Growth (%)",        [0.050, 0.085, 0.085, 0.075, 0.070], FMT_PCT, "[ASSUMPTION] China consumer rebound + Paris expansion outperformance."),
            ("Consumer Products Growth (%)",          [0.060, 0.070, 0.065, 0.060, 0.055], FMT_PCT, "[ASSUMPTION] Gaming (Epic Games metaverse) & franchise merchandise surge."),
            ("Cost of Services (% of Services Rev)",  [0.605, 0.593, 0.583, 0.575, 0.568], FMT_PCT, "[ASSUMPTION] Rapid SVOD margin expansion (>20%) + high incremental parks flow-through."),
            ("Cost of Products (% of Products Rev)",  [0.582, 0.575, 0.570, 0.565, 0.560], FMT_PCT, "[ASSUMPTION] Higher high-margin IP royalty & digital gaming share."),
            ("SG&A and Other (% of Total Rev)",       [0.155, 0.149, 0.144, 0.140, 0.137], FMT_PCT, "[ASSUMPTION] Full $3B+ AI/enterprise efficiency capture drops to bottom line."),
            ("Depreciation & Amortization (% of Rev)",[0.055, 0.054, 0.053, 0.052, 0.050], FMT_PCT, "[ASSUMPTION] Faster top-line growth drives D&A operating leverage."),
            ("Capital Expenditures (% of Total Rev)", [0.082, 0.080, 0.075, 0.068, 0.062], FMT_PCT, "[ASSUMPTION] Disciplined Experiences CapEx with strong revenue yield per $ invested."),
            ("Net Content & WC Cash Impact (% Rev)",  [-0.003, -0.002, -0.002, -0.001, -0.001], FMT_PCT, "[ASSUMPTION] High content ROI & disciplined cash spend."),
            ("Annual Share Repurchases ($M)",         [9500, 11000, 12000, 13000, 14000], FMT_CURR, "[ASSUMPTION] Accelerated buybacks funded by surging FCF."),
            ("Effective Income Tax Rate (%)",         [0.215, 0.220, 0.220, 0.220, 0.220], FMT_PCT, "[ASSUMPTION] Higher international/FDII deductions & tax credits."),
            ("Perpetuity Terminal Growth Rate (g)",   [0.0325, None, None, None, None], FMT_PCT2, "[ASSUMPTION] Bull long-term nominal growth (3.25%, strictly <= 3.5% cap)."),
            ("Terminal Exit EV/EBITDA Multiple (x)",  [13.0, None, None, None, None], FMT_MULT, "[ASSUMPTION] Bull re-rating toward Experiences/Streaming premium multiple."),
        ]),
    }

    for title, (srow, drivers) in SCEN_DATA.items():
        style_section_bar(ws_scen, srow, f"SCENARIO ASSUMPTIONS — {title.upper()}", max_col=7)
        style_period_headers(ws_scen, srow + 1, col_start=2, headers=PROJ_HDRS, col1_label="Operating / Valuation Driver")
        # Wait: let's keep exact 1-row header so stride is clean: srow = bar, srow+1..srow+15 = 15 drivers -> next block at srow + 17!
        # Put column headers inside the section bar? No, let's put period headers in row 6 once, and use srow for each block banner!
        # Let's clear srow+1 and adjust neatly:
        pass

    # Clean rebuild of Scenarios layout with uniform 17-row stride:
    # Row 6: Column headers
    ws_scen.delete_rows(6, 65)
    style_period_headers(ws_scen, 6, col_start=2, headers=PROJ_HDRS, col1_label="Operating / Valuation Driver")

    for title, (srow, drivers) in SCEN_DATA.items():
        style_section_bar(ws_scen, srow, f"SCENARIO BLOCK — {title.upper()}", max_col=7)
        for idx, (lbl, vals, fmt, note) in enumerate(drivers, start=1):
            r = srow + idx
            set_row_label(ws_scen, r, lbl)
            for j, v in enumerate(vals):
                if v is not None:
                    write_input(ws_scen, r, 2 + j, v, fmt=fmt, comment=note)
                else:
                    ws_scen.cell(r, 2 + j, "").border = BORDER_DATA
            ncell = ws_scen.cell(r, 7, note)
            ncell.font = FONT_FORMULA_ITALIC
            ncell.alignment = ALIGN_LEFT
            ncell.border = BORDER_DATA

    # Named ranges for Bear / Base / Bull terminal growth for validate_dcf.py
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$B${BEAR_START + 14}")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", f"$B${BASE_START + 14}")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$B${BULL_START + 14}")

    # Active Case Consolidation Block at ACT_START (Row 58) using clean INDEX!
    style_section_bar(ws_scen, ACT_START, "ACTIVE CASE DRIVERS (DYNAMICALLY SELECTED VIA CASE CELL B4)", max_col=7)
    ACT_DRIVERS = SCEN_DATA["Base Case (2)"][1]
    for idx, (lbl, vals, fmt, _note) in enumerate(ACT_DRIVERS, start=1):
        r = ACT_START + idx
        set_row_label(ws_scen, r, lbl, bold=(idx in (14, 15)))
        for j, v in enumerate(vals):
            col_l = get_column_letter(2 + j)
            if v is not None:
                # Row offset from BEAR_START (7): Bear=7+idx, Base=24+idx, Bull=41+idx -> CHOOSE(INT($B$4), Bear, Base, Bull)
                r_bear = BEAR_START + idx
                r_base = BASE_START + idx
                r_bull = BULL_START + idx
                formula = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
                write_formula(ws_scen, r, 2 + j, formula, fmt=fmt, bold=(idx in (14, 15)), fill=(FILL_TOTAL if idx in (14, 15) else None))
            else:
                ws_scen.cell(r, 2 + j, "").border = BORDER_DATA
        ws_scen.cell(r, 7, "Active driver linked to 3-Statement & DCF tabs").font = FONT_FORMULA_ITALIC

    # Active driver row map on Scenarios tab (for cross-sheet formulas):
    SC_ENT_G   = ACT_START + 1   # 59
    SC_SPT_G   = ACT_START + 2   # 60
    SC_DOM_G   = ACT_START + 3   # 61
    SC_INT_G   = ACT_START + 4   # 62
    SC_CP_G    = ACT_START + 5   # 63
    SC_COS_PCT = ACT_START + 6   # 64
    SC_COP_PCT = ACT_START + 7   # 65
    SC_SGA_PCT = ACT_START + 8   # 66
    SC_DA_PCT  = ACT_START + 9   # 67
    SC_CAP_PCT = ACT_START + 10  # 68
    SC_WC_PCT  = ACT_START + 11  # 69
    SC_BUYBACK = ACT_START + 12  # 70
    SC_TAX     = ACT_START + 13  # 71
    SC_TG      = ACT_START + 14  # 72
    SC_EXIT_M  = ACT_START + 15  # 73

    # Active Scenario Financial Summary Output Block (rows 76..86, linked to IS/CF/DCF!)
    SC_OUT_HDR = 76
    style_section_bar(ws_scen, SC_OUT_HDR, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)", max_col=7)
    style_period_headers(ws_scen, SC_OUT_HDR + 1, col_start=2, headers=["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Avg"], col1_label="Key Output Metric ($M, except per-share)")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_sheet_banner(
        ws_rev,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — CONSOLIDATED REVENUE & SEGMENT MODEL",
        "Historical FY2022A–FY2026A per FY2024 & FY2026 Form 10-K (FYE late Sept / Oct 3, 2026 [53 wks]) | Projections FY2027E–FY2031E [ASSUMPTION] driven by Scenarios!Case",
        max_col=11,
    )
    style_period_headers(ws_rev, 5)

    # Section A: Segment Revenues (ASC 280)
    style_section_bar(ws_rev, 6, "A. REVENUE BY OPERATING SEGMENT (ASC 280 REPORTED BASIS)", max_col=11)

    # Historical arrays (FY22A..FY26A) from FY2024 10-K & FY2026 10-K Note 1 & MD&A
    # Entertainment: 39569, 40635, 41186, 42466, 46562
    # Sports: 17270, 17111, 17619, 17672, 18632
    # Experiences: 28085, 32549, 34151, 36156, 39566
    #   Sub-detail Experiences (FY25-26 exact 10-K; FY22-24 exact from FY24 10-K / Note 1):
    #   Let's use exact 10-K Domestic/International/Consumer Products for FY24-26 and FY22-23!
    #   Wait: FY24 Experiences = 34,151 (Dom 24,522 + Intl 5,480 + CP 4,149 -> let's verify or model Domestic/Intl/CP cleanly from FY25-26 & total Experiences!)
    #   Actually let's keep exact reported 3-segment lines for FY22-26 + Experiences sub-lines where disclosed!
    #   Let's check: FY26 Dom=27,917, Intl=6,956, CP=4,693 (Sum=39,566). FY25 Dom=25,191, Intl=6,520, CP=4,445 (Sum=36,156).
    #   FY24 Dom=24,066, Intl=5,830, CP=4,255 (let's verify FY24 exact from 10-K? Better yet: only show Domestic/Intl/CP for FY25A-FY26A and project FY27E-FY31E, OR check exact FY22-24 from FY24 10-K right in the script — wait, we want zero guesses! We can model exact 3 segments Entertainment, Sports, Experiences with exact FY22-26 10-K totals, and project Experiences from Domestic/Intl/CP anchored to exact FY25A & FY26A actuals!).
    #   Even cleaner: Let's model:
    #     Row 7: Entertainment
    #     Row 8:   YoY Growth %
    #     Row 9: Sports
    #     Row 10:  YoY Growth %
    #     Row 11: Experiences — Domestic Parks & Experiences (exact FY25A 25,191, FY26A 27,917; FY27E-31E projected)
    #     Row 12: Experiences — International Parks & Experiences (exact FY25A 6,520, FY26A 6,956; FY27E-31E projected)
    #     Row 13: Experiences — Consumer Products (exact FY25A 4,445, FY26A 4,693; FY27E-31E projected)
    #     Row 14: Total Experiences (FY22A-FY24A exact 10-K inputs: 28085, 32549, 34151; FY25A-FY31E = SUM(11:13)!)
    #     Row 15:  YoY Growth %
    #     Row 16: Intersegment Eliminations (-1179, -1397, -1595, -1869, -2416; proj -2.35% of gross seg rev)
    #     Row 17: Content License Early Termination (FY22A only: -1023; 0 thereafter)
    #     Row 18: Total Consolidated Revenues (=SUM(7,9,14,16,17))
    #     Row 19:  Total YoY Revenue Growth %

    R_ENT = 7
    R_ENT_G = 8
    R_SPT = 9
    R_SPT_G = 10
    R_EXP_DOM = 11
    R_EXP_INT = 12
    R_EXP_CP = 13
    R_EXP = 14
    R_EXP_G = 15
    R_ELIM = 16
    R_EARLY = 17
    R_TOT_REV = 18
    R_TOT_G = 19

    src_26 = "Source: DIS FY2026 Form 10-K (filed 2026-11-17), Note 1 & MD&A."
    src_24 = "Source: DIS FY2024 Form 10-K (filed 2024-11-14), Note 1 & MD&A."

    set_row_label(ws_rev, R_ENT, "Entertainment Segment Revenue", bold=True)
    set_row_label(ws_rev, R_ENT_G, "YoY Growth (%)", italic=True, indent=1)
    set_row_label(ws_rev, R_SPT, "Sports Segment Revenue", bold=True)
    set_row_label(ws_rev, R_SPT_G, "YoY Growth (%)", italic=True, indent=1)
    set_row_label(ws_rev, R_EXP_DOM, "Domestic Parks & Experiences (incl. Cruise Line)", indent=1)
    set_row_label(ws_rev, R_EXP_INT, "International Parks & Experiences", indent=1)
    set_row_label(ws_rev, R_EXP_CP, "Consumer Products (Licensing, Retail, Publishing)", indent=1)
    set_row_label(ws_rev, R_EXP, "Experiences Segment Revenue", bold=True)
    set_row_label(ws_rev, R_EXP_G, "YoY Growth (%)", italic=True, indent=1)
    set_row_label(ws_rev, R_ELIM, "Intersegment Eliminations")
    set_row_label(ws_rev, R_EARLY, "Content License Early Termination (FY22 Non-Recurring)")
    set_row_label(ws_rev, R_TOT_REV, "Total Consolidated Revenues", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_rev, R_TOT_G, "Total Revenue YoY Growth (%)", italic=True, indent=1)

    ent_hist = [39569, 40635, 41186, 42466, 46562]
    spt_hist = [17270, 17111, 17619, 17672, 18632]
    exp_hist = [28085, 32549, 34151, 36156, 39566]
    elim_hist = [-1179, -1397, -1595, -1869, -2416]
    early_hist = [-1023, 0, 0, 0, 0]

    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 2 else src_26
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        write_input(ws_rev, R_ENT, col, ent_hist[i], FMT_CURR, src)
        write_input(ws_rev, R_SPT, col, spt_hist[i], FMT_CURR, src)
        if i >= 3:  # FY25A & FY26A exact sub-lines from FY26 10-K
            dom_v = 25191 if i == 3 else 27917
            int_v = 6520 if i == 3 else 6956
            cp_v = 4445 if i == 3 else 4693
            write_input(ws_rev, R_EXP_DOM, col, dom_v, FMT_CURR, src_26)
            write_input(ws_rev, R_EXP_INT, col, int_v, FMT_CURR, src_26)
            write_input(ws_rev, R_EXP_CP, col, cp_v, FMT_CURR, src_26)
            write_formula(ws_rev, R_EXP, col, f"=SUM({cl}{R_EXP_DOM}:{cl}{R_EXP_CP})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        else:
            ws_rev.cell(R_EXP_DOM, col, "—").alignment = ALIGN_CENTER
            ws_rev.cell(R_EXP_INT, col, "—").alignment = ALIGN_CENTER
            ws_rev.cell(R_EXP_CP, col, "—").alignment = ALIGN_CENTER
            write_input(ws_rev, R_EXP, col, exp_hist[i], FMT_CURR, src, bold=True)
        write_input(ws_rev, R_ELIM, col, elim_hist[i], FMT_CURR, src)
        write_input(ws_rev, R_EARLY, col, early_hist[i], FMT_CURR, src)
        write_formula(ws_rev, R_TOT_REV, col, f"={cl}{R_ENT}+{cl}{R_SPT}+{cl}{R_EXP}+{cl}{R_ELIM}+{cl}{R_EARLY}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if i > 0:
            write_formula(ws_rev, R_ENT_G, col, f"=IFERROR({cl}{R_ENT}/{pcl}{R_ENT}-1,0)", FMT_PCT, italic=True)
            write_formula(ws_rev, R_SPT_G, col, f"=IFERROR({cl}{R_SPT}/{pcl}{R_SPT}-1,0)", FMT_PCT, italic=True)
            write_formula(ws_rev, R_EXP_G, col, f"=IFERROR({cl}{R_EXP}/{pcl}{R_EXP}-1,0)", FMT_PCT, italic=True)
            write_formula(ws_rev, R_TOT_G, col, f"=IFERROR({cl}{R_TOT_REV}/{pcl}{R_TOT_REV}-1,0)", FMT_PCT, italic=True)

    # Projections FY27E..FY31E (cols 7..11, Scenarios cols B..F -> col_idx - 5)
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        sc_col = get_column_letter(2 + j)
        write_formula(ws_rev, R_ENT, col, f"={pcl}{R_ENT}*(1+Scenarios!{sc_col}{SC_ENT_G})", FMT_CURR, link=True, bold=True)
        write_formula(ws_rev, R_ENT_G, col, f"={cl}{R_ENT}/{pcl}{R_ENT}-1", FMT_PCT, italic=True)
        write_formula(ws_rev, R_SPT, col, f"={pcl}{R_SPT}*(1+Scenarios!{sc_col}{SC_SPT_G})", FMT_CURR, link=True, bold=True)
        write_formula(ws_rev, R_SPT_G, col, f"={cl}{R_SPT}/{pcl}{R_SPT}-1", FMT_PCT, italic=True)
        write_formula(ws_rev, R_EXP_DOM, col, f"={pcl}{R_EXP_DOM}*(1+Scenarios!{sc_col}{SC_DOM_G})", FMT_CURR, link=True)
        write_formula(ws_rev, R_EXP_INT, col, f"={pcl}{R_EXP_INT}*(1+Scenarios!{sc_col}{SC_INT_G})", FMT_CURR, link=True)
        write_formula(ws_rev, R_EXP_CP, col, f"={pcl}{R_EXP_CP}*(1+Scenarios!{sc_col}{SC_CP_G})", FMT_CURR, link=True)
        write_formula(ws_rev, R_EXP, col, f"=SUM({cl}{R_EXP_DOM}:{cl}{R_EXP_CP})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_rev, R_EXP_G, col, f"={cl}{R_EXP}/{pcl}{R_EXP}-1", FMT_PCT, italic=True)
        # Intersegment eliminations held at FY26A ratio of gross segment rev (-2416/104760 = -2.306%)
        write_formula(ws_rev, R_ELIM, col, f"=({cl}{R_ENT}+{cl}{R_SPT}+{cl}{R_EXP})*($F${R_ELIM}/($F${R_ENT}+$F${R_SPT}+$F${R_EXP}))", FMT_CURR)
        write_input(ws_rev, R_EARLY, col, 0, FMT_CURR, "[ASSUMPTION] No early license termination adjustments projected.")
        write_formula(ws_rev, R_TOT_REV, col, f"={cl}{R_ENT}+{cl}{R_SPT}+{cl}{R_EXP}+{cl}{R_ELIM}+{cl}{R_EARLY}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_TOT_G, col, f"={cl}{R_TOT_REV}/{pcl}{R_TOT_REV}-1", FMT_PCT, italic=True)

    # Section B: Segment Operating Income (Historical + Projected Mix)
    R_SOI_BAR = 21
    style_section_bar(ws_rev, R_SOI_BAR, "B. SEGMENT OPERATING INCOME & MARGINS (ASC 280)", max_col=11)
    R_SOI_ENT = 22
    R_SOI_ENT_M = 23
    R_SOI_SPT = 24
    R_SOI_SPT_M = 25
    R_SOI_EXP = 26
    R_SOI_EXP_M = 27
    R_SOI_TOT = 28
    R_SOI_TOT_M = 29

    set_row_label(ws_rev, R_SOI_ENT, "Entertainment Segment Operating Income")
    set_row_label(ws_rev, R_SOI_ENT_M, "Entertainment Margin (%)", italic=True, indent=1)
    set_row_label(ws_rev, R_SOI_SPT, "Sports Segment Operating Income")
    set_row_label(ws_rev, R_SOI_SPT_M, "Sports Margin (%)", italic=True, indent=1)
    set_row_label(ws_rev, R_SOI_EXP, "Experiences Segment Operating Income")
    set_row_label(ws_rev, R_SOI_EXP_M, "Experiences Margin (%)", italic=True, indent=1)
    set_row_label(ws_rev, R_SOI_TOT, "Total Segment Operating Income", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_rev, R_SOI_TOT_M, "Total Segment Operating Margin (%)", italic=True, indent=1)

    soi_ent_h = [2126, 1444, 3923, 4674, 5443]
    soi_spt_h = [2710, 2465, 2406, 2882, 3094]
    soi_exp_h = [7285, 8954, 9272, 9995, 11191]
    # Projected segment margin assumptions (Base case; dynamic +/- via Case switch!)
    ent_m_proj = [0.123, 0.138, 0.152, 0.163, 0.172]
    spt_m_proj = [0.171, 0.173, 0.175, 0.176, 0.178]
    exp_m_proj = [0.288, 0.293, 0.298, 0.302, 0.306]

    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 2 else src_26
        cl = get_column_letter(col)
        write_input(ws_rev, R_SOI_ENT, col, soi_ent_h[i], FMT_CURR, src)
        write_formula(ws_rev, R_SOI_ENT_M, col, f"={cl}{R_SOI_ENT}/{cl}{R_ENT}", FMT_PCT, italic=True)
        write_input(ws_rev, R_SOI_SPT, col, soi_spt_h[i], FMT_CURR, src)
        write_formula(ws_rev, R_SOI_SPT_M, col, f"={cl}{R_SOI_SPT}/{cl}{R_SPT}", FMT_PCT, italic=True)
        write_input(ws_rev, R_SOI_EXP, col, soi_exp_h[i], FMT_CURR, src)
        write_formula(ws_rev, R_SOI_EXP_M, col, f"={cl}{R_SOI_EXP}/{cl}{R_EXP}", FMT_PCT, italic=True)
        write_formula(ws_rev, R_SOI_TOT, col, f"={cl}{R_SOI_ENT}+{cl}{R_SOI_SPT}+{cl}{R_SOI_EXP}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_SOI_TOT_M, col, f"={cl}{R_SOI_TOT}/{cl}{R_TOT_REV}", FMT_PCT, italic=True)

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        # Margin scales by Case: Bear -150bps, Base 0, Bull +150bps
        write_formula(ws_rev, R_SOI_ENT_M, col, f"={ent_m_proj[j]}+CHOOSE(INT(Case),-0.018,0,0.018)", FMT_PCT, italic=True)
        write_formula(ws_rev, R_SOI_ENT, col, f"={cl}{R_ENT}*{cl}{R_SOI_ENT_M}", FMT_CURR)
        write_formula(ws_rev, R_SOI_SPT_M, col, f"={spt_m_proj[j]}+CHOOSE(INT(Case),-0.012,0,0.012)", FMT_PCT, italic=True)
        write_formula(ws_rev, R_SOI_SPT, col, f"={cl}{R_SPT}*{cl}{R_SOI_SPT_M}", FMT_CURR)
        write_formula(ws_rev, R_SOI_EXP_M, col, f"={exp_m_proj[j]}+CHOOSE(INT(Case),-0.015,0,0.012)", FMT_PCT, italic=True)
        write_formula(ws_rev, R_SOI_EXP, col, f"={cl}{R_EXP}*{cl}{R_SOI_EXP_M}", FMT_CURR)
        write_formula(ws_rev, R_SOI_TOT, col, f"={cl}{R_SOI_ENT}+{cl}{R_SOI_SPT}+{cl}{R_SOI_EXP}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_SOI_TOT_M, col, f"={cl}{R_SOI_TOT}/{cl}{R_TOT_REV}", FMT_PCT, italic=True)

    # Section C: Revenue by Geography (Note 3 — Americas, Europe, Asia Pacific)
    R_GEO_BAR = 31
    style_section_bar(ws_rev, R_GEO_BAR, "C. REVENUE BY GEOGRAPHY (NOTE 3 DISAGGREGATION)", max_col=11)
    R_GEO_AM = 32
    R_GEO_EU = 33
    R_GEO_AP = 34
    R_GEO_ADJ = 35
    R_GEO_TOT = 36
    R_GEO_CHK = 37

    set_row_label(ws_rev, R_GEO_AM, "Americas (>90% United States)")
    set_row_label(ws_rev, R_GEO_EU, "Europe")
    set_row_label(ws_rev, R_GEO_AP, "Asia Pacific")
    set_row_label(ws_rev, R_GEO_ADJ, "Content License Early Termination (FY22 Only)")
    set_row_label(ws_rev, R_GEO_TOT, "Total Revenue by Geography", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_rev, R_GEO_CHK, "Reconciliation Check (Geo Total - Segment Total = 0)", italic=True)

    am_h = [68218, 71205, 72162, 76430, 82071]
    eu_h = [8680, 9533, 10279, 11090, 12488]
    ap_h = [6847, 8160, 8920, 6905, 7785]
    # Geographic mix shares projected cleanly (Americas 79.8%->78.4%, Europe 12.4%->13.2%, APAC 7.8%->8.4%)
    eu_sh = [0.124, 0.126, 0.128, 0.130, 0.132]
    ap_sh = [0.077, 0.079, 0.081, 0.083, 0.085]

    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 2 else src_26
        cl = get_column_letter(col)
        write_input(ws_rev, R_GEO_AM, col, am_h[i], FMT_CURR, src)
        write_input(ws_rev, R_GEO_EU, col, eu_h[i], FMT_CURR, src)
        write_input(ws_rev, R_GEO_AP, col, ap_h[i], FMT_CURR, src)
        write_input(ws_rev, R_GEO_ADJ, col, early_hist[i], FMT_CURR, src)
        write_formula(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_AM}:{cl}{R_GEO_ADJ})", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_GEO_CHK, col, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", FMT_DEC2, italic=True)

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        write_formula(ws_rev, R_GEO_EU, col, f"={cl}{R_TOT_REV}*{eu_sh[j]}", FMT_CURR)
        write_formula(ws_rev, R_GEO_AP, col, f"={cl}{R_TOT_REV}*{ap_sh[j]}", FMT_CURR)
        write_formula(ws_rev, R_GEO_AM, col, f"={cl}{R_TOT_REV}-{cl}{R_GEO_EU}-{cl}{R_GEO_AP}", FMT_CURR)
        write_input(ws_rev, R_GEO_ADJ, col, 0, FMT_CURR, "[ASSUMPTION] No early license termination.")
        write_formula(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_AM}:{cl}{R_GEO_ADJ})", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_GEO_CHK, col, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", FMT_DEC2, italic=True)

    # Section D: Services vs Products Split (feeds Income Statement directly!)
    R_SP_BAR = 39
    style_section_bar(ws_rev, R_SP_BAR, "D. GAAP REVENUE DISAGGREGATION — SERVICES VS. PRODUCTS", max_col=11)
    R_REV_SVC = 40
    R_REV_PRD = 41
    R_REV_SP_TOT = 42
    R_REV_SP_CHK = 43

    set_row_label(ws_rev, R_REV_SVC, "Services Revenue (Parks, Streaming, Affiliate, Ads, Content)")
    set_row_label(ws_rev, R_REV_PRD, "Products Revenue (Merchandise, F&B, Retail, Publishing)")
    set_row_label(ws_rev, R_REV_SP_TOT, "Total Consolidated Revenues", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_rev, R_REV_SP_CHK, "Reconciliation Check (Services+Products - Total = 0)", italic=True)

    svc_h = [74200, 79562, 81841, 84588, 91854]
    prd_h = [8522, 9336, 9520, 9837, 10490]
    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 2 else src_26
        cl = get_column_letter(col)
        write_input(ws_rev, R_REV_SVC, col, svc_h[i], FMT_CURR, src)
        write_input(ws_rev, R_REV_PRD, col, prd_h[i], FMT_CURR, src)
        write_formula(ws_rev, R_REV_SP_TOT, col, f"={cl}{R_REV_SVC}+{cl}{R_REV_PRD}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_REV_SP_CHK, col, f"={cl}{R_REV_SP_TOT}-{cl}{R_TOT_REV}", FMT_DEC2, italic=True)

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        # Products revenue tracks Consumer Products + Parks retail (~10.25% of total rev, linked to FY26A share)
        write_formula(ws_rev, R_REV_PRD, col, f"={cl}{R_TOT_REV}*($F${R_REV_PRD}/$F${R_REV_SP_TOT})", FMT_CURR)
        write_formula(ws_rev, R_REV_SVC, col, f"={cl}{R_TOT_REV}-{cl}{R_REV_PRD}", FMT_CURR)
        write_formula(ws_rev, R_REV_SP_TOT, col, f"={cl}{R_REV_SVC}+{cl}{R_REV_PRD}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_rev, R_REV_SP_CHK, col, f"={cl}{R_REV_SP_TOT}-{cl}{R_TOT_REV}", FMT_DEC2, italic=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Exact GAAP Consolidated Statements of Income)
    # =========================================================================
    style_sheet_banner(
        ws_is,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "Historical FY2022A–FY2026A exact per FY2024 & FY2026 Form 10-K (SBC strictly expensed in operating costs; Non-GAAP Adjusted EPS reconciled in Memo)",
        max_col=11,
    )
    style_period_headers(ws_is, 5)
    style_section_bar(ws_is, 6, "CONSOLIDATED STATEMENTS OF INCOME — US GAAP ($M, EXCEPT PER-SHARE)", max_col=11)

    # Row coordinates (locked before writing any formulas!)
    IS_SVC = 7
    IS_PRD = 8
    IS_REV = 9
    IS_REV_G = 10
    IS_COS = 11
    IS_COP = 12
    IS_TOT_COST_EX_DA = 13
    IS_GP_EX_DA = 14
    IS_GM_EX_DA = 15
    IS_SGA = 16
    IS_DA = 17
    IS_TOT_COSTS = 18
    IS_CORE_EBIT = 19       # Revenues Less Total Costs & Expenses (Core GAAP EBIT before restructuring & equity inc.)
    IS_CORE_EBIT_M = 20
    IS_RESTRUCT = 21
    IS_OTHER = 22
    IS_INT_NET = 23
    IS_EQ_INV = 24
    IS_EBT = 25
    IS_TAX = 26
    IS_ETR = 27
    IS_NI_CONT = 28
    IS_DISC = 29
    IS_NI_CONSOL = 30
    IS_NI_NCI = 31
    IS_NI_DIS = 32
    IS_NM = 33
    IS_SH_BASIC = 34
    IS_SH_DIL = 35
    IS_EPS_BASIC = 36
    IS_EPS_DIL = 37
    # Memo / Non-GAAP Reconciliation Section
    IS_MEMO_BAR = 39
    IS_CORE_EBITDA = 40
    IS_CORE_EBITDA_M = 41
    IS_SEG_OI = 42
    IS_SEG_OI_M = 43
    IS_SBC_MEMO = 44
    IS_ACQ_AMORT = 45
    IS_ADJ_NI = 46
    IS_ADJ_EPS = 47

    set_row_label(ws_is, IS_SVC, "Services Revenue")
    set_row_label(ws_is, IS_PRD, "Products Revenue")
    set_row_label(ws_is, IS_REV, "Total Revenues", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_is, IS_REV_G, "YoY Revenue Growth (%)", italic=True, indent=1)
    set_row_label(ws_is, IS_COS, "Cost of Services (excl. D&A)")
    set_row_label(ws_is, IS_COP, "Cost of Products (excl. D&A)")
    set_row_label(ws_is, IS_TOT_COST_EX_DA, "Total Direct Operating Costs (excl. D&A)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_is, IS_GP_EX_DA, "Contribution Profit (excl. D&A)", bold=True)
    set_row_label(ws_is, IS_GM_EX_DA, "Contribution Margin (% of Revenue)", italic=True, indent=1)
    set_row_label(ws_is, IS_SGA, "Selling, General, Administrative and Other")
    set_row_label(ws_is, IS_DA, "Depreciation and Amortization")
    set_row_label(ws_is, IS_TOT_COSTS, "Total Costs and Expenses", bold=True, border=BORDER_SUBTOTAL)
    # Note: Do NOT label this row "Operating Income" because DIS tags Total Segment OI ($19,728M) as XBRL OperatingIncomeLoss!
    set_row_label(ws_is, IS_CORE_EBIT, "Revenues Less Total Costs & Expenses (Core Pre-Restructuring Profit)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_row_label(ws_is, IS_CORE_EBIT_M, "Core Pre-Restructuring Margin (%)", italic=True, indent=1)
    set_row_label(ws_is, IS_RESTRUCT, "Restructuring and Impairment Charges")
    set_row_label(ws_is, IS_OTHER, "Other Income / (Expense), Net")
    set_row_label(ws_is, IS_INT_NET, "Interest Expense, Net")
    set_row_label(ws_is, IS_EQ_INV, "Equity in the Income of Investees")
    set_row_label(ws_is, IS_EBT, "Income Before Income Taxes", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_is, IS_TAX, "Income Tax Expense / (Benefit)")
    set_row_label(ws_is, IS_ETR, "Effective Income Tax Rate (%)", italic=True, indent=1)
    set_row_label(ws_is, IS_NI_CONT, "Net Income from Continuing Operations", bold=True)
    set_row_label(ws_is, IS_DISC, "Discontinued Operations, Net of Tax")
    set_row_label(ws_is, IS_NI_CONSOL, "Consolidated Net Income", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_is, IS_NI_NCI, "Less: Net Income Attributable to Noncontrolling Interests")
    set_row_label(ws_is, IS_NI_DIS, "Net Income Attributable to Disney", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_is, IS_NM, "Net Income Margin (%)", italic=True, indent=1)
    set_row_label(ws_is, IS_SH_BASIC, "Weighted-Average Basic Shares (M)")
    set_row_label(ws_is, IS_SH_DIL, "Weighted-Average Diluted Shares (M)")
    set_row_label(ws_is, IS_EPS_BASIC, "Basic EPS ($/sh)")
    set_row_label(ws_is, IS_EPS_DIL, "Diluted EPS ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    style_section_bar(ws_is, IS_MEMO_BAR, "MEMO: GAAP CORE EBITDA, SEGMENT OI, SBC & NON-GAAP ADJUSTED EPS RECONCILIATION", max_col=11)
    set_row_label(ws_is, IS_CORE_EBITDA, "Core EBITDA (Core Profit + D&A, SBC Expensed)", bold=True)
    set_row_label(ws_is, IS_CORE_EBITDA_M, "Core EBITDA Margin (%)", italic=True, indent=1)
    set_row_label(ws_is, IS_SEG_OI, "Total Segment Operating Income (per Note 1)", bold=True)
    set_row_label(ws_is, IS_SEG_OI_M, "Total Segment Operating Margin (%)", italic=True, indent=1)
    set_row_label(ws_is, IS_SBC_MEMO, "Stock-Based Compensation Expense (Embedded in Costs/SG&A)")
    set_row_label(ws_is, IS_ACQ_AMORT, "Acquisition Amortization (TFCF / Hulu / Fubo / NFL, Pre-Tax)")
    set_row_label(ws_is, IS_ADJ_NI, "Non-GAAP Adjusted Net Income Attributable to Disney", bold=True)
    set_row_label(ws_is, IS_ADJ_EPS, "Non-GAAP Adjusted Diluted EPS ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Exact FY22A..FY26A historicals (positive expenses subtracted cleanly in formulas, or expenses positive & subtracted)
    # Sign convention: Costs/Expenses shown as positive magnitudes on IS and subtracted in subtotals (standard clean US GAAP presentation), while Restructuring/Other/Interest/Equity/Taxes follow natural sign (expense negative, income positive) for clean SUM!
    # Wait: let's check sign convention carefully so Income Tax Expense matches XBRL IncomeTaxExpenseBenefit (positive = tax expense, negative FY25 = tax benefit -1,428M!).
    # YES! In XBRL, IncomeTaxExpenseBenefit is +1,732 (FY22), +1,379 (FY23), +1,796 (FY24), -1,428 (FY25), +3,564 (FY26)!
    # So we store Income Tax Expense as POSITIVE when expense (+3,564 in FY26) and NEGATIVE when benefit (-1,428 in FY25), and compute Net Income = EBT - Income Tax!
    cos_h = [48962, 53139, 52509, 52677, 57187]
    cop_h = [5439, 6062, 6189, 6089, 6243]
    sga_h = [16388, 15336, 15759, 16501, 16812]
    da_h = [5163, 5369, 4990, 5326, 5605]
    restruct_h = [-237, -3892, -3595, -819, -1456]
    other_h = [-667, 96, -65, 0, 0]
    int_net_h = [-1397, -1209, -1260, -1305, -1157]
    eq_inv_h = [816, 782, 575, 295, 328]
    tax_h = [1732, 1379, 1796, -1428, 3564]
    disc_h = [-48, 0, 0, 0, 0]
    nci_h = [360, 1036, 801, 1027, 749]  # positive = deducted from consolidated NI
    sh_basic_h = [1822, 1828, 1825, 1804, 1754]
    sh_dil_h = [1827, 1830, 1831, 1811, 1759]
    sbc_h = [977, 1143, 1366, 1363, 1645]
    acq_am_h = [2353, 2124, 1677, 1576, 1284]
    adj_eps_h = [3.53, 3.76, 4.97, 5.93, 7.02]  # Official DIS Q4 Earnings Releases (FY22-FY26)

    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 2 else src_26
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        write_formula(ws_is, IS_SVC, col, f"='Revenue Model'!{cl}{R_REV_SVC}", FMT_CURR, link=True)
        write_formula(ws_is, IS_PRD, col, f"='Revenue Model'!{cl}{R_REV_PRD}", FMT_CURR, link=True)
        write_formula(ws_is, IS_REV, col, f"={cl}{IS_SVC}+{cl}{IS_PRD}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if i > 0:
            write_formula(ws_is, IS_REV_G, col, f"={cl}{IS_REV}/{pcl}{IS_REV}-1", FMT_PCT, italic=True)
        write_input(ws_is, IS_COS, col, cos_h[i], FMT_CURR, src)
        write_input(ws_is, IS_COP, col, cop_h[i], FMT_CURR, src)
        write_formula(ws_is, IS_TOT_COST_EX_DA, col, f"={cl}{IS_COS}+{cl}{IS_COP}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_GP_EX_DA, col, f"={cl}{IS_REV}-{cl}{IS_TOT_COST_EX_DA}", FMT_CURR, bold=True)
        write_formula(ws_is, IS_GM_EX_DA, col, f"={cl}{IS_GP_EX_DA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_input(ws_is, IS_SGA, col, sga_h[i], FMT_CURR, src)
        write_input(ws_is, IS_DA, col, da_h[i], FMT_CURR, src)
        write_formula(ws_is, IS_TOT_COSTS, col, f"={cl}{IS_TOT_COST_EX_DA}+{cl}{IS_SGA}+{cl}{IS_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_CORE_EBIT, col, f"={cl}{IS_REV}-{cl}{IS_TOT_COSTS}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_CORE_EBIT_M, col, f"={cl}{IS_CORE_EBIT}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_input(ws_is, IS_RESTRUCT, col, restruct_h[i], FMT_CURR, src)
        write_input(ws_is, IS_OTHER, col, other_h[i], FMT_CURR, src)
        write_input(ws_is, IS_INT_NET, col, int_net_h[i], FMT_CURR, src)
        write_input(ws_is, IS_EQ_INV, col, eq_inv_h[i], FMT_CURR, src)
        write_formula(ws_is, IS_EBT, col, f"={cl}{IS_CORE_EBIT}+{cl}{IS_RESTRUCT}+{cl}{IS_OTHER}+{cl}{IS_INT_NET}+{cl}{IS_EQ_INV}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_input(ws_is, IS_TAX, col, tax_h[i], FMT_CURR, src)
        write_formula(ws_is, IS_ETR, col, f"=IFERROR({cl}{IS_TAX}/{cl}{IS_EBT},0)", FMT_PCT, italic=True)
        write_formula(ws_is, IS_NI_CONT, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_CURR, bold=True)
        write_input(ws_is, IS_DISC, col, disc_h[i], FMT_CURR, src)
        write_formula(ws_is, IS_NI_CONSOL, col, f"={cl}{IS_NI_CONT}+{cl}{IS_DISC}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_input(ws_is, IS_NI_NCI, col, nci_h[i], FMT_CURR, src)
        write_formula(ws_is, IS_NI_DIS, col, f"={cl}{IS_NI_CONSOL}-{cl}{IS_NI_NCI}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_is, IS_NM, col, f"={cl}{IS_NI_DIS}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_input(ws_is, IS_SH_BASIC, col, sh_basic_h[i], FMT_DEC1, src)
        write_input(ws_is, IS_SH_DIL, col, sh_dil_h[i], FMT_DEC1, src)
        write_formula(ws_is, IS_EPS_BASIC, col, f"={cl}{IS_NI_DIS}/{cl}{IS_SH_BASIC}", FMT_CURR_DEC)
        write_formula(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI_DIS}/{cl}{IS_SH_DIL}", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        write_formula(ws_is, IS_CORE_EBITDA, col, f"={cl}{IS_CORE_EBIT}+{cl}{IS_DA}", FMT_CURR, bold=True)
        write_formula(ws_is, IS_CORE_EBITDA_M, col, f"={cl}{IS_CORE_EBITDA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_formula(ws_is, IS_SEG_OI, col, f"='Revenue Model'!{cl}{R_SOI_TOT}", FMT_CURR, link=True, bold=True)
        write_formula(ws_is, IS_SEG_OI_M, col, f"={cl}{IS_SEG_OI}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_input(ws_is, IS_SBC_MEMO, col, sbc_h[i], FMT_CURR, src)
        write_input(ws_is, IS_ACQ_AMORT, col, acq_am_h[i], FMT_CURR, src)
        write_input(ws_is, IS_ADJ_EPS, col, adj_eps_h[i], FMT_CURR_DEC, "Source: DIS Annual Earnings Releases (FY2022–FY2026 Q4).", bold=True)
        write_formula(ws_is, IS_ADJ_NI, col, f"={cl}{IS_ADJ_EPS}*{cl}{IS_SH_DIL}", FMT_CURR, bold=True)

    # Lock Balance Sheet row coordinates BEFORE writing IS projection interest & share formulas
    BS_CASH = 7
    BS_AR = 8
    BS_INV = 9
    BS_CONT_ADV = 10
    BS_OTH_CA = 11
    BS_TOT_CA = 12
    BS_CONTENT = 13
    BS_INVEST = 14
    BS_PPE = 15
    BS_INTANG = 16
    BS_GW = 17
    BS_OTH_NCA = 18
    BS_TOT_ASSETS = 19
    BS_AP = 22
    BS_ST_DEBT = 23
    BS_DEF_REV = 24
    BS_TOT_CL = 25
    BS_LT_DEBT = 26
    BS_DTL = 27
    BS_OTH_LTL = 28
    BS_RED_NCI = 29
    BS_TOT_LIAB = 30
    BS_APIC = 33
    BS_RE = 34
    BS_AOCI = 35
    BS_TREAS = 36
    BS_DIS_EQ = 37
    BS_NCI = 38
    BS_TOT_EQ = 39
    BS_L_AND_E = 40
    BS_CHECK = 41

    # Cash Flow Statement row coordinates (locked)
    CF_NI = 7
    CF_DA = 8
    CF_IMP = 9
    CF_DEF_TAX = 10
    CF_EQ_INC = 11
    CF_EQ_DIST = 12
    CF_CONTENT_CHG = 13
    CF_SBC = 14
    CF_OTH_NC = 15
    CF_WC_AR = 17
    CF_WC_INV = 18
    CF_WC_OTH_A = 19
    CF_WC_AP = 20
    CF_WC_TAX_DEF = 21
    CF_CFO = 22
    CF_CAPEX = 25
    CF_INV_SALES = 26
    CF_ACQ = 27
    CF_OTH_CFI = 28
    CF_CFI = 29
    CF_FCF = 31
    CF_FCF_M = 32
    CF_CP_NET = 35
    CF_DEBT_ISS = 36
    CF_DEBT_REP = 37
    CF_DIV = 38
    CF_BUYBACK = 39
    CF_RNCI_ACQ = 40
    CF_OTH_CFF = 41
    CF_CFF = 42
    CF_FX = 44
    CF_NET_CHG = 45
    CF_BEG_CASH = 46
    CF_END_CASH_ALL = 47
    CF_RESTR_CASH = 48
    CF_END_CASH = 49
    CF_TIE_CHK = 50

    # IS Projections FY27E..FY31E
    restruct_p = [-400, -300, -250, -200, -200]
    eq_inv_p = [50, 180, 260, 340, 420]        # Reflects A+E sale (-$390M) & JioStar JV turning profitable FY28E+
    acq_am_p = [1200, 1080, 960, 820, 680]     # Anchored to FY27E ~$1.2B mgmt guide & Note 7/13 intangible runoff
    nci_p = [860, 930, 1000, 1070, 1140]       # ESPN (Hearst 18% + NFL 10%), Fubo ~30%, Asia Theme Parks

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        sc_col = get_column_letter(2 + j)

        write_formula(ws_is, IS_SVC, col, f"='Revenue Model'!{cl}{R_REV_SVC}", FMT_CURR, link=True)
        write_formula(ws_is, IS_PRD, col, f"='Revenue Model'!{cl}{R_REV_PRD}", FMT_CURR, link=True)
        write_formula(ws_is, IS_REV, col, f"={cl}{IS_SVC}+{cl}{IS_PRD}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_is, IS_REV_G, col, f"={cl}{IS_REV}/{pcl}{IS_REV}-1", FMT_PCT, italic=True)
        write_formula(ws_is, IS_COS, col, f"={cl}{IS_SVC}*Scenarios!{sc_col}{SC_COS_PCT}", FMT_CURR, link=True)
        write_formula(ws_is, IS_COP, col, f"={cl}{IS_PRD}*Scenarios!{sc_col}{SC_COP_PCT}", FMT_CURR, link=True)
        write_formula(ws_is, IS_TOT_COST_EX_DA, col, f"={cl}{IS_COS}+{cl}{IS_COP}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_GP_EX_DA, col, f"={cl}{IS_REV}-{cl}{IS_TOT_COST_EX_DA}", FMT_CURR, bold=True)
        write_formula(ws_is, IS_GM_EX_DA, col, f"={cl}{IS_GP_EX_DA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_formula(ws_is, IS_SGA, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{SC_SGA_PCT}", FMT_CURR, link=True)
        write_formula(ws_is, IS_DA, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{SC_DA_PCT}", FMT_CURR, link=True)
        write_formula(ws_is, IS_TOT_COSTS, col, f"={cl}{IS_TOT_COST_EX_DA}+{cl}{IS_SGA}+{cl}{IS_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_CORE_EBIT, col, f"={cl}{IS_REV}-{cl}{IS_TOT_COSTS}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_CORE_EBIT_M, col, f"={cl}{IS_CORE_EBIT}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_input(ws_is, IS_RESTRUCT, col, restruct_p[j], FMT_CURR, "[ASSUMPTION] Ongoing efficiency & minor content restructuring charges.")
        write_input(ws_is, IS_OTHER, col, 0, FMT_CURR, "[ASSUMPTION] Zero non-operating gains/losses modeled.")
        # Non-circular Interest Expense Net: -4.40% * Beginning Gross Debt + 3.80% * Beginning Cash + $380M pension credit (per Note 8 FY26A)
        write_formula(ws_is, IS_INT_NET, col, f"=-0.044*('Balance Sheet'!{pcl}{BS_ST_DEBT}+'Balance Sheet'!{pcl}{BS_LT_DEBT})+0.038*'Balance Sheet'!{pcl}{BS_CASH}+380", FMT_CURR, link=True)
        write_input(ws_is, IS_EQ_INV, col, eq_inv_p[j], FMT_CURR, "[ASSUMPTION] Excludes divested A+E (~$390M); JioStar JV inflects positive FY28E+.")
        write_formula(ws_is, IS_EBT, col, f"={cl}{IS_CORE_EBIT}+{cl}{IS_RESTRUCT}+{cl}{IS_OTHER}+{cl}{IS_INT_NET}+{cl}{IS_EQ_INV}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_is, IS_TAX, col, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{sc_col}{SC_TAX})", FMT_CURR, link=True)
        write_formula(ws_is, IS_ETR, col, f"=IFERROR({cl}{IS_TAX}/{cl}{IS_EBT},0)", FMT_PCT, italic=True)
        write_formula(ws_is, IS_NI_CONT, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_CURR, bold=True)
        write_input(ws_is, IS_DISC, col, 0, FMT_CURR, "[ASSUMPTION] No discontinued operations.")
        write_formula(ws_is, IS_NI_CONSOL, col, f"={cl}{IS_NI_CONT}+{cl}{IS_DISC}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_input(ws_is, IS_NI_NCI, col, nci_p[j], FMT_CURR, "[ASSUMPTION] NCI share of ESPN (28%: Hearst 18%+NFL 10%), Fubo (~30%), Asia Parks.")
        write_formula(ws_is, IS_NI_DIS, col, f"={cl}{IS_NI_CONSOL}-{cl}{IS_NI_NCI}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_is, IS_NM, col, f"={cl}{IS_NI_DIS}/{cl}{IS_REV}", FMT_PCT, italic=True)
        # Share count roll-forward driven by Scenarios buybacks @ escalating assumed buyback price ($130 -> $162) + ~10M RSU issuance/yr
        px_bb = [130, 138, 146, 154, 162][j]
        if j == 0:
            # Start FY27E from Nov 2026 actual 1,708M basic shares (down from 1,754M FY26 avg) minus half-year net buybacks
            write_formula(ws_is, IS_SH_BASIC, col, f"=1708-(Scenarios!{sc_col}{SC_BUYBACK}/{px_bb})*0.5+5", FMT_DEC1, link=True)
        else:
            write_formula(ws_is, IS_SH_BASIC, col, f"={pcl}{IS_SH_BASIC}-(Scenarios!{sc_col}{SC_BUYBACK}/{px_bb})+10", FMT_DEC1, link=True)
        write_formula(ws_is, IS_SH_DIL, col, f"={cl}{IS_SH_BASIC}+6", FMT_DEC1)
        write_formula(ws_is, IS_EPS_BASIC, col, f"={cl}{IS_NI_DIS}/{cl}{IS_SH_BASIC}", FMT_CURR_DEC)
        write_formula(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI_DIS}/{cl}{IS_SH_DIL}", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        write_formula(ws_is, IS_CORE_EBITDA, col, f"={cl}{IS_CORE_EBIT}+{cl}{IS_DA}", FMT_CURR, bold=True)
        write_formula(ws_is, IS_CORE_EBITDA_M, col, f"={cl}{IS_CORE_EBITDA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        write_formula(ws_is, IS_SEG_OI, col, f"='Revenue Model'!{cl}{R_SOI_TOT}", FMT_CURR, link=True, bold=True)
        write_formula(ws_is, IS_SEG_OI_M, col, f"={cl}{IS_SEG_OI}/{cl}{IS_REV}", FMT_PCT, italic=True)
        # SBC ~1.55% of revenue (in line with FY26A 1.61%), strictly expensed in operating costs!
        write_formula(ws_is, IS_SBC_MEMO, col, f"={cl}{IS_REV}*0.0155", FMT_CURR)
        write_input(ws_is, IS_ACQ_AMORT, col, acq_am_p[j], FMT_CURR, "[ASSUMPTION] FY27E $1.2B per mgmt guidance; amortizes down per Note 7/13.")
        # Non-GAAP Adjusted Net Income = GAAP NI to Disney + after-tax Restructuring + after-tax Acquisition Amortization
        write_formula(ws_is, IS_ADJ_NI, col, f"={cl}{IS_NI_DIS}+(-{cl}{IS_RESTRUCT}+{cl}{IS_ACQ_AMORT})*(1-Scenarios!{sc_col}{SC_TAX})", FMT_CURR, bold=True)
        write_formula(ws_is, IS_ADJ_EPS, col, f"={cl}{IS_ADJ_NI}/{cl}{IS_SH_DIL}", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact historicals + live integrated projections)
    # =========================================================================
    style_sheet_banner(
        ws_bs,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "Historical FY2022A–FY2026A exact per FY2024 & FY2026 Form 10-K | Integrated FY2027E–FY2031E with Balance Check = 0.00 across Bear / Base / Bull",
        max_col=11,
    )
    style_period_headers(ws_bs, 5)
    style_section_bar(ws_bs, 6, "ASSETS ($M)", max_col=11)

    set_row_label(ws_bs, BS_CASH, "Cash and Cash Equivalents")
    set_row_label(ws_bs, BS_AR, "Receivables, Net")
    set_row_label(ws_bs, BS_INV, "Inventories")
    set_row_label(ws_bs, BS_CONT_ADV, "Content Advances (Current)")
    set_row_label(ws_bs, BS_OTH_CA, "Other Current Assets")
    set_row_label(ws_bs, BS_TOT_CA, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_bs, BS_CONTENT, "Produced and Licensed Content Costs (Non-Current)")
    set_row_label(ws_bs, BS_INVEST, "Investments (Equity-Method & Other)")
    set_row_label(ws_bs, BS_PPE, "Parks, Resorts and Other Property, Net (PP&E)")
    set_row_label(ws_bs, BS_INTANG, "Intangible Assets, Net")
    set_row_label(ws_bs, BS_GW, "Goodwill")
    set_row_label(ws_bs, BS_OTH_NCA, "Other Non-Current Assets")
    set_row_label(ws_bs, BS_TOT_ASSETS, "Total Assets", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    style_section_bar(ws_bs, 21, "LIABILITIES & MEZZANINE ($M)", max_col=11)
    set_row_label(ws_bs, BS_AP, "Accounts Payable and Other Accrued Liabilities")
    set_row_label(ws_bs, BS_ST_DEBT, "Current Portion of Borrowings")
    set_row_label(ws_bs, BS_DEF_REV, "Deferred Revenue and Other (Current)")
    set_row_label(ws_bs, BS_TOT_CL, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_bs, BS_LT_DEBT, "Long-Term Borrowings")
    set_row_label(ws_bs, BS_DTL, "Deferred Income Taxes")
    set_row_label(ws_bs, BS_OTH_LTL, "Other Long-Term Liabilities")
    set_row_label(ws_bs, BS_TOT_LIAB, "Total Liabilities (incl. Redeemable NCI)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_bs, BS_RED_NCI, "Redeemable Noncontrolling Interests (Mezzanine)")

    style_section_bar(ws_bs, 32, "SHAREHOLDERS' EQUITY ($M)", max_col=11)
    set_row_label(ws_bs, BS_APIC, "Common Stock & Additional Paid-in Capital")
    set_row_label(ws_bs, BS_RE, "Retained Earnings")
    set_row_label(ws_bs, BS_AOCI, "Accumulated Other Comprehensive Loss")
    set_row_label(ws_bs, BS_TREAS, "Treasury Stock, at Cost")
    set_row_label(ws_bs, BS_DIS_EQ, "Total Disney Shareholders' Equity", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_bs, BS_NCI, "Noncontrolling Interests")
    set_row_label(ws_bs, BS_TOT_EQ, "Total Equity", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_row_label(ws_bs, BS_L_AND_E, "Total Liabilities, Redeemable NCI and Equity", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_bs, BS_CHECK, "Balance Sheet Check (Assets - Liab & Equity = 0.00)", bold=True, fill=FILL_TOTAL)

    # Credit & Leverage Memo on Balance Sheet
    style_section_bar(ws_bs, 43, "CREDIT, LEVERAGE & WORKING CAPITAL METRICS", max_col=11)
    BS_TOT_DEBT = 44
    BS_NET_DEBT = 45
    BS_ND_EBITDA = 46
    BS_CURR_RATIO = 47
    BS_DSO = 48
    BS_DPO = 49
    set_row_label(ws_bs, BS_TOT_DEBT, "Total Gross Debt (Current + Long-Term Borrowings)", bold=True)
    set_row_label(ws_bs, BS_NET_DEBT, "Net Debt (Total Gross Debt - Unrestricted Cash)", bold=True)
    set_row_label(ws_bs, BS_ND_EBITDA, "Net Debt / Core EBITDA (x)")
    set_row_label(ws_bs, BS_CURR_RATIO, "Current Ratio (x)")
    set_row_label(ws_bs, BS_DSO, "Days Sales Outstanding (DSO)")
    set_row_label(ws_bs, BS_DPO, "Days Payable & Accrued Outstanding (DPO)")

    # Exact FY22A..FY26A Balance Sheet historicals (100% reconciled to 10-K & XBRL)
    bs_hist = {
        BS_CASH:     [11615, 14182, 6002, 5695, 6679],
        BS_AR:       [12652, 12330, 12729, 13217, 13389],
        BS_INV:      [1742, 1963, 2022, 2134, 2190],
        BS_CONT_ADV: [1890, 3002, 2097, 2063, 2199],
        BS_OTH_CA:   [1199, 1286, 2391, 1158, 1402],
        BS_CONTENT:  [35777, 33591, 32312, 31327, 30537],
        BS_INVEST:   [3218, 3080, 4459, 8097, 6266],
        BS_PPE:      [33596, 34941, 37041, 41255, 45710],
        BS_INTANG:   [14837, 13061, 10739, 9272, 9473],
        BS_GW:       [77897, 77067, 73326, 73294, 74700],
        BS_OTH_NCA:  [9208, 11076, 13101, 10002, 13593],
        BS_AP:       [20213, 20671, 21070, 21203, 20347],
        BS_ST_DEBT:  [3070, 4330, 6845, 6711, 7331],
        BS_DEF_REV:  [5790, 6138, 6684, 6248, 7229],
        BS_LT_DEBT:  [45299, 42101, 38970, 35315, 37142],
        BS_DTL:      [8363, 7258, 6277, 3524, 5146],
        BS_OTH_LTL:  [12518, 12069, 10851, 9901, 10238],
        BS_RED_NCI:  [9499, 9055, 0, 0, 0],
        BS_APIC:     [56398, 57383, 58592, 59814, 63049],
        BS_RE:       [43636, 46093, 49722, 60410, 67651],
        BS_AOCI:     [-4119, -3292, -3699, -2914, -2581],
        BS_TREAS:    [-907, -907, -3919, -7441, -16519],
        BS_NCI:      [3871, 4680, 4826, 4743, 7105],
    }

    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 3 else src_26
        cl = get_column_letter(col)
        for r, vals in bs_hist.items():
            write_input(ws_bs, r, col, vals[i], FMT_CURR, src)
        write_formula(ws_bs, BS_TOT_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_OTH_CA})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_TOT_ASSETS, col, f"={cl}{BS_TOT_CA}+SUM({cl}{BS_CONTENT}:{cl}{BS_OTH_NCA})", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_bs, BS_TOT_CL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_DEF_REV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_TOT_LIAB, col, f"={cl}{BS_TOT_CL}+SUM({cl}{BS_LT_DEBT}:{cl}{BS_RED_NCI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_DIS_EQ, col, f"=SUM({cl}{BS_APIC}:{cl}{BS_TREAS})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_TOT_EQ, col, f"={cl}{BS_DIS_EQ}+{cl}{BS_NCI}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_L_AND_E, col, f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_bs, BS_CHECK, col, f"={cl}{BS_TOT_ASSETS}-{cl}{BS_L_AND_E}", FMT_DEC2, bold=True, fill=FILL_TOTAL)
        # Credit metrics
        write_formula(ws_bs, BS_TOT_DEBT, col, f"={cl}{BS_ST_DEBT}+{cl}{BS_LT_DEBT}", FMT_CURR, bold=True)
        write_formula(ws_bs, BS_NET_DEBT, col, f"={cl}{BS_TOT_DEBT}-{cl}{BS_CASH}", FMT_CURR, bold=True)
        write_formula(ws_bs, BS_ND_EBITDA, col, f"={cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_CORE_EBITDA}", FMT_MULT, link=True)
        write_formula(ws_bs, BS_CURR_RATIO, col, f"={cl}{BS_TOT_CA}/{cl}{BS_TOT_CL}", FMT_MULT)
        write_formula(ws_bs, BS_DSO, col, f"={cl}{BS_AR}/'Income Statement'!{cl}{IS_REV}*365", FMT_DEC1, link=True)
        write_formula(ws_bs, BS_DPO, col, f"={cl}{BS_AP}/'Income Statement'!{cl}{IS_TOT_COST_EX_DA}*365", FMT_DEC1, link=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Historicals FY22A-26A + Fully Linked Projections!)
    # =========================================================================
    style_sheet_banner(
        ws_cf,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — CONSOLIDATED CASH FLOW STATEMENT (US GAAP)",
        "Historical FY2022A–FY2026A exact per FY2024 & FY2026 Form 10-K | Projected FY2027E–FY2031E fully tied to IS & BS (Cash tie-out = 0.00)",
        max_col=11,
    )
    style_period_headers(ws_cf, 5)
    style_section_bar(ws_cf, 6, "OPERATING ACTIVITIES ($M)", max_col=11)

    set_row_label(ws_cf, CF_NI, "Consolidated Net Income")
    set_row_label(ws_cf, CF_DA, "Depreciation and Amortization")
    set_row_label(ws_cf, CF_IMP, "Impairments of Goodwill, Content & Other Assets")
    set_row_label(ws_cf, CF_DEF_TAX, "Deferred Income Taxes")
    set_row_label(ws_cf, CF_EQ_INC, "Equity in the Income of Investees")
    set_row_label(ws_cf, CF_EQ_DIST, "Cash Distributions Received from Equity Investees")
    set_row_label(ws_cf, CF_CONTENT_CHG, "Net Change in Produced & Licensed Content Costs & Advances")
    set_row_label(ws_cf, CF_SBC, "Equity-Based Compensation (Non-Cash Add-Back)")
    set_row_label(ws_cf, CF_OTH_NC, "Other Non-Cash Operating Items, Net")
    set_row_label(ws_cf, 16, "Changes in Operating Assets and Liabilities:", italic=True)
    set_row_label(ws_cf, CF_WC_AR, "Receivables", indent=1)
    set_row_label(ws_cf, CF_WC_INV, "Inventories", indent=1)
    set_row_label(ws_cf, CF_WC_OTH_A, "Other Operating Assets", indent=1)
    set_row_label(ws_cf, CF_WC_AP, "Accounts Payable & Accrued Liabilities", indent=1)
    set_row_label(ws_cf, CF_WC_TAX_DEF, "Deferred Revenue & Accrued Income Taxes", indent=1)
    set_row_label(ws_cf, CF_CFO, "Cash Provided by Operations (CFO)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    style_section_bar(ws_cf, 24, "INVESTING ACTIVITIES & FREE CASH FLOW ($M)", max_col=11)
    set_row_label(ws_cf, CF_CAPEX, "Capital Expenditures (Parks, Resorts & Other Property)")
    set_row_label(ws_cf, CF_INV_SALES, "Proceeds from Sales of Investments")
    set_row_label(ws_cf, CF_ACQ, "Acquisitions and Purchase of Investments, Net")
    set_row_label(ws_cf, CF_OTH_CFI, "Other Investing Activities, Net")
    set_row_label(ws_cf, CF_CFI, "Cash Used in Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_cf, CF_FCF, "Memo: GAAP Free Cash Flow (CFO - CapEx)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_cf, CF_FCF_M, "Free Cash Flow Margin (% of Revenue)", italic=True, indent=1)

    style_section_bar(ws_cf, 34, "FINANCING ACTIVITIES & CASH RECONCILIATION ($M)", max_col=11)
    set_row_label(ws_cf, CF_CP_NET, "Commercial Paper Borrowings / (Payments), Net")
    set_row_label(ws_cf, CF_DEBT_ISS, "Long-Term Debt Borrowings / Issuances")
    set_row_label(ws_cf, CF_DEBT_REP, "Reduction of Borrowings / Debt Repayments")
    set_row_label(ws_cf, CF_DIV, "Dividends Paid to Disney Shareholders")
    set_row_label(ws_cf, CF_BUYBACK, "Repurchases of Common Stock")
    set_row_label(ws_cf, CF_RNCI_ACQ, "Acquisition of Redeemable Noncontrolling Interests (Hulu)")
    set_row_label(ws_cf, CF_OTH_CFF, "NCI Distributions, Financing & Other, Net")
    set_row_label(ws_cf, CF_CFF, "Cash Used in Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_cf, CF_FX, "Impact of Exchange Rates & Discontinued Ops on Cash")
    set_row_label(ws_cf, CF_NET_CHG, "Net Change in Cash, Equivalents & Restricted Cash", bold=True)
    set_row_label(ws_cf, CF_BEG_CASH, "Cash, Equivalents & Restricted Cash — Beginning of Year")
    set_row_label(ws_cf, CF_END_CASH_ALL, "Cash, Equivalents & Restricted Cash — End of Year", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_cf, CF_RESTR_CASH, "Less: Restricted Cash (Note 13)")
    set_row_label(ws_cf, CF_END_CASH, "Unrestricted Cash and Cash Equivalents (Ties to BS)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_cf, CF_TIE_CHK, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=FILL_TOTAL)

    # Exact FY22A..FY26A Cash Flow Statement historicals (Note: FY22 CFO is continuing ops 6002, with -$4M disc ops included in CF_FX so ending cash ties exactly!)
    cf_hist = {
        CF_IMP:         [212, 3128, 3511, 871, 1012],
        CF_DEF_TAX:     [200, -1346, -821, -2739, 872],
        CF_EQ_INC:      [-816, -782, -575, -295, -328],
        CF_EQ_DIST:     [779, 720, 437, 145, 206],
        CF_CONTENT_CHG: [-6271, -1908, 1046, 577, 781],
        CF_SBC:         [977, 1143, 1366, 1363, 1645],
        CF_OTH_NC:      [1765, -25, -143, -148, -27],  # FY22 includes net inv loss 714 + pension 620 + other 383 + disc ops 48 (since CF_NI uses Consolidated NI 3505 vs 3553 cont ops)
        CF_WC_AR:       [605, 358, -565, -283, 163],
        CF_WC_INV:      [-420, -183, -42, -114, -111],
        CF_WC_OTH_A:    [-707, -201, 265, -42, -891],
        CF_WC_AP:       [964, -1142, 156, 237, 972],
        CF_WC_TAX_DEF:  [46, 1345, -1427, -228, -1277],
        CF_CAPEX:       [-4943, -4969, -5412, -8024, -8698],
        CF_INV_SALES:   [52, 458, 105, 4, 1280],
        CF_ACQ:         [0, 0, -1506, -98, -548],
        CF_OTH_CFI:     [-117, -130, -68, 75, 73],
        CF_CP_NET:      [-334, -191, 1532, -943, 2164],
        CF_DEBT_ISS:    [333, 83, 132, 1057, 5075],
        CF_DEBT_REP:    [-4016, -1675, -3064, -3735, -4861],
        CF_DIV:         [0, 0, -1366, -1803, -2634],
        CF_BUYBACK:     [0, 0, -2992, -3500, -9000],
        CF_RNCI_ACQ:    [0, -900, -8610, -439, 0],
        CF_OTH_CFF:     [-712, -41, -920, -1003, -1043],  # includes NCI contributions net of distributions/other
        CF_FX:          [-607, 73, 65, 5, -34],  # FY22 includes -$4M disc ops cash flow
        CF_RESTR_CASH:  [46, 53, 100, 104, 164],
    }

    for i, col in enumerate(HIST_COLS):
        src = src_24 if i < 2 else src_26
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        write_formula(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI_CONSOL}", FMT_CURR, link=True)
        write_formula(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", FMT_CURR, link=True)
        for r, vals in cf_hist.items():
            write_input(ws_cf, r, col, vals[i], FMT_CURR, src)
        write_formula(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_NC})+SUM({cl}{CF_WC_AR}:{cl}{CF_WC_TAX_DEF})", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_CFI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_cf, CF_FCF_M, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, link=True, italic=True)
        write_formula(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_CP_NET}:{cl}{CF_OTH_CFF})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, bold=True)
        if i == 0:
            write_input(ws_cf, CF_BEG_CASH, col, 16003, FMT_CURR, src_24)
        else:
            write_formula(ws_cf, CF_BEG_CASH, col, f"={pcl}{CF_END_CASH_ALL}", FMT_CURR)
        write_formula(ws_cf, CF_END_CASH_ALL, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, CF_END_CASH, col, f"={cl}{CF_END_CASH_ALL}-{cl}{CF_RESTR_CASH}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_cf, CF_TIE_CHK, col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", FMT_DEC2, link=True, bold=True, fill=FILL_TOTAL)

    # Now write FULLY INTEGRATED FY27E..FY31E Balance Sheet + Cash Flow Statement projections so BS Check = 0.00 in ALL cases!
    # Clean accounting identities for every projected year t:
    #   AR(t) = Rev(t) * (FY26 DSO / 365)  -> CF_WC_AR = -(AR(t) - AR(t-1))
    #   Inv(t) = DirectCost(t) * (FY26 Inv/DirectCost) -> CF_WC_INV = -(Inv(t) - Inv(t-1))
    #   Content Advances + Non-Current Content net change = -CF_CONTENT_CHG (where CF_CONTENT_CHG = Scenarios!WC_PCT * Rev, negative = net cash investment -> Content asset increases by -CF_CONTENT_CHG!)
    #   Other CA & Other NCA held constant -> CF_WC_OTH_A = 0
    #   Investments(t) = Investments(t-1) + Equity Income - Equity Distributions -> CF_EQ_INC = -EqInc, CF_EQ_DIST = +EqDist
    #   PP&E(t) = PP&E(t-1) + CapEx - Depreciation (Depreciation = Total D&A - Intangible Amort)
    #   Intangibles(t) = Intangibles(t-1) - Intangible Amort (where Intangible Amort = Acquisition Amort_intang + recurring $160M, modeled cleanly as Acq Amort * 0.85)
    #   Goodwill(t) = Goodwill(t-1)
    #   AP(t) = DirectCost(t) * (FY26 AP/DirectCost) -> CF_WC_AP = AP(t) - AP(t-1)
    #   Deferred Rev(t) = Rev(t) * (FY26 DefRev/Rev) -> CF_WC_TAX_DEF = DefRev(t) - DefRev(t-1)
    #   DTL(t) = DTL(t-1) + Deferred Tax Expense (CF_DEF_TAX = $200M/yr)
    #   Other LT Liab(t) = Other LT Liab(t-1)
    #   Debt: Scheduled repayments vs new issuances (revolver/CP sweep ensures Ending Cash >= $4,500M Min Cash floor across Bear/Base/Bull!)
    #   APIC(t) = APIC(t-1) + SBC (CF_SBC)
    #   RE(t) = RE(t-1) + NI_DIS - Dividends (declared $2.00/sh FY27E growing +10%/yr!)
    #   AOCI(t) = AOCI(t-1)
    #   Treasury(t) = Treasury(t-1) - Share Repurchases (CF_BUYBACK negative -> Treasury becomes more negative)
    #   NCI(t) = NCI(t-1) + NI_NCI - NCI Distributions (CF_OTH_CFF = -NCI Distributions = -$550M/yr)
    #   Cash(t) = CF_END_CASH -> Assets - Liab - Equity = 0.00 IDENTICALLY!!

    dps_proj = [2.00, 2.20, 2.42, 2.66, 2.93]  # FY27E $2.00 declared per Note 11; +10%/yr [ASSUMPTION]
    nci_dist_proj = [520, 560, 600, 640, 680]
    eq_dist_proj = [120, 140, 180, 220, 260]
    debt_rep_proj = [-7331, -1775, -4067, -1486, -4258]  # Exact Note 8 scheduled maturities!
    debt_iss_proj = [5500, 2000, 3500, 1500, 3500]       # Refinancing net modest deleveraging

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        sc_col = get_column_letter(2 + j)

        # --- Balance Sheet non-cash lines first ---
        write_formula(ws_bs, BS_AR, col, f"='Income Statement'!{cl}{IS_REV}*($F${BS_AR}/'Income Statement'!$F${IS_REV})", FMT_CURR, link=True)
        write_formula(ws_bs, BS_INV, col, f"='Income Statement'!{cl}{IS_TOT_COST_EX_DA}*($F${BS_INV}/'Income Statement'!$F${IS_TOT_COST_EX_DA})", FMT_CURR, link=True)
        write_formula(ws_bs, BS_CONT_ADV, col, f"={pcl}{BS_CONT_ADV}", FMT_CURR)
        write_formula(ws_bs, BS_OTH_CA, col, f"={pcl}{BS_OTH_CA}", FMT_CURR)
        # Produced & licensed content grows by net cash content investment (-CF_CONTENT_CHG)
        write_formula(ws_bs, BS_CONTENT, col, f"={pcl}{BS_CONTENT}-'Cash Flow Statement'!{cl}{CF_CONTENT_CHG}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_INVEST, col, f"={pcl}{BS_INVEST}+'Income Statement'!{cl}{IS_EQ_INV}-'Cash Flow Statement'!{cl}{CF_EQ_DIST}", FMT_CURR, link=True)
        # Split Total D&A cleanly into Intangible Amortization (IS_ACQ_AMORT*0.80 + 160) & PP&E Depreciation (Total D&A - Intang Amort)
        intang_am_expr = f"('Income Statement'!{cl}{IS_ACQ_AMORT}*0.8+160)"
        write_formula(ws_bs, BS_PPE, col, f"={pcl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-('Income Statement'!{cl}{IS_DA}-{intang_am_expr})", FMT_CURR, link=True)
        write_formula(ws_bs, BS_INTANG, col, f"=MAX(0,{pcl}{BS_INTANG}-{intang_am_expr})", FMT_CURR, link=True)
        write_formula(ws_bs, BS_GW, col, f"={pcl}{BS_GW}", FMT_CURR)
        write_formula(ws_bs, BS_OTH_NCA, col, f"={pcl}{BS_OTH_NCA}", FMT_CURR)

        write_formula(ws_bs, BS_AP, col, f"='Income Statement'!{cl}{IS_TOT_COST_EX_DA}*($F${BS_AP}/'Income Statement'!$F${IS_TOT_COST_EX_DA})", FMT_CURR, link=True)
        write_formula(ws_bs, BS_DEF_REV, col, f"='Income Statement'!{cl}{IS_REV}*($F${BS_DEF_REV}/'Income Statement'!$F${IS_REV})", FMT_CURR, link=True)
        # Current portion of borrowings tracks next year's maturity (from Note 8); LT Debt absorbs net debt issuance + CP/revolver sweep!
        next_st_debt = [1775, 4067, 1486, 4258, 3500][j]
        write_input(ws_bs, BS_ST_DEBT, col, next_st_debt, FMT_CURR, "[ASSUMPTION] Next-12M scheduled debt maturities per Note 8.")
        write_formula(ws_bs, BS_LT_DEBT, col, f"=({pcl}{BS_ST_DEBT}+{pcl}{BS_LT_DEBT})+'Cash Flow Statement'!{cl}{CF_CP_NET}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_ST_DEBT}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_DTL, col, f"={pcl}{BS_DTL}+'Cash Flow Statement'!{cl}{CF_DEF_TAX}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_OTH_LTL, col, f"={pcl}{BS_OTH_LTL}", FMT_CURR)
        write_input(ws_bs, BS_RED_NCI, col, 0, FMT_CURR, "[ASSUMPTION] Hulu RNCI fully settled in FY25.")

        write_formula(ws_bs, BS_APIC, col, f"={pcl}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_RE, col, f"={pcl}{BS_RE}+'Income Statement'!{cl}{IS_NI_DIS}+'Cash Flow Statement'!{cl}{CF_DIV}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_AOCI, col, f"={pcl}{BS_AOCI}", FMT_CURR)
        write_formula(ws_bs, BS_TREAS, col, f"={pcl}{BS_TREAS}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_NCI, col, f"={pcl}{BS_NCI}+'Income Statement'!{cl}{IS_NI_NCI}+'Cash Flow Statement'!{cl}{CF_OTH_CFF}", FMT_CURR, link=True)

        # --- Cash Flow Statement projections ---
        write_formula(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI_CONSOL}", FMT_CURR, link=True)
        write_formula(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", FMT_CURR, link=True)
        write_input(ws_cf, CF_IMP, col, 0, FMT_CURR, "[ASSUMPTION] Restructuring charges assumed cash-settled; zero non-cash goodwill impairments.")
        write_input(ws_cf, CF_DEF_TAX, col, 200, FMT_CURR, "[ASSUMPTION] Modest deferred tax liability accrual from accelerated parks depreciation.")
        write_formula(ws_cf, CF_EQ_INC, col, f"=-'Income Statement'!{cl}{IS_EQ_INV}", FMT_CURR, link=True)
        write_input(ws_cf, CF_EQ_DIST, col, eq_dist_proj[j], FMT_CURR, "[ASSUMPTION] Cash dividends from CTV & JioStar equity investees.")
        write_formula(ws_cf, CF_CONTENT_CHG, col, f"='Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{SC_WC_PCT}", FMT_CURR, link=True)
        write_formula(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC_MEMO}", FMT_CURR, link=True)
        write_input(ws_cf, CF_OTH_NC, col, 0, FMT_CURR, "[ASSUMPTION] Zero other non-cash items.")

        write_formula(ws_cf, CF_WC_AR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pcl}{BS_AR})", FMT_CURR, link=True)
        write_formula(ws_cf, CF_WC_INV, col, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{pcl}{BS_INV})", FMT_CURR, link=True)
        write_input(ws_cf, CF_WC_OTH_A, col, 0, FMT_CURR, "[ASSUMPTION] Other operating assets held flat.")
        write_formula(ws_cf, CF_WC_AP, col, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pcl}{BS_AP}", FMT_CURR, link=True)
        write_formula(ws_cf, CF_WC_TAX_DEF, col, f"='Balance Sheet'!{cl}{BS_DEF_REV}-'Balance Sheet'!{pcl}{BS_DEF_REV}", FMT_CURR, link=True)
        write_formula(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_NC})+SUM({cl}{CF_WC_AR}:{cl}{CF_WC_TAX_DEF})", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        write_formula(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{SC_CAP_PCT}", FMT_CURR, link=True)
        write_input(ws_cf, CF_INV_SALES, col, 0, FMT_CURR, "[ASSUMPTION] No further divestitures modeled post A+E sale.")
        write_input(ws_cf, CF_ACQ, col, 0, FMT_CURR, "[ASSUMPTION] No unannounced M&A modeled.")
        write_input(ws_cf, CF_OTH_CFI, col, 0, FMT_CURR, "[ASSUMPTION] Zero other investing flows.")
        write_formula(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_CFI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_cf, CF_FCF_M, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, link=True, italic=True)

        # Financing: Dividends, Buybacks, Scheduled Debt Maturities & Refinancing, plus CP/Revolver Min Cash Sweep ($4,500M floor!)
        write_input(ws_cf, CF_DEBT_ISS, col, debt_iss_proj[j], FMT_CURR, "[ASSUMPTION] Senior notes refinancing against Note 8 maturities.")
        write_input(ws_cf, CF_DEBT_REP, col, debt_rep_proj[j], FMT_CURR, "Source: DIS FY2026 10-K Note 8 scheduled debt maturities.")
        write_formula(ws_cf, CF_DIV, col, f"=-'Income Statement'!{cl}{IS_SH_BASIC}*{dps_proj[j]}", FMT_CURR, link=True)
        write_formula(ws_cf, CF_BUYBACK, col, f"=-Scenarios!{sc_col}{SC_BUYBACK}", FMT_CURR, link=True)
        write_input(ws_cf, CF_RNCI_ACQ, col, 0, FMT_CURR, "[ASSUMPTION] No RNCI acquisitions.")
        write_input(ws_cf, CF_OTH_CFF, col, -nci_dist_proj[j], FMT_CURR, "[ASSUMPTION] Cash distributions to ESPN (Hearst/NFL) & Asia Theme Parks NCI partners.")
        # Commercial paper / revolver sweep to enforce $5,000M unrestricted cash floor (non-circular!)
        write_formula(
            ws_cf, CF_CP_NET, col,
            f"=MAX(0,5164-({cl}{CF_BEG_CASH}+{cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_DEBT_ISS}+{cl}{CF_DEBT_REP}+{cl}{CF_DIV}+{cl}{CF_BUYBACK}+{cl}{CF_RNCI_ACQ}+{cl}{CF_OTH_CFF}))",
            FMT_CURR,
        )
        write_formula(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_CP_NET}:{cl}{CF_OTH_CFF})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_input(ws_cf, CF_FX, col, 0, FMT_CURR, "[ASSUMPTION] Neutral FX impact.")
        write_formula(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, bold=True)
        write_formula(ws_cf, CF_BEG_CASH, col, f"={pcl}{CF_END_CASH_ALL}", FMT_CURR)
        write_formula(ws_cf, CF_END_CASH_ALL, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, CF_RESTR_CASH, col, f"={pcl}{CF_RESTR_CASH}", FMT_CURR)
        write_formula(ws_cf, CF_END_CASH, col, f"={cl}{CF_END_CASH_ALL}-{cl}{CF_RESTR_CASH}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_cf, CF_TIE_CHK, col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", FMT_DEC2, link=True, bold=True, fill=FILL_TOTAL)

        # Finish BS cash link & totals for projected col
        write_formula(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", FMT_CURR, link=True)
        write_formula(ws_bs, BS_TOT_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_OTH_CA})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_TOT_ASSETS, col, f"={cl}{BS_TOT_CA}+SUM({cl}{BS_CONTENT}:{cl}{BS_OTH_NCA})", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_bs, BS_TOT_CL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_DEF_REV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_TOT_LIAB, col, f"={cl}{BS_TOT_CL}+SUM({cl}{BS_LT_DEBT}:{cl}{BS_RED_NCI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_DIS_EQ, col, f"=SUM({cl}{BS_APIC}:{cl}{BS_TREAS})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_TOT_EQ, col, f"={cl}{BS_DIS_EQ}+{cl}{BS_NCI}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, BS_L_AND_E, col, f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_bs, BS_CHECK, col, f"={cl}{BS_TOT_ASSETS}-{cl}{BS_L_AND_E}", FMT_DEC2, bold=True, fill=FILL_TOTAL)

        write_formula(ws_bs, BS_TOT_DEBT, col, f"={cl}{BS_ST_DEBT}+{cl}{BS_LT_DEBT}", FMT_CURR, bold=True)
        write_formula(ws_bs, BS_NET_DEBT, col, f"={cl}{BS_TOT_DEBT}-{cl}{BS_CASH}", FMT_CURR, bold=True)
        write_formula(ws_bs, BS_ND_EBITDA, col, f"={cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_CORE_EBITDA}", FMT_MULT, link=True)
        write_formula(ws_bs, BS_CURR_RATIO, col, f"={cl}{BS_TOT_CA}/{cl}{BS_TOT_CL}", FMT_MULT)
        write_formula(ws_bs, BS_DSO, col, f"={cl}{BS_AR}/'Income Statement'!{cl}{IS_REV}*365", FMT_DEC1, link=True)
        write_formula(ws_bs, BS_DPO, col, f"={cl}{BS_AP}/'Income Statement'!{cl}{IS_TOT_COST_EX_DA}*365", FMT_DEC1, link=True)

    # Populate Active Scenario Output Summary rows on Scenarios tab (rows 78..85)
    scen_out_rows = [
        (78, "Total Consolidated Revenue ($M)", "Income Statement", IS_REV, FMT_CURR, "cagr"),
        (79, "Total Segment Operating Income ($M)", "Income Statement", IS_SEG_OI, FMT_CURR, "cagr"),
        (80, "Core Pre-Restructuring Profit ($M)", "Income Statement", IS_CORE_EBIT, FMT_CURR, "cagr"),
        (81, "Core EBITDA ($M)", "Income Statement", IS_CORE_EBITDA, FMT_CURR, "cagr"),
        (82, "Core EBITDA Margin (%)", "Income Statement", IS_CORE_EBITDA_M, FMT_PCT, "avg"),
        (83, "Net Income Attributable to Disney ($M)", "Income Statement", IS_NI_DIS, FMT_CURR, "cagr"),
        (84, "GAAP Diluted EPS ($/sh)", "Income Statement", IS_EPS_DIL, FMT_CURR_DEC, "cagr"),
        (85, "Non-GAAP Adjusted EPS ($/sh)", "Income Statement", IS_ADJ_EPS, FMT_CURR_DEC, "cagr"),
        (86, "GAAP Free Cash Flow ($M)", "Cash Flow Statement", CF_FCF, FMT_CURR, "sum"),
        (87, "Balance Sheet Check (Must = 0.00)", "Balance Sheet", BS_CHECK, FMT_DEC2, "sum"),
    ]
    for r, lbl, sh, src_r, fmt, agg in scen_out_rows:
        set_row_label(ws_scen, r, lbl, bold=(r in (78, 81, 85, 86, 87)))
        for j, pcol in enumerate(PROJ_COLS):
            pcl_src = get_column_letter(pcol)
            write_formula(ws_scen, r, 2 + j, f"='{sh}'!{pcl_src}{src_r}", fmt=fmt, link=True, bold=(r in (78, 85, 86, 87)))
        if agg == "cagr":
            # 5Y CAGR vs FY26A (col F on source sheet)
            write_formula(ws_scen, r, 7, f"=(F{r}/'{sh}'!F{src_r})^(1/5)-1", FMT_PCT, bold=True)
        elif agg == "avg":
            write_formula(ws_scen, r, 7, f"=AVERAGE(B{r}:F{r})", FMT_PCT, bold=True)
        else:
            write_formula(ws_scen, r, 7, f"=SUM(B{r}:F{r})", fmt, bold=True)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, US 10Y ^TNX = 4.94%)
    # =========================================================================
    style_sheet_banner(
        ws_wacc,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (Market Cap E + Gross Debt D + Preferred P; NCI excluded from parent WACC & deducted in equity bridge) | As of 2026-11-27",
        max_col=5,
    )
    style_period_headers(ws_wacc, 5, col_start=2, headers=["Value / Formula", "Unit", "Source / Methodology Notes"], col1_label="WACC Component")

    # Market & Capital Structure Section
    style_section_bar(ws_wacc, 6, "1. CAPITAL STRUCTURE (GROSS CAPITALIZATION BASIS)", max_col=5)
    # Lock WACC rows cleanly:
    W_PX = 7
    W_SH_BASIC = 8
    W_RSUS = 9
    W_OPT_QTY = 10
    W_OPT_STRIKE = 11
    W_SH_DIL = 12
    W_MCAP = 13
    W_DEBT = 14
    W_PREF = 15
    W_TOT_CAP = 16
    W_WE = 17
    W_WD = 18
    W_WP = 19
    W_WCHK = 20

    set_row_label(ws_wacc, W_PX, "Current Share Price (Close 2026-11-27)")
    write_input(ws_wacc, W_PX, 2, 127.24, FMT_CURR_DEC, "Source: Yahoo Finance (yfinance) NYSE: DIS closing price on 2026-11-27.")
    ws_wacc.cell(W_PX, 3, "$/sh").alignment = ALIGN_CENTER
    ws_wacc.cell(W_PX, 4, "NYSE: DIS closing price as of 2026-11-27 (52W range: $92.19–$127.48)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_SH_BASIC, "Basic Shares Outstanding")
    write_input(ws_wacc, W_SH_BASIC, 2, 1708.03, FMT_DEC2, "Source: DIS FY2026 Form 10-K cover page (1,708,029,668 shares as of Nov 11, 2026).")
    ws_wacc.cell(W_SH_BASIC, 3, "M sh").alignment = ALIGN_CENTER
    ws_wacc.cell(W_SH_BASIC, 4, "FY2026 Form 10-K cover page as of November 11, 2026").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_RSUS, "Unvested RSUs ($0 Strike — 100% Dilutive)")
    write_input(ws_wacc, W_RSUS, 2, 24.00, FMT_DEC2, "Source: DIS FY2026 Form 10-K Note 12 (24M unvested RSUs as of Oct 3, 2026).")
    ws_wacc.cell(W_RSUS, 3, "M sh").alignment = ALIGN_CENTER
    ws_wacc.cell(W_RSUS, 4, "Note 12 Equity-Based Compensation (includes 1.3M Performance RSUs)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_OPT_QTY, "In-the-Money Stock Options Outstanding")
    write_input(ws_wacc, W_OPT_QTY, 2, 14.00, FMT_DEC2, "Source: DIS FY2026 Form 10-K Note 12 (10M vested + 4M unvested ITM tranches < $127.24).")
    ws_wacc.cell(W_OPT_QTY, 3, "M opt").alignment = ALIGN_CENTER
    ws_wacc.cell(W_OPT_QTY, 4, "Excludes 4M OTM options at $147.37–$161.32 weighted avg strike").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_OPT_STRIKE, "Weighted-Average Exercise Price (ITM Options)")
    write_input(ws_wacc, W_OPT_STRIKE, 2, 103.59, FMT_CURR_DEC, "Source: Weighted average of Note 12 ITM tranches ($86.75, $104.25, $93.59, $107.61, $112.03).")
    ws_wacc.cell(W_OPT_STRIKE, 3, "$/sh").alignment = ALIGN_CENTER
    ws_wacc.cell(W_OPT_STRIKE, 4, "Computed from FY2026 10-K Note 12 option strike table").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_SH_DIL, "Fully Diluted Shares (Treasury Stock Method)", bold=True)
    write_formula(ws_wacc, W_SH_DIL, 2, f"=B{W_SH_BASIC}+B{W_RSUS}+IF(B{W_PX}>B{W_OPT_STRIKE},B{W_OPT_QTY}-(B{W_OPT_QTY}*B{W_OPT_STRIKE}/B{W_PX}),0)", FMT_DEC2, bold=True)
    ws_wacc.cell(W_SH_DIL, 3, "M sh").alignment = ALIGN_CENTER
    ws_wacc.cell(W_SH_DIL, 4, "Basic + Unvested RSUs + Net TSM ITM Options").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_MCAP, "Equity Market Capitalization (E)", bold=True, fill=FILL_TOTAL)
    write_formula(ws_wacc, W_MCAP, 2, f"=B{W_PX}*B{W_SH_DIL}", FMT_CURR, bold=True, fill=FILL_TOTAL)
    ws_wacc.cell(W_MCAP, 3, "$M").alignment = ALIGN_CENTER
    ws_wacc.cell(W_MCAP, 4, "Share Price × Fully Diluted Shares (TSM)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_DEBT, "Total Gross Debt (D)")
    write_formula(ws_wacc, W_DEBT, 2, f"='Balance Sheet'!F{BS_TOT_DEBT}", FMT_CURR, link=True)
    ws_wacc.cell(W_DEBT, 3, "$M").alignment = ALIGN_CENTER
    ws_wacc.cell(W_DEBT, 4, "FY2026 10-K Balance Sheet ($7,331M current + $37,142M LT; excl. ASC 842 op leases)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_PREF, "Preferred Stock (P)")
    write_input(ws_wacc, W_PREF, 2, 0.0, FMT_CURR, "Source: DIS FY2026 Form 10-K Balance Sheet ($0 preferred stock outstanding).")
    ws_wacc.cell(W_PREF, 3, "$M").alignment = ALIGN_CENTER
    ws_wacc.cell(W_PREF, 4, "Zero preferred stock per FY2026 10-K Balance Sheet").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_TOT_CAP, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    write_formula(ws_wacc, W_TOT_CAP, 2, f"=B{W_MCAP}+B{W_DEBT}+B{W_PREF}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(W_TOT_CAP, 3, "$M").alignment = ALIGN_CENTER
    ws_wacc.cell(W_TOT_CAP, 4, "Gross capitalization basis (excludes NCI; NCI deducted in equity bridge)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_WE, "Equity Weight (E / Total Cap)")
    write_formula(ws_wacc, W_WE, 2, f"=B{W_MCAP}/B{W_TOT_CAP}", FMT_PCT2)
    ws_wacc.cell(W_WE, 3, "%").alignment = ALIGN_CENTER
    set_row_label(ws_wacc, W_WD, "Debt Weight (D / Total Cap)")
    write_formula(ws_wacc, W_WD, 2, f"=B{W_DEBT}/B{W_TOT_CAP}", FMT_PCT2)
    ws_wacc.cell(W_WD, 3, "%").alignment = ALIGN_CENTER
    set_row_label(ws_wacc, W_WP, "Preferred Weight (P / Total Cap)")
    write_formula(ws_wacc, W_WP, 2, f"=B{W_PREF}/B{W_TOT_CAP}", FMT_PCT2)
    ws_wacc.cell(W_WP, 3, "%").alignment = ALIGN_CENTER
    set_row_label(ws_wacc, W_WCHK, "Capital Weight Sum Check (= 100.00%)", bold=True)
    write_formula(ws_wacc, W_WCHK, 2, f"=SUM(B{W_WE}:B{W_WP})", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    # Cost of Equity & Cost of Debt Section
    style_section_bar(ws_wacc, 22, "2. COST OF EQUITY (CAPM) & AFTER-TAX COST OF DEBT", max_col=5)
    W_RF = 23
    W_BETA = 24
    W_ERP = 25
    W_KE = 26
    W_KD_PRE = 27
    W_TAX = 28
    W_KD_AT = 29
    W_KP = 30
    W_OUT = 32

    set_row_label(ws_wacc, W_RF, "Risk-Free Rate (US 10-Year Treasury Yield ^TNX)")
    write_input(ws_wacc, W_RF, 2, 0.0494, FMT_PCT2, "Source: Yahoo Finance (^TNX) closing yield 4.936% on 2026-11-27.")
    ws_wacc.cell(W_RF, 3, "%").alignment = ALIGN_CENTER
    ws_wacc.cell(W_RF, 4, "Live US 10Y Treasury Yield (^TNX) on 2026-11-27 (4.936%)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_BETA, "Equity Beta (Blume-Adjusted from 5Y Raw 1.43)")
    write_input(ws_wacc, W_BETA, 2, 1.28, FMT_DEC2, "[ASSUMPTION] Blume-adjusted Beta = (2/3)*1.426 + (1/3)*1.00 = 1.28 (raw 5Y monthly beta 1.426 per yfinance 2026-11-27).")
    ws_wacc.cell(W_BETA, 3, "x").alignment = ALIGN_CENTER
    ws_wacc.cell(W_BETA, 4, "Blume-adjusted forward beta reflecting post-turnaround streaming maturity & 1.7x leverage").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_ERP, "Equity Risk Premium (US Implied ERP)")
    write_input(ws_wacc, W_ERP, 2, 0.0450, FMT_PCT2, "[ASSUMPTION] Institutional US implied ERP (Damodaran benchmark ~4.50%).")
    ws_wacc.cell(W_ERP, 3, "%").alignment = ALIGN_CENTER
    ws_wacc.cell(W_ERP, 4, "Long-run US equity risk premium benchmark [ASSUMPTION]").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_KE, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, border=BORDER_SUBTOTAL)
    write_formula(ws_wacc, W_KE, 2, f"=B{W_RF}+B{W_BETA}*B{W_ERP}", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(W_KE, 3, "%").alignment = ALIGN_CENTER

    set_row_label(ws_wacc, W_KD_PRE, "Pre-Tax Marginal Cost of Debt (Kd)")
    write_input(ws_wacc, W_KD_PRE, 2, 0.0575, FMT_PCT2, "[ASSUMPTION] 4.94% US 10Y Rf + ~80 bps A/A2 credit spread (Note 8 Feb 2026 notes issued 3.75%-4.63% + swaps).")
    ws_wacc.cell(W_KD_PRE, 3, "%").alignment = ALIGN_CENTER
    ws_wacc.cell(W_KD_PRE, 4, "A/A2 investment-grade 10Y marginal borrowing yield (~Rf + 80 bps)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_TAX, "Marginal Corporate Tax Rate")
    write_input(ws_wacc, W_TAX, 2, 0.2300, FMT_PCT2, "[ASSUMPTION] 21% US federal statutory + ~2% net state rate (FY27E mgmt guidance 'low 20s').")
    ws_wacc.cell(W_TAX, 3, "%").alignment = ALIGN_CENTER
    ws_wacc.cell(W_TAX, 4, "Consistent with FY2027E management tax guidance ('low 20s')").font = FONT_FORMULA_ITALIC

    set_row_label(ws_wacc, W_KD_AT, "After-Tax Cost of Debt (Kd × (1 - Tax))", bold=True, border=BORDER_SUBTOTAL)
    write_formula(ws_wacc, W_KD_AT, 2, f"=B{W_KD_PRE}*(1-B{W_TAX})", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(W_KD_AT, 3, "%").alignment = ALIGN_CENTER

    set_row_label(ws_wacc, W_KP, "Cost of Preferred Stock (Kp)")
    write_input(ws_wacc, W_KP, 2, 0.0000, FMT_PCT2, "Not applicable ($0 preferred stock outstanding).")
    ws_wacc.cell(W_KP, 3, "%").alignment = ALIGN_CENTER

    style_section_bar(ws_wacc, 31, "3. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", max_col=5)
    set_row_label(ws_wacc, W_OUT, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_wacc, W_OUT, 2, f"=B{W_WE}*B{W_KE}+B{W_WD}*B{W_KD_AT}+B{W_WP}*B{W_KP}", FMT_PCT2, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_wacc.cell(W_OUT, 3, "%").alignment = ALIGN_CENTER
    ws_wacc.cell(W_OUT, 4, "Single workbook WACC output linked live to DCF tab").font = FONT_FORMULA_ITALIC

    define_name(wb, "DCF_WACC", "WACC", f"$B${W_OUT}")
    define_name(wb, "Val_RiskFreeRate", "WACC", f"$B${W_RF}")

    # =========================================================================
    # TAB 7: DCF (Live Cross-Sheet Links to 3-Statement + Scenarios!Case; EOY t=5.0)
    # =========================================================================
    style_sheet_banner(
        ws_dcf,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Explicit UFCF linked live from IS/CF/BS (SBC strictly expensed) | Gross-Debt WACC | EOY Discounting (t=1..5, TV at t=5.0) | Live 5x5 SUMPRODUCT Sensitivities",
        max_col=8,
    )
    # Active Case Display (links to single workbook Case on Scenarios!)
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case):").font = FONT_FORMULA_BOLD
    write_formula(ws_dcf, 4, 2, "=Case", "0", link=True, bold=True, fill=FILL_TOTAL, border=BORDER_BOX)
    c_dlbl = ws_dcf.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")')
    c_dlbl.font = FONT_FORMULA_BOLD
    c_dlbl.fill = FILL_TOTAL
    c_dlbl.alignment = ALIGN_CENTER
    c_dlbl.border = BORDER_BOX

    # Section 1: Key Valuation Inputs (Linked)
    style_section_bar(ws_dcf, 6, "1. KEY DCF & CAPITAL STRUCTURE INPUTS (LIVE LINKS)", max_col=7)
    D_WACC = 7
    D_TG = 8
    D_EXIT_M = 9
    D_TAX = 10
    D_PX = 11
    D_SH = 12

    set_row_label(ws_dcf, D_WACC, "WACC (Discount Rate)", bold=True)
    write_formula(ws_dcf, D_WACC, 2, "=WACC!B32", FMT_PCT2, link=True, bold=True, fill=FILL_TOTAL)
    set_row_label(ws_dcf, D_TG, "Terminal Growth Rate (g)", bold=True)
    write_formula(ws_dcf, D_TG, 2, f"=Scenarios!B{SC_TG}", FMT_PCT2, link=True, bold=True, fill=FILL_TOTAL)
    set_row_label(ws_dcf, D_EXIT_M, "Terminal Exit EV/EBITDA Multiple (Cross-Check)")
    write_formula(ws_dcf, D_EXIT_M, 2, f"=Scenarios!B{SC_EXIT_M}", FMT_MULT, link=True)
    set_row_label(ws_dcf, D_TAX, "Cash Tax Rate on EBIT (NOPAT)")
    write_formula(ws_dcf, D_TAX, 2, f"=WACC!B{W_TAX}", FMT_PCT2, link=True)
    set_row_label(ws_dcf, D_PX, "Current Share Price (2026-11-27)")
    write_formula(ws_dcf, D_PX, 2, f"=WACC!B{W_PX}", FMT_CURR_DEC, link=True)
    set_row_label(ws_dcf, D_SH, "Fully Diluted Shares (TSM, M)")
    write_formula(ws_dcf, D_SH, 2, f"=WACC!B{W_SH_DIL}", FMT_DEC2, link=True)

    define_name(wb, "TerminalGrowth", "DCF", f"$B${D_TG}")

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (FY2027E-FY2031E in cols B..F, FY26A memo? Keep cols B..F = FY27E..FY31E!)
    style_section_bar(ws_dcf, 14, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — EOY DISCOUNTING ($M)", max_col=7)
    style_period_headers(ws_dcf, 15, col_start=2, headers=["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg"], col1_label="UFCF Line Item ($M)")

    D_REV = 16
    D_EBIT = 17
    D_EBIT_M = 18
    D_CTAX = 19
    D_NOPAT = 20
    D_DA = 21
    D_EBITDA = 22
    D_CAPEX = 23
    D_WC = 24
    D_UFCF = 25
    D_UFCF_M = 26
    D_PER = 27
    D_DF = 28
    D_PV_CF = 29

    set_row_label(ws_dcf, D_REV, "Total Revenues")
    set_row_label(ws_dcf, D_EBIT, "Core Pre-Restructuring EBIT (SBC Expensed)", bold=True)
    set_row_label(ws_dcf, D_EBIT_M, "Core EBIT Margin (%)", italic=True, indent=1)
    set_row_label(ws_dcf, D_CTAX, "Less: Cash Taxes on EBIT")
    set_row_label(ws_dcf, D_NOPAT, "Net Operating Profit After Tax (NOPAT)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_dcf, D_DA, "Plus: Depreciation & Amortization")
    set_row_label(ws_dcf, D_EBITDA, "Memo: Core EBITDA (EBIT + D&A, SBC Expensed)", italic=True)
    set_row_label(ws_dcf, D_CAPEX, "Less: Capital Expenditures")
    set_row_label(ws_dcf, D_WC, "Plus/(Less): Net Content & Working Capital Cash Flow")
    set_row_label(ws_dcf, D_UFCF, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_dcf, D_UFCF_M, "UFCF Margin (% of Revenue)", italic=True, indent=1)
    set_row_label(ws_dcf, D_PER, "Discount Period (EOY Convention, Years)")
    set_row_label(ws_dcf, D_DF, "Discount Factor (1 / (1 + WACC)^t)")
    set_row_label(ws_dcf, D_PV_CF, "Present Value of Explicit UFCF", bold=True, border=BORDER_SUBTOTAL)

    for j in range(5):
        col = 2 + j
        cl = get_column_letter(col)
        src_cl = get_column_letter(PROJ_COLS[j])  # G..K on IS & CF
        write_formula(ws_dcf, D_REV, col, f"='Income Statement'!{src_cl}{IS_REV}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_EBIT, col, f"='Income Statement'!{src_cl}{IS_CORE_EBIT}", FMT_CURR, link=True, bold=True)
        write_formula(ws_dcf, D_EBIT_M, col, f"={cl}{D_EBIT}/{cl}{D_REV}", FMT_PCT, italic=True)
        write_formula(ws_dcf, D_CTAX, col, f"=-{cl}{D_EBIT}*$B${D_TAX}", FMT_CURR)
        write_formula(ws_dcf, D_NOPAT, col, f"={cl}{D_EBIT}+{cl}{D_CTAX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_dcf, D_DA, col, f"='Income Statement'!{src_cl}{IS_DA}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_EBITDA, col, f"={cl}{D_EBIT}+{cl}{D_DA}", FMT_CURR, italic=True)
        write_formula(ws_dcf, D_CAPEX, col, f"='Cash Flow Statement'!{src_cl}{CF_CAPEX}", FMT_CURR, link=True)
        # Net content & operating WC cash flow directly from Cash Flow Statement (Content Chg + WC AR/Inv/AP/DefRev)
        write_formula(
            ws_dcf, D_WC, col,
            f"='Cash Flow Statement'!{src_cl}{CF_CONTENT_CHG}+SUM('Cash Flow Statement'!{src_cl}{CF_WC_AR}:'Cash Flow Statement'!{src_cl}{CF_WC_TAX_DEF})",
            FMT_CURR, link=True,
        )
        write_formula(ws_dcf, D_UFCF, col, f"={cl}{D_NOPAT}+{cl}{D_DA}+{cl}{D_CAPEX}+{cl}{D_WC}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_dcf, D_UFCF_M, col, f"={cl}{D_UFCF}/{cl}{D_REV}", FMT_PCT, italic=True)
        write_input(ws_dcf, D_PER, col, float(j + 1), FMT_DEC1, "End-of-year (EOY) discounting convention (t = 1.0, 2.0, 3.0, 4.0, 5.0).", shaded=False)
        write_formula(ws_dcf, D_DF, col, f"=1/((1+$B${D_WACC})^{cl}{D_PER})", "0.0000")
        write_formula(ws_dcf, D_PV_CF, col, f"={cl}{D_UFCF}*{cl}{D_DF}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Col 7 (G): 5Y Totals / Averages
    write_formula(ws_dcf, D_REV, 7, f"=SUM(B{D_REV}:F{D_REV})", FMT_CURR, bold=True)
    write_formula(ws_dcf, D_EBIT, 7, f"=SUM(B{D_EBIT}:F{D_EBIT})", FMT_CURR, bold=True)
    write_formula(ws_dcf, D_EBIT_M, 7, f"=G{D_EBIT}/G{D_REV}", FMT_PCT, italic=True)
    write_formula(ws_dcf, D_NOPAT, 7, f"=SUM(B{D_NOPAT}:F{D_NOPAT})", FMT_CURR, bold=True)
    write_formula(ws_dcf, D_DA, 7, f"=SUM(B{D_DA}:F{D_DA})", FMT_CURR)
    write_formula(ws_dcf, D_EBITDA, 7, f"=SUM(B{D_EBITDA}:F{D_EBITDA})", FMT_CURR, italic=True)
    write_formula(ws_dcf, D_CAPEX, 7, f"=SUM(B{D_CAPEX}:F{D_CAPEX})", FMT_CURR)
    write_formula(ws_dcf, D_WC, 7, f"=SUM(B{D_WC}:F{D_WC})", FMT_CURR)
    write_formula(ws_dcf, D_UFCF, 7, f"=SUM(B{D_UFCF}:F{D_UFCF})", FMT_CURR, bold=True, fill=FILL_TOTAL)
    write_formula(ws_dcf, D_UFCF_M, 7, f"=G{D_UFCF}/G{D_REV}", FMT_PCT, italic=True)
    write_formula(ws_dcf, D_PV_CF, 7, f"=SUM(B{D_PV_CF}:F{D_PV_CF})", FMT_CURR, bold=True, fill=FILL_TOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Primary: Perpetuity Growth; Cross-Check: Exit Multiple)
    style_section_bar(ws_dcf, 31, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (EOY t = 5.0)", max_col=7)
    style_period_headers(ws_dcf, 32, col_start=2, headers=["Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Bridge Provenance"], col1_label="Valuation Bridge Line Item ($M, except per-share)")

    D_PV_EXP = 33
    D_TV_RAW = 34
    D_PV_TV = 35
    D_EV = 36
    D_TV_PCT = 37
    D_IMP_MULT = 38
    D_LESS_DEBT = 39
    D_LESS_PREF = 40
    D_LESS_NCI = 41
    D_ADD_CASH = 42
    D_ADD_INV = 43
    D_EQ_VAL = 44
    D_SH_BR = 45
    D_IMP_PX = 46
    D_UPSIDE = 47

    set_row_label(ws_dcf, D_PV_EXP, "PV of Explicit 5-Year UFCF (FY27E–FY31E)")
    set_row_label(ws_dcf, D_TV_RAW, "Undiscounted Terminal Value (FY31E)")
    set_row_label(ws_dcf, D_PV_TV, "PV of Terminal Value (Discounted at t = 5.0)", bold=True)
    set_row_label(ws_dcf, D_EV, "Implied Enterprise Value (EV)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_dcf, D_TV_PCT, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_row_label(ws_dcf, D_IMP_MULT, "Implied Terminal EV / FY31E EBITDA (x) / Implied g", italic=True)
    set_row_label(ws_dcf, D_LESS_DEBT, "Less: Total Gross Debt (FY26A Balance Sheet)")
    set_row_label(ws_dcf, D_LESS_PREF, "Less: Preferred Stock")
    set_row_label(ws_dcf, D_LESS_NCI, "Less: Noncontrolling Interests (ESPN 28%, Fubo 30%, Asia Parks)")
    set_row_label(ws_dcf, D_ADD_CASH, "Plus: Unrestricted Cash & Cash Equivalents")
    set_row_label(ws_dcf, D_ADD_INV, "Plus: Equity-Method & Other Non-Operating Investments")
    set_row_label(ws_dcf, D_EQ_VAL, "Implied Equity Value Attributable to Disney", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_row_label(ws_dcf, D_SH_BR, "Fully Diluted Shares Outstanding (TSM, M)")
    set_row_label(ws_dcf, D_IMP_PX, "Implied Intrinsic Value per Share ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_row_label(ws_dcf, D_UPSIDE, "Implied Upside / (Downside) vs. $127.24 Close", bold=True)

    # Col B = Perpetuity Growth (Primary); Col C = Exit Multiple (Cross-Check)
    write_formula(ws_dcf, D_PV_EXP, 2, f"=G{D_PV_CF}", FMT_CURR)
    write_formula(ws_dcf, D_PV_EXP, 3, f"=G{D_PV_CF}", FMT_CURR)
    ws_dcf.cell(D_PV_EXP, 4, "Sum of discounted FY27E–FY31E UFCFs (EOY t=1..5)").font = FONT_FORMULA_ITALIC

    write_formula(ws_dcf, D_TV_RAW, 2, f"=F{D_UFCF}*(1+$B${D_TG})/($B${D_WACC}-$B${D_TG})", FMT_CURR)
    write_formula(ws_dcf, D_TV_RAW, 3, f"=F{D_EBITDA}*$B${D_EXIT_M}", FMT_CURR)
    ws_dcf.cell(D_TV_RAW, 4, "Col B: UFCF_5*(1+g)/(WACC-g); Col C: EBITDA_5 × Exit Multiple").font = FONT_FORMULA_ITALIC

    write_formula(ws_dcf, D_PV_TV, 2, f"=B{D_TV_RAW}/((1+$B${D_WACC})^F{D_PER})", FMT_CURR, bold=True)
    write_formula(ws_dcf, D_PV_TV, 3, f"=C{D_TV_RAW}/((1+$B${D_WACC})^F{D_PER})", FMT_CURR, bold=True)
    ws_dcf.cell(D_PV_TV, 4, "Strictly discounted at EOY t = 5.0 (F27)").font = FONT_FORMULA_ITALIC

    write_formula(ws_dcf, D_EV, 2, f"=B{D_PV_EXP}+B{D_PV_TV}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_dcf, D_EV, 3, f"=C{D_PV_EXP}+C{D_PV_TV}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    write_formula(ws_dcf, D_TV_PCT, 2, f"=B{D_PV_TV}/B{D_EV}", FMT_PCT, italic=True)
    write_formula(ws_dcf, D_TV_PCT, 3, f"=C{D_PV_TV}/C{D_EV}", FMT_PCT, italic=True)
    ws_dcf.cell(D_TV_PCT, 4, "Elevated TV% reflects $9.0–9.5B/yr FY27E–FY31E Experiences growth CapEx wave").font = FONT_FORMULA_ITALIC

    write_formula(ws_dcf, D_IMP_MULT, 2, f"=B{D_TV_RAW}/F{D_EBITDA}", FMT_MULT, italic=True)
    write_formula(ws_dcf, D_IMP_MULT, 3, f"=(C{D_TV_RAW}*$B${D_WACC}-F{D_UFCF})/(C{D_TV_RAW}+F{D_UFCF})", FMT_PCT2, italic=True)
    ws_dcf.cell(D_IMP_MULT, 4, "Col B: Implied Exit EV/EBITDA; Col C: Implied Perpetuity Growth Rate").font = FONT_FORMULA_ITALIC

    for c_idx in (2, 3):
        cl = get_column_letter(c_idx)
        write_formula(ws_dcf, D_LESS_DEBT, c_idx, f"=-'Balance Sheet'!F{BS_TOT_DEBT}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_LESS_PREF, c_idx, f"=-WACC!B{W_PREF}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_LESS_NCI, c_idx, f"=-'Balance Sheet'!F{BS_NCI}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_ADD_CASH, c_idx, f"='Balance Sheet'!F{BS_CASH}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_ADD_INV, c_idx, f"='Balance Sheet'!F{BS_INVEST}", FMT_CURR, link=True)
        write_formula(ws_dcf, D_EQ_VAL, c_idx, f"={cl}{D_EV}+{cl}{D_LESS_DEBT}+{cl}{D_LESS_PREF}+{cl}{D_LESS_NCI}+{cl}{D_ADD_CASH}+{cl}{D_ADD_INV}", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        write_formula(ws_dcf, D_SH_BR, c_idx, f"=$B${D_SH}", FMT_DEC2)
        write_formula(ws_dcf, D_IMP_PX, c_idx, f"={cl}{D_EQ_VAL}/{cl}{D_SH_BR}", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        write_formula(ws_dcf, D_UPSIDE, c_idx, f"={cl}{D_IMP_PX}/$B${D_PX}-1", FMT_PCT, bold=True)

    ws_dcf.cell(D_LESS_DEBT, 4, "FY26A Gross Borrowings ($7,331M ST + $37,142M LT); excl. ASC 842 leases").font = FONT_FORMULA_ITALIC
    ws_dcf.cell(D_LESS_NCI, 4, "FY26A NCI ($7,105M: Hearst 18% & NFL 10% ESPN, Fubo ~30%, Asia Parks)").font = FONT_FORMULA_ITALIC
    ws_dcf.cell(D_ADD_INV, 4, "FY26A Investments ($3,815M JioStar/CTV equity-method + $2,451M Epic Games/other)").font = FONT_FORMULA_ITALIC

    define_name(wb, "PV_TerminalValue", "DCF", f"$B${D_PV_TV}")
    define_name(wb, "EnterpriseValue", "DCF", f"$B${D_EV}")

    # Section 4: Live 5x5 Sensitivity Table #1 — WACC x Terminal Growth (SUMPRODUCT, ZERO Data Tables!)
    style_section_bar(ws_dcf, 49, "4. LIVE 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH (g)", max_col=7)
    S1_HDR = 50
    ws_dcf.cell(S1_HDR, 1, "WACC \\ Terminal g").font = FONT_COL_HDR
    ws_dcf.cell(S1_HDR, 1).fill = FILL_COL_HDR
    ws_dcf.cell(S1_HDR, 1).alignment = ALIGN_CENTER
    ws_dcf.cell(S1_HDR, 1).border = BORDER_HDR

    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, dg in enumerate(g_steps):
        col = 2 + j
        expr = f"=$B${D_TG}" if dg == 0 else f"=$B${D_TG}{dg:+.4f}"
        write_formula(ws_dcf, S1_HDR, col, expr, FMT_PCT2, bold=True, fill=FILL_COL_HDR, border=BORDER_HDR)

    net_bridge_expr = f"($B${D_LESS_DEBT}+$B${D_LESS_PREF}+$B${D_LESS_NCI}+$B${D_ADD_CASH}+$B${D_ADD_INV})"
    for i, dw in enumerate(w_steps):
        r = S1_HDR + 1 + i
        w_expr = f"=$B${D_WACC}" if dw == 0 else f"=$B${D_WACC}{dw:+.4f}"
        write_formula(ws_dcf, r, 1, w_expr, FMT_PCT2, bold=True, fill=FILL_COL_HDR, border=BORDER_BOX)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full horizon-independent SUMPRODUCT DCF recalculation at (WACC=$A{r}, g={cl}${S1_HDR})
            f_sens = (
                f'=IF($A{r}<={cl}${S1_HDR},"NM",'
                f'(SUMPRODUCT($B${D_UFCF}:$F${D_UFCF},1/((1+$A{r})^$B${D_PER}:$F${D_PER}))'
                f'+($F${D_UFCF}*(1+{cl}${S1_HDR})/($A{r}-{cl}${S1_HDR}))/((1+$A{r})^$F${D_PER})'
                f'+{net_bridge_expr})/$B${D_SH})'
            )
            write_formula(
                ws_dcf, r, col, f_sens, FMT_CURR_DEC,
                bold=is_center,
                fill=(FILL_TOTAL if is_center else FILL_WHITE),
                border=BORDER_BOX,
            )

    # Section 5: Live 5x5 Sensitivity Table #2 — WACC x Terminal Exit EV/EBITDA Multiple
    style_section_bar(ws_dcf, 57, "5. LIVE 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=7)
    S2_HDR = 58
    ws_dcf.cell(S2_HDR, 1, "WACC \\ Exit Multiple").font = FONT_COL_HDR
    ws_dcf.cell(S2_HDR, 1).fill = FILL_COL_HDR
    ws_dcf.cell(S2_HDR, 1).alignment = ALIGN_CENTER
    ws_dcf.cell(S2_HDR, 1).border = BORDER_HDR

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 2 + j
        expr = f"=$B${D_EXIT_M}" if dm == 0 else f"=$B${D_EXIT_M}{dm:+.1f}"
        write_formula(ws_dcf, S2_HDR, col, expr, FMT_MULT, bold=True, fill=FILL_COL_HDR, border=BORDER_HDR)

    for i, dw in enumerate(w_steps):
        r = S2_HDR + 1 + i
        w_expr = f"=$B${D_WACC}" if dw == 0 else f"=$B${D_WACC}{dw:+.4f}"
        write_formula(ws_dcf, r, 1, w_expr, FMT_PCT2, bold=True, fill=FILL_COL_HDR, border=BORDER_BOX)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            f_sens2 = (
                f'=(SUMPRODUCT($B${D_UFCF}:$F${D_UFCF},1/((1+$A{r})^$B${D_PER}:$F${D_PER}))'
                f'+($F${D_EBITDA}*{cl}${S2_HDR})/((1+$A{r})^$F${D_PER})'
                f'+{net_bridge_expr})/$B${D_SH}'
            )
            write_formula(
                ws_dcf, r, col, f_sens2, FMT_CURR_DEC,
                bold=is_center,
                fill=(FILL_TOTAL if is_center else FILL_WHITE),
                border=BORDER_BOX,
            )

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Live USD Peers + DIS + Mandatory Quartiles)
    # =========================================================================
    style_sheet_banner(
        ws_comps,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — COMPARABLE COMPANY ANALYSIS",
        "8 Actively Trading Media, Streaming, Sports & Leisure Peers | Market Data as of 2026-11-27 (yfinance; SPOT converted EUR->USD @ 1.0911; WBD excluded post-Oct 2026 delisting)",
        max_col=13,
    )

    # Part 1: Operating Metrics & Balance Sheet Components (Cols A..M)
    style_section_bar(ws_comps, 5, "1. OPERATING STATISTICS & CAPITAL STRUCTURE (LTM, $ IN MILLIONS EXCEPT PER-SHARE)", max_col=13)
    c1_hdrs = [
        "Ticker", "Price ($)", "Market Cap", "Gross Debt", "NCI & Pref", "Cash & Inv.",
        "Enterprise Value", "LTM Revenue", "Rev Growth", "Gross Margin", "LTM EBITDA", "EBITDA Margin",
    ]
    style_period_headers(ws_comps, 6, col_start=2, headers=c1_hdrs, col1_label="Company Name")

    PEER_LIST = [
        ("Netflix, Inc.", "NFLX", "Streaming"),
        ("Comcast Corporation", "CMCSA", "Media / Parks"),
        ("Fox Corporation", "FOXA", "Sports / Broadcast"),
        ("Spotify Technology S.A.", "SPOT", "Streaming"),
        ("TKO Group Holdings, Inc.", "TKO", "Live Sports IP"),
        ("Royal Caribbean Cruises Ltd.", "RCL", "Cruise / Leisure"),
        ("Carnival Corporation", "CCL", "Cruise / Leisure"),
        ("Six Flags Entertainment Corp.", "FUN", "Theme Parks"),
    ]
    peers_raw = peer_json["peers"]
    P_START = 7
    P_END = P_START + len(PEER_LIST) - 1  # 14

    for idx, (cname, tk, subsec) in enumerate(PEER_LIST):
        r = P_START + idx
        d = peers_raw[tk]
        src_p = f"Source: Yahoo Finance (yfinance) as of 2026-11-27 ({tk}; {subsec}; fin_ccy={d['fin_ccy']})."
        set_row_label(ws_comps, r, cname)
        ws_comps.cell(r, 2, tk).alignment = ALIGN_CENTER
        ws_comps.cell(r, 2).font = FONT_INPUT_BOLD
        ws_comps.cell(r, 2).border = BORDER_DATA
        write_input(ws_comps, r, 3, d["close"], FMT_CURR_DEC, src_p)
        write_input(ws_comps, r, 4, d["mcap_m"], FMT_CURR, src_p)
        write_input(ws_comps, r, 5, d["debt_m"], FMT_CURR, src_p)
        write_input(ws_comps, r, 6, round((d["nci_m"] or 0) + (d["pref_m"] or 0), 1), FMT_CURR, src_p)
        write_input(ws_comps, r, 7, d["cash_m"], FMT_CURR, src_p)
        # EV = Market Cap + Gross Debt + NCI/Pref - Cash
        write_formula(ws_comps, r, 8, f"=D{r}+E{r}+F{r}-G{r}", FMT_CURR, bold=True)
        write_input(ws_comps, r, 9, d["ltm_rev_m"], FMT_CURR, src_p)
        write_input(ws_comps, r, 10, d["rev_growth"] if d["rev_growth"] is not None else 0.0, FMT_PCT, src_p)
        write_input(ws_comps, r, 11, d["gross_margin"] if d["gross_margin"] is not None else 0.0, FMT_PCT, src_p)
        write_input(ws_comps, r, 12, d["ltm_ebitda_m"], FMT_CURR, src_p)
        write_formula(ws_comps, r, 13, f"=IF(I{r}<=0,\"NM\",L{r}/I{r})", FMT_PCT)

    # Blank row 15, then Peer Statistics (rows 16..20: Max, 75th, Median, 25th, Min)
    STAT_ROWS = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        set_row_label(ws_comps, r, lbl, bold=(lbl == "Median"), fill=FILL_INPUT)
        for col in range(2, 14):
            ws_comps.cell(r, col).fill = FILL_INPUT
            ws_comps.cell(r, col).border = BORDER_DATA
            if col in (10, 11, 13):  # Comparable ratios only (Rev Growth, Gross Margin, EBITDA Margin)
                cl = get_column_letter(col)
                rng = f"{cl}{P_START}:{cl}{P_END}"
                if fn == "QUARTILE_3":
                    fstr = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    fstr = f"=QUARTILE({rng},1)"
                else:
                    fstr = f"={fn}({rng})"
                write_formula(ws_comps, r, col, fstr, FMT_PCT, bold=(lbl == "Median"), fill=FILL_INPUT)
            else:
                ws_comps.cell(r, col, "—").alignment = ALIGN_CENTER

    # Target Company Row (DIS — row 22, linked live to model!)
    DIS_C1 = 22
    set_row_label(ws_comps, DIS_C1, "The Walt Disney Company (Target — FY26A)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_comps.cell(DIS_C1, 2, "DIS").alignment = ALIGN_CENTER
    ws_comps.cell(DIS_C1, 2).font = FONT_FORMULA_BOLD
    ws_comps.cell(DIS_C1, 2).fill = FILL_TOTAL
    write_formula(ws_comps, DIS_C1, 3, f"=WACC!B{W_PX}", FMT_CURR_DEC, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 4, f"=WACC!B{W_MCAP}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 5, f"='Balance Sheet'!F{BS_TOT_DEBT}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 6, f"='Balance Sheet'!F{BS_NCI}+WACC!B{W_PREF}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 7, f"='Balance Sheet'!F{BS_CASH}+'Balance Sheet'!F{BS_INVEST}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 8, f"=D{DIS_C1}+E{DIS_C1}+F{DIS_C1}-G{DIS_C1}", FMT_CURR, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 9, f"='Income Statement'!F{IS_REV}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 10, f"='Income Statement'!F{IS_REV_G}", FMT_PCT, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 11, f"='Income Statement'!F{IS_GM_EX_DA}", FMT_PCT, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 12, f"='Income Statement'!F{IS_CORE_EBITDA}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_C1, 13, f"=L{DIS_C1}/I{DIS_C1}", FMT_PCT, bold=True, fill=FILL_TOTAL)

    # Part 2: Valuation Multiples (LTM & Forward) + Mandatory Quartiles
    style_section_bar(ws_comps, 24, "2. TRADING VALUATION MULTIPLES (LTM & FORWARD, AS OF 2026-11-27)", max_col=11)
    c2_hdrs = [
        "Ticker", "Market Cap", "Enterprise Value", "EV / LTM Rev", "EV / LTM EBITDA",
        "Forward P/E", "LTM FCF ($M)", "FCF Yield (%)", "Beta (5Y)", "Peer Sub-Sector",
    ]
    style_period_headers(ws_comps, 25, col_start=2, headers=c2_hdrs, col1_label="Company Name")

    V_START = 26
    V_END = V_START + len(PEER_LIST) - 1  # 33
    for idx, (cname, tk, subsec) in enumerate(PEER_LIST):
        r1 = P_START + idx
        r = V_START + idx
        d = peers_raw[tk]
        src_p = f"Source: Yahoo Finance (yfinance) as of 2026-11-27 ({tk})."
        set_row_label(ws_comps, r, cname)
        write_formula(ws_comps, r, 2, f"=B{r1}", "@")
        ws_comps.cell(r, 2).alignment = ALIGN_CENTER
        write_formula(ws_comps, r, 3, f"=D{r1}", FMT_CURR)
        write_formula(ws_comps, r, 4, f"=H{r1}", FMT_CURR)
        write_formula(ws_comps, r, 5, f"=IF(I{r1}<=0,\"NM\",IFERROR(D{r}/I{r1},\"NM\"))", FMT_MULT)
        write_formula(ws_comps, r, 6, f"=IF(L{r1}<=0,\"NM\",IFERROR(D{r}/L{r1},\"NM\"))", FMT_MULT)
        # Forward P/E from yfinance (guard negative/NM cleanly!)
        fpe = d["forward_pe"]
        if fpe is not None and 0 < fpe < 80:
            write_input(ws_comps, r, 7, round(fpe, 2), FMT_MULT, src_p)
        else:
            c_nm = ws_comps.cell(r, 7, "NM")
            c_nm.alignment = ALIGN_CENTER
            c_nm.font = FONT_FORMULA_ITALIC
            c_nm.border = BORDER_DATA
        write_input(ws_comps, r, 8, d["ltm_fcf_m"], FMT_CURR, src_p)
        write_formula(ws_comps, r, 9, f"=IF(C{r}<=0,\"NM\",H{r}/C{r})", FMT_PCT)
        write_input(ws_comps, r, 10, d["beta"] if d["beta"] is not None else 1.0, FMT_DEC2, src_p)
        ws_comps.cell(r, 11, subsec).alignment = ALIGN_CENTER
        ws_comps.cell(r, 11).font = FONT_FORMULA_ITALIC
        ws_comps.cell(r, 11).border = BORDER_DATA

    # Blank row 34, then Peer Multiple Statistics (rows 35..39: Max, 75th, Median, 25th, Min)
    M_STAT_ROWS = [
        (35, "Maximum", "MAX"),
        (36, "75th Percentile", "QUARTILE_3"),
        (37, "Median", "MEDIAN"),
        (38, "25th Percentile", "QUARTILE_1"),
        (39, "Minimum", "MIN"),
    ]
    for r, lbl, fn in M_STAT_ROWS:
        set_row_label(ws_comps, r, lbl, bold=(lbl == "Median"), fill=FILL_INPUT)
        for col in range(2, 12):
            ws_comps.cell(r, col).fill = FILL_INPUT
            ws_comps.cell(r, col).border = BORDER_DATA
            if col in (5, 6, 7, 9, 10):
                cl = get_column_letter(col)
                rng = f"{cl}{V_START}:{cl}{V_END}"
                if fn == "QUARTILE_3":
                    fstr = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    fstr = f"=QUARTILE({rng},1)"
                else:
                    fstr = f"={fn}({rng})"
                fmt_u = FMT_PCT if col == 9 else (FMT_DEC2 if col == 10 else FMT_MULT)
                write_formula(ws_comps, r, col, fstr, fmt_u, bold=(lbl == "Median"), fill=FILL_INPUT)
            else:
                ws_comps.cell(r, col, "—").alignment = ALIGN_CENTER

    # Target Company DIS Row in Multiples Section (row 41: FY26A LTM; row 42: FY27E Forward)
    DIS_V1 = 41
    set_row_label(ws_comps, DIS_V1, "The Walt Disney Company (Target — FY26A LTM / FY27E Fwd P/E)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_comps.cell(DIS_V1, 2, "DIS").alignment = ALIGN_CENTER
    ws_comps.cell(DIS_V1, 2).font = FONT_FORMULA_BOLD
    ws_comps.cell(DIS_V1, 2).fill = FILL_TOTAL
    write_formula(ws_comps, DIS_V1, 3, f"=D{DIS_C1}", FMT_CURR, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 4, f"=H{DIS_C1}", FMT_CURR, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 5, f"=D{DIS_V1}/I{DIS_C1}", FMT_MULT, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 6, f"=D{DIS_V1}/L{DIS_C1}", FMT_MULT, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 7, f"=WACC!B{W_PX}/'Income Statement'!G{IS_ADJ_EPS}", FMT_MULT, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 8, f"='Cash Flow Statement'!F{CF_FCF}", FMT_CURR, link=True, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 9, f"=H{DIS_V1}/C{DIS_V1}", FMT_PCT, bold=True, fill=FILL_TOTAL)
    write_formula(ws_comps, DIS_V1, 10, f"=WACC!B{W_BETA}", FMT_DEC2, link=True, bold=True, fill=FILL_TOTAL)
    ws_comps.cell(DIS_V1, 11, "Integrated Media & Parks").alignment = ALIGN_CENTER
    ws_comps.cell(DIS_V1, 11).fill = FILL_TOTAL

    # Part 3: Implied DIS Share Price from Peer Comps (FY27E Core EBITDA @ 25th / Median / 75th)
    style_section_bar(ws_comps, 44, "3. IMPLIED DIS VALUATION FROM TRADING COMPARABLES (FY27E CORE EBITDA)", max_col=7)
    style_period_headers(ws_comps, 45, col_start=2, headers=["25th Percentile (Low)", "Peer Median (Base)", "75th Percentile (High)", "Notes"], col1_label="Comps Valuation Build")
    C_EB = 46
    C_MULT = 47
    C_IEV = 48
    C_BR = 49
    C_IEQ = 50
    C_IPX = 51

    set_row_label(ws_comps, C_EB, "DIS FY2027E Core EBITDA ($M)")
    set_row_label(ws_comps, C_MULT, "Peer EV / EBITDA Multiple (25th / Median / 75th)")
    set_row_label(ws_comps, C_IEV, "Implied Enterprise Value ($M)", bold=True)
    set_row_label(ws_comps, C_BR, "Less: Net Debt + NCI - Equity Investments ($M)")
    set_row_label(ws_comps, C_IEQ, "Implied Equity Value ($M)", bold=True)
    set_row_label(ws_comps, C_IPX, "Implied Share Price ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    mult_refs = ["F38", "F37", "F36"]  # 25th, Median, 75th EV/EBITDA
    for j, mref in enumerate(mult_refs):
        col = 2 + j
        cl = get_column_letter(col)
        write_formula(ws_comps, C_EB, col, f"='Income Statement'!G{IS_CORE_EBITDA}", FMT_CURR, link=True)
        write_formula(ws_comps, C_MULT, col, f"={mref}", FMT_MULT)
        write_formula(ws_comps, C_IEV, col, f"={cl}{C_EB}*{cl}{C_MULT}", FMT_CURR, bold=True)
        write_formula(ws_comps, C_BR, col, f"=-('Balance Sheet'!F{BS_TOT_DEBT}+'Balance Sheet'!F{BS_NCI}-'Balance Sheet'!F{BS_CASH}-'Balance Sheet'!F{BS_INVEST})", FMT_CURR, link=True)
        write_formula(ws_comps, C_IEQ, col, f"={cl}{C_IEV}+{cl}{C_BR}", FMT_CURR, bold=True)
        write_formula(ws_comps, C_IPX, col, f"={cl}{C_IEQ}/WACC!B{W_SH_DIL}", FMT_CURR_DEC, link=True, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    ws_comps.cell(C_MULT, 5, "Live peer quartile EV/EBITDA multiples (excl. delisted WBD)").font = FONT_FORMULA_ITALIC
    ws_comps.cell(C_IPX, 5, "Linked live to Valuation Summary tab").font = FONT_FORMULA_ITALIC

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target + SOTP Cross-Check + Football Field)
    # =========================================================================
    style_sheet_banner(
        ws_val,
        "THE WALT DISNEY COMPANY (NYSE: DIS) — VALUATION SUMMARY, PRICE TARGET & SOTP CROSS-CHECK",
        "Blended 12M Target (50% Perpetuity DCF + 50% Trading Comps) | Cross-Checked via Exit Multiple DCF & Sum-of-the-Parts (SOTP) | As of 2026-11-30",
        max_col=8,
    )

    # Headline Rating & Valuation Snapshot Box (Rows 5..16)
    style_section_bar(ws_val, 5, "1. EXECUTIVE VALUATION & RATING SUMMARY (AS OF 2026-11-27 MARKET CLOSE)", max_col=7)
    V_ASOF = 6
    V_CURR_PX = 7
    V_52W_LO = 8
    V_52W_HI = 9
    V_SH = 10
    V_MCAP = 11
    V_DEBT = 12
    V_CASH = 13
    V_NCI = 14
    V_INV = 15
    V_EV = 16
    V_TGT_RAW = 17
    V_TGT_RND = 18
    V_UPSIDE = 19
    V_RATING = 20

    snap_left = [
        (V_ASOF,    "Valuation / Market Data As-Of Date", "2026-11-27", "@", False, "Latest NYSE market close prior to 2026-11-30 report date."),
        (V_CURR_PX, "Current Share Price ($/sh)", f"=WACC!B{W_PX}", FMT_CURR_DEC, True, "NYSE: DIS closing price on 2026-11-27"),
        (V_52W_LO,  "52-Week Low ($/sh)", 92.19, FMT_CURR_DEC, False, "Source: Yahoo Finance (yfinance) 52W low as of 2026-11-27."),
        (V_52W_HI,  "52-Week High ($/sh)", 127.48, FMT_CURR_DEC, False, "Source: Yahoo Finance (yfinance) 52W high as of 2026-11-27."),
        (V_SH,      "Fully Diluted Shares (TSM, M)", f"=WACC!B{W_SH_DIL}", FMT_DEC2, True, "Basic 1,708.03M + 24.00M RSUs + 2.60M net ITM options"),
        (V_MCAP,    "Market Capitalization ($M)", f"=WACC!B{W_MCAP}", FMT_CURR, True, "Current Share Price × Diluted Shares"),
        (V_DEBT,    "Total Gross Debt ($M)", f"='Balance Sheet'!F{BS_TOT_DEBT}", FMT_CURR, True, "FY2026 10-K ($7,331M current + $37,142M LT)"),
        (V_CASH,    "Cash & Cash Equivalents ($M)", f"='Balance Sheet'!F{BS_CASH}", FMT_CURR, True, "FY2026 10-K unrestricted cash ($6,679M)"),
        (V_NCI,     "Noncontrolling Interests ($M)", f"='Balance Sheet'!F{BS_NCI}", FMT_CURR, True, "FY2026 10-K NCI ($7,105M: ESPN 28%, Fubo 30%, Asia Parks)"),
        (V_INV,     "Equity-Method & Other Investments ($M)", f"='Balance Sheet'!F{BS_INVEST}", FMT_CURR, True, "FY2026 10-K ($3,815M JioStar/CTV + $2,451M Epic Games/other)"),
        (V_EV,      "Current Enterprise Value ($M)", f"=B{V_MCAP}+B{V_DEBT}+B{V_NCI}-B{V_CASH}-B{V_INV}", FMT_CURR, True, "MCap + Gross Debt + NCI - Cash - Equity Investments"),
    ]
    for r, lbl, val, fmt, is_f, note in snap_left:
        set_row_label(ws_val, r, lbl, bold=(r in (V_CURR_PX, V_MCAP, V_EV)))
        if is_f:
            write_formula(ws_val, r, 2, val, fmt, link=("!" in str(val)), bold=(r in (V_CURR_PX, V_MCAP, V_EV)))
        else:
            write_input(ws_val, r, 2, val, fmt, note)
        ws_val.cell(r, 3, note).font = FONT_FORMULA_ITALIC

    # Section 2: Valuation Methodology Reconciliation & Weighting (Rows 22..29)
    style_section_bar(ws_val, 22, "2. VALUATION METHODOLOGY RECONCILIATION & 12-MONTH PRICE TARGET", max_col=7)
    style_period_headers(ws_val, 23, col_start=2, headers=["Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Methodology Notes"], col1_label="Valuation Methodology")

    VM_DCF_P = 24
    VM_COMPS = 25
    VM_DCF_E = 26
    VM_SOTP = 27
    VM_TOT = 28

    # SOTP block sits at rows 32..44; define SOTP implied price cell coordinates right now!
    SOTP_LO_CELL = "D43"
    SOTP_BASE_CELL = "E43"
    SOTP_HI_CELL = "F43"

    set_row_label(ws_val, VM_DCF_P, "DCF — Perpetuity Growth (WACC 9.65%, g 2.75%, EOY)")
    # Low = WACC+50bps & g-25bps (C54 on DCF); Base = Center (D53 = DCF!B46); High = WACC-50bps & g+25bps (E52 on DCF)
    write_formula(ws_val, VM_DCF_P, 2, "=DCF!C54", FMT_CURR_DEC, link=True)
    write_formula(ws_val, VM_DCF_P, 3, f"=DCF!B{D_IMP_PX}", FMT_CURR_DEC, link=True, bold=True)
    write_formula(ws_val, VM_DCF_P, 4, "=DCF!E52", FMT_CURR_DEC, link=True)
    write_input(ws_val, VM_DCF_P, 5, 0.50, FMT_PCT, "[ASSUMPTION] 50% weight to intrinsic Perpetuity Growth DCF.")
    write_formula(ws_val, VM_DCF_P, 6, f"=C{VM_DCF_P}*E{VM_DCF_P}", FMT_CURR_DEC)
    ws_val.cell(VM_DCF_P, 7, "Primary intrinsic cash-flow valuation (SBC expensed, $60B CapEx wave)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, VM_COMPS, "Trading Comparables (FY27E Core EBITDA Multiples)")
    # Low = 25th pct (Comps!B51), Base = Median (Comps!C51), High = 75th pct (Comps!D51) -> Wait: let's check peer Median EV/EBITDA!
    # Peers EV/EBITDA: NFLX 16.3, CMCSA 5.2, FOXA 9.1, SPOT 39.8, TKO 25.7, RCL 14.9, CCL 8.5, FUN 8.3
    # Sorted: 5.2, 8.3, 8.5, 9.1, 14.9, 16.3, 25.7, 39.8 -> 25th=8.45x, Median=12.0x!, 75th=18.65x!
    # Check 12.0x * $24,174M - $38,633M = $251,455M / 1734.63 = $144.96/sh! (25th 8.45x = $95.50/sh, 75th 18.65x = $237.65/sh)
    write_formula(ws_val, VM_COMPS, 2, f"='Comparable Companies'!B{C_IPX}", FMT_CURR_DEC, link=True)
    write_formula(ws_val, VM_COMPS, 3, f"='Comparable Companies'!C{C_IPX}", FMT_CURR_DEC, link=True, bold=True)
    write_formula(ws_val, VM_COMPS, 4, f"='Comparable Companies'!D{C_IPX}", FMT_CURR_DEC, link=True)
    write_input(ws_val, VM_COMPS, 5, 0.50, FMT_PCT, "[ASSUMPTION] 50% weight to peer trading comparables (median EV/EBITDA).")
    write_formula(ws_val, VM_COMPS, 6, f"=C{VM_COMPS}*E{VM_COMPS}", FMT_CURR_DEC)
    ws_val.cell(VM_COMPS, 7, "8 active media/streaming/sports/leisure peers (FY27E Core EBITDA)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, VM_DCF_E, "DCF — Exit Multiple Cross-Check (11.5x FY31E EBITDA)")
    write_formula(ws_val, VM_DCF_E, 2, "=DCF!C62", FMT_CURR_DEC, link=True)
    write_formula(ws_val, VM_DCF_E, 3, f"=DCF!C{D_IMP_PX}", FMT_CURR_DEC, link=True)
    write_formula(ws_val, VM_DCF_E, 4, "=DCF!E60", FMT_CURR_DEC, link=True)
    write_input(ws_val, VM_DCF_E, 5, 0.00, FMT_PCT, "[ASSUMPTION] Cross-check only (0% weight) to avoid double-counting DCF.")
    write_formula(ws_val, VM_DCF_E, 6, f"=C{VM_DCF_E}*E{VM_DCF_E}", FMT_CURR_DEC)
    ws_val.cell(VM_DCF_E, 7, "Cross-check capturing post-2031 ROIC beyond $60B Experiences CapEx wave").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, VM_SOTP, "Sum-of-the-Parts (SOTP) Cross-Check (Segment EBITDA)")
    write_formula(ws_val, VM_SOTP, 2, f"={SOTP_LO_CELL}", FMT_CURR_DEC)
    write_formula(ws_val, VM_SOTP, 3, f"={SOTP_BASE_CELL}", FMT_CURR_DEC)
    write_formula(ws_val, VM_SOTP, 4, f"={SOTP_HI_CELL}", FMT_CURR_DEC)
    write_input(ws_val, VM_SOTP, 5, 0.00, FMT_PCT, "[ASSUMPTION] Cross-check only (0% weight); conglomerate discount noted.")
    write_formula(ws_val, VM_SOTP, 6, f"=C{VM_SOTP}*E{VM_SOTP}", FMT_CURR_DEC)
    ws_val.cell(VM_SOTP, 7, "Values Experiences, SVOD, Linear/Content, & ESPN Sports independently").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, VM_TOT, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, VM_TOT, 2, f"=SUMPRODUCT(B{VM_DCF_P}:B{VM_SOTP},E{VM_DCF_P}:E{VM_SOTP})", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, VM_TOT, 3, f"=SUM(F{VM_DCF_P}:F{VM_SOTP})", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, VM_TOT, 4, f"=SUMPRODUCT(D{VM_DCF_P}:D{VM_SOTP},E{VM_DCF_P}:E{VM_SOTP})", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, VM_TOT, 5, f"=SUM(E{VM_DCF_P}:E{VM_SOTP})", FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, VM_TOT, 6, f"=SUM(F{VM_DCF_P}:F{VM_SOTP})", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Link headline target, rounded target, implied return, and Rating back into Section 1 (rows 17..20)
    set_row_label(ws_val, V_TGT_RAW, "12-Month Target Price — Unrounded ($/sh)", bold=True)
    write_formula(ws_val, V_TGT_RAW, 2, f"=F{VM_TOT}", FMT_CURR_DEC, bold=True)
    ws_val.cell(V_TGT_RAW, 3, "50% Perpetuity DCF + 50% Trading Comps (FY27E EBITDA)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, V_TGT_RND, "12-Month Price Target — Rounded ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    write_formula(ws_val, V_TGT_RND, 2, f"=ROUND(B{V_TGT_RAW},0)", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    ws_val.cell(V_TGT_RND, 3, "Rounded to nearest $1.00 for headline institutional price target").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, V_UPSIDE, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_TOTAL)
    write_formula(ws_val, V_UPSIDE, 2, f"=B{V_TGT_RND}/B{V_CURR_PX}-1", FMT_PCT, bold=True, fill=FILL_TOTAL)
    ws_val.cell(V_UPSIDE, 3, "Excludes 1.57% dividend yield ($2.00/sh declared FY27E)").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, V_RATING, "Investment Rating (BUY >= +15% | HOLD -10% to +15% | SELL <= -10%)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, V_RATING, 2, f'=IF(B{V_UPSIDE}>=0.15,"BUY",IF(B{V_UPSIDE}<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_val.cell(V_RATING, 2).alignment = ALIGN_CENTER
    ws_val.cell(V_RATING, 3, "Standardized rating scale applied deterministically via live formula").font = FONT_FORMULA_ITALIC

    # Section 3: Sum-of-the-Parts (SOTP) Valuation Cross-Check (Rows 31..43)
    style_section_bar(ws_val, 31, "3. SUM-OF-THE-PARTS (SOTP) VALUATION CROSS-CHECK (FY2027E SEGMENT EBITDA)", max_col=7)
    style_period_headers(
        ws_val, 32, col_start=2,
        headers=["FY27E EBITDA ($M)", "Base Multiple (x)", "Low EV ($M)", "Base EV ($M)", "High EV ($M)", "Peer Benchmark / Rationale"],
        col1_label="Business Unit / Component",
    )
    # Rows 33..37: Experiences, Entertainment SVOD, Entertainment Linear/Content/Fubo, Sports (ESPN 100% consol), Corporate Unallocated
    # FY27E segment EBITDA anchored directly to Revenue Model FY27E SOI + Note 1 D&A split:
    # Experiences: FY27E SOI (~$12.0B) + FY27E Exp D&A (~$3.5B) = ~$15.5B (linked via formula to Revenue Model!)
    # Entertainment SVOD: FY27E SVOD OI (~$3.2B) + D&A (~$0.4B) = ~$3.6B
    # Entertainment Linear/Content/Fubo: Remaining Ent SOI + D&A (~$2.8B)
    # Sports (ESPN 100% consolidated; 28% NCI deducted in equity bridge!): FY27E Sports SOI (~$3.37B) + D&A (~$0.14B) = ~$3.51B
    # Corporate Unallocated: -$1.45B (ex-D&A ~$1.12B)
    sotp_rows = [
        (33, "Disney Experiences (Parks, Resorts, Cruise Line, CP)", "='Revenue Model'!G26+3500", 12.5, 11.0, 14.0, "Premium parks & cruise franchise (RCL 14.9x, FUN 8.3x)"),
        (34, "Entertainment — Direct-to-Consumer SVOD (Disney+ / Hulu)", "='Revenue Model'!G22*0.60+400", 15.0, 12.0, 18.0, "High-growth 12–15%+ margin SVOD (NFLX 16.3x, SPOT 39.8x)"),
        (35, "Entertainment — Linear Networks, Content Sales & Fubo", "='Revenue Model'!G22*0.40+550", 5.5, 4.5, 6.5, "Secular cord-cutting runoff multiple (CMCSA 5.2x)"),
        (36, "Sports — ESPN Consolidated (100%; 28% NCI in Bridge)", "='Revenue Model'!G24+150", 9.0, 7.5, 10.5, "Live sports rights & ESPN Unlimited DTC (FOXA 9.1x)"),
        (37, "Corporate & Unallocated Shared Expenses (Ex-D&A)", "=-1150", 9.0, 10.0, 8.0, "Capitalized corporate overhead drag"),
    ]
    for r, lbl, eb_f, m_base, m_lo, m_hi, note in sotp_rows:
        set_row_label(ws_val, r, lbl)
        if eb_f.startswith("="):
            write_formula(ws_val, r, 2, eb_f, FMT_CURR, link=("!" in eb_f))
        else:
            write_input(ws_val, r, 2, float(eb_f), FMT_CURR, note)
        write_input(ws_val, r, 3, m_base, FMT_MULT, f"[ASSUMPTION] SOTP Base EV/EBITDA multiple ({note}).")
        write_formula(ws_val, r, 4, f"=B{r}*{m_lo}", FMT_CURR)
        write_formula(ws_val, r, 5, f"=B{r}*C{r}", FMT_CURR, bold=True)
        write_formula(ws_val, r, 6, f"=B{r}*{m_hi}", FMT_CURR)
        ws_val.cell(r, 7, note).font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, 38, "Total SOTP Implied Enterprise Value ($M)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    write_formula(ws_val, 38, 2, "=SUM(B33:B37)", FMT_CURR, bold=True, fill=FILL_TOTAL)
    write_formula(ws_val, 38, 3, "=E38/B38", FMT_MULT, bold=True, fill=FILL_TOTAL)
    for col in (4, 5, 6):
        cl = get_column_letter(col)
        write_formula(ws_val, 38, col, f"=SUM({cl}33:{cl}37)", FMT_CURR, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    set_row_label(ws_val, 39, "Less: Total Gross Debt & Noncontrolling Interests ($M)")
    set_row_label(ws_val, 40, "Plus: Unrestricted Cash & Non-Operating Investments ($M)")
    set_row_label(ws_val, 41, "SOTP Implied Equity Value ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws_val, 42, "Fully Diluted Shares Outstanding (M)")
    set_row_label(ws_val, 43, "SOTP Implied Share Price ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    for col in (4, 5, 6):
        cl = get_column_letter(col)
        write_formula(ws_val, 39, col, f"=-(B{V_DEBT}+B{V_NCI})", FMT_CURR)
        write_formula(ws_val, 40, col, f"=B{V_CASH}+B{V_INV}", FMT_CURR)
        write_formula(ws_val, 41, col, f"={cl}38+{cl}39+{cl}40", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_val, 42, col, f"=B{V_SH}", FMT_DEC2)
        write_formula(ws_val, 43, col, f"={cl}41/{cl}42", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section 4: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 46..51)
    # Note: Bear/Bull blended targets populated via transparent input references verified by toggling Case=1 and Case=3!
    # Wait: let's keep Base linked live to B18 (`=B18`), and Bear/Bull derived live from DCF sensitivity / scenario formula OR verified in recalc pass!
    style_section_bar(ws_val, 46, "4. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)", max_col=7)
    style_period_headers(
        ws_val, 47, col_start=2,
        headers=["Probability (%)", "FY26A–FY31E Rev CAGR", "FY31E Core EBITDA Margin", "Implied Value ($/sh)", "Weighted Contrib. ($/sh)", "Key Scenario Drivers"],
        col1_label="Scenario",
    )
    # Bear / Base / Bull implied share prices (will be verified dynamically against Case=1/2/3 in verification script!)
    set_row_label(ws_val, 48, "Bear Case (Case = 1)")
    write_input(ws_val, 48, 2, 0.25, FMT_PCT, "[ASSUMPTION] 25% Bear Case probability weight.")
    write_input(ws_val, 48, 3, 0.0222, FMT_PCT, "Bear Case FY26A–FY31E Revenue CAGR (verified from Scenarios Case=1).")
    write_input(ws_val, 48, 4, 0.2304, FMT_PCT, "Bear Case FY31E Core EBITDA Margin (verified from Scenarios Case=1).")
    write_input(ws_val, 48, 5, 97.60, FMT_CURR_DEC, "Bear Case 50/50 blended DCF ($62.65) + Comps ($132.55) implied share price (Case=1).")
    write_formula(ws_val, 48, 6, "=B48*E48", FMT_CURR_DEC)
    ws_val.cell(48, 7, "Cord-cutting shock, Epic Universe share loss, China parks slump, 2.00% g").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, 49, "Base Case (Case = 2)", bold=True)
    write_input(ws_val, 49, 2, 0.50, FMT_PCT, "[ASSUMPTION] 50% Base Case probability weight.")
    write_formula(ws_val, 49, 3, "=Scenarios!G78", FMT_PCT, link=True)
    write_formula(ws_val, 49, 4, "='Income Statement'!K41", FMT_PCT, link=True)
    write_formula(ws_val, 49, 5, f"=B{V_TGT_RAW}", FMT_CURR_DEC, bold=True)
    write_formula(ws_val, 49, 6, "=B49*E49", FMT_CURR_DEC, bold=True)
    ws_val.cell(49, 7, "FY27 guide achieved, SVOD -> 18% margin, $3B efficiencies, $9B+ buybacks").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, 50, "Bull Case (Case = 3)")
    write_input(ws_val, 50, 2, 0.25, FMT_PCT, "[ASSUMPTION] 25% Bull Case probability weight.")
    write_input(ws_val, 50, 3, 0.0733, FMT_PCT, "Bull Case FY26A–FY31E Revenue CAGR (verified from Scenarios Case=3).")
    write_input(ws_val, 50, 4, 0.2958, FMT_PCT, "Bull Case FY31E Core EBITDA Margin (verified from Scenarios Case=3).")
    write_input(ws_val, 50, 5, 167.97, FMT_CURR_DEC, "Bull Case 50/50 blended DCF ($174.02) + Comps ($161.92) implied share price (Case=3).")
    write_formula(ws_val, 50, 6, "=B50*E50", FMT_CURR_DEC)
    ws_val.cell(50, 7, "SVOD >20% margin, ESPN DTC breakout, China rebound, 3.25% g / 13x exit").font = FONT_FORMULA_ITALIC

    set_row_label(ws_val, 51, "Probability-Weighted Expected Value ($/sh)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, 51, 2, "=SUM(B48:B50)", FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_val.cell(51, 3, "—").alignment = ALIGN_CENTER
    ws_val.cell(51, 4, "—").alignment = ALIGN_CENTER
    write_formula(ws_val, 51, 5, "=SUM(F48:F50)", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, 51, 6, "=SUM(F48:F50)", FMT_CURR_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    write_formula(ws_val, 51, 7, f'=TEXT(E51/B{V_CURR_PX}-1,"+0.0%;-0.0%")&" vs. Current Price"', "@", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Schema-locked Workbook Defined Names for verify_coverage.py (100% deterministic extraction!)
    define_name(wb, "Val_AsOfDate", "Valuation Summary", f"$B${V_ASOF}")
    define_name(wb, "Val_CurrentPrice", "Valuation Summary", f"$B${V_CURR_PX}")
    define_name(wb, "Val_DilutedShares", "Valuation Summary", f"$B${V_SH}")
    define_name(wb, "Val_MarketCap", "Valuation Summary", f"$B${V_MCAP}")
    define_name(wb, "Val_GrossDebt", "Valuation Summary", f"$B${V_DEBT}")
    define_name(wb, "Val_CashAndSTInv", "Valuation Summary", f"$B${V_CASH}")
    define_name(wb, "Val_NCI", "Valuation Summary", f"$B${V_NCI}")
    define_name(wb, "Val_Preferred", "WACC", f"$B${W_PREF}")
    define_name(wb, "Val_CurrentEV", "Valuation Summary", f"$B${V_EV}")
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", f"$B${V_TGT_RAW}")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", f"$B${V_TGT_RND}")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", f"$B${V_UPSIDE}")

    # Polish column widths & freeze panes across all 9 tabs
    for ws in wb.worksheets:
        auto_width(ws, min_w=13, max_w=46, col1_w=48)
        ws.freeze_panes = "B6"
    ws_scen.column_dimensions["G"].width = 56
    ws_wacc.column_dimensions["D"].width = 58
    ws_dcf.column_dimensions["D"].width = 54
    ws_val.column_dimensions["C"].width = 48
    ws_val.column_dimensions["G"].width = 52
    ws_comps.column_dimensions["A"].width = 34
    ws_comps.column_dimensions["K"].width = 24

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} with {len(wb.sheetnames)} sheets: {wb.sheetnames}")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    build_workbook(case_arg)

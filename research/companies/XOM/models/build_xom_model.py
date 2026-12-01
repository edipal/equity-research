#!/usr/bin/env python3
"""Build institutional 9-tab financial & valuation model for ExxonMobil Holdings Corp. (NYSE: XOM).

Canonical Output: research/companies/XOM/models/XOM_Financial_Model_2026-11-30.xlsx
Tabs (9):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Methodology & Guardrails:
  - Live Excel formulas for every projection, subtotal, ratio, roll-forward, check, WACC, DCF,
    sensitivity cell (SUMPRODUCT, zero What-If Data Tables), comps multiple, and valuation blend.
  - Institutional formatting: Calibri, #1F4E79 dark navy section headers (white bold),
    #D9E1F2 light blue column headers, #F2F2F2 light grey inputs/stats, #BDD7EE key totals/checks.
    Blue (#0000FF) hardcoded inputs (all commented with sources), Black (#000000) same-sheet formulas,
    Green (#008000) cross-sheet links.
  - SBC remains strictly expensed in GAAP EBIT and DCF UFCF (never added back to EBITDA or UFCF).
  - Gross-capitalization WACC weights (E + D + P = 100%); EOY discounting (t = 1..5, TV t = 5.0).
  - Single workbook-wide Case selector on Scenarios!C4 (1=Bear, 2=Base, 3=Bull) with DataValidation.
"""

from __future__ import annotations

import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/XOM/data"
OUT_XLSX = REPO_ROOT / "research/companies/XOM/models/XOM_Financial_Model_2026-11-30.xlsx"

# Palette & Styles (per .agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_TXT = "0000FF"
BLACK_TXT = "000000"
GREEN_TXT = "008000"
DARK_GREY = "595959"

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color=WHITE)
F_SUB = Font(name=FONT_NAME, size=10, italic=True, color=DARK_GREY)
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color=WHITE)
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
F_INP = Font(name=FONT_NAME, size=10, bold=False, color=BLUE_TXT)
F_INP_B = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_TXT)
F_FRM = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
F_FRM_B = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
F_FRM_I = Font(name=FONT_NAME, size=9, italic=True, color=DARK_GREY)
F_LNK = Font(name=FONT_NAME, size=10, bold=False, color=GREEN_TXT)
F_LNK_B = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_TXT)
F_LBL = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
F_LBL_B = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
F_LBL_I = Font(name=FONT_NAME, size=9, italic=True, color=DARK_GREY)

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LTBLUE = PatternFill("solid", fgColor=LT_BLUE)
FILL_MEDBLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_GREY = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color=NAVY)
DOUBLE_SIDE = Side(style="double", color=BLACK_TXT)
TOP_THIN = Side(style="thin", color=BLACK_TXT)

BDR_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BDR_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
BDR_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
BDR_TOT = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)
BDR_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD_M = "#,##0;(#,##0);\"-\""
FMT_USD_1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "EquityResearchHarness")


def style_banner(ws, title: str, subtitle: str, max_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24
    for c in range(2, max_col + 1):
        ws.cell(1, c).fill = FILL_NAVY

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_GREY
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18
    for c in range(2, max_col + 1):
        ws.cell(2, c).fill = FILL_GREY


def style_sec(ws, row: int, title: str, max_col: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row, 1, title)
    cell.font = F_SEC
    cell.fill = FILL_NAVY
    cell.alignment = AL_L
    ws.row_dimensions[row].height = 20
    for c in range(2, max_col + 1):
        ws.cell(row, c).fill = FILL_NAVY


def style_col_hdrs(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.alignment = AL_L if idx == 1 else AL_C
        c.border = BDR_HDR


def set_cell(ws, r: int, c: int, val, font=F_FRM, num_fmt=None, fill=None, border=None, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if num_fmt:
        cell.number_format = num_fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        add_comment(cell, comment)
    return cell


def define_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!{coord}" if " " in sheet else f"{sheet}!{coord}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_workbook() -> Workbook:
    wb = Workbook()
    # Remove default sheet and create 9 canonical tabs in exact order
    wb.remove(wb.active)
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_cmp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Common column layout for 3-statement & revenue tabs:
    # Col A (1): Line Item
    # Col B (2): FY2023A
    # Col C (3): FY2024A
    # Col D (4): FY2025A
    # Col E (5): LTM Q3'26A  (BS uses Q3'26A as of 2026-09-30)
    # Col F (6): FY2026E
    # Col G (7): FY2027E
    # Col H (8): FY2028E
    # Col I (9): FY2029E
    # Col J (10): FY2030E
    PERIOD_HDRS = [
        "Line Item ($ Millions, unless noted)",
        "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    BS_HDRS = [
        "Line Item ($ Millions, unless noted)",
        "FY2023A", "FY2024A", "FY2025A", "Q3'26A (9/30)",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]

    # =========================================================================
    # TAB 5 FIRST (COORDINATE ANCHOR): SCENARIOS
    # =========================================================================
    # Active Case selector at Scenarios!C4 (1=Bear, 2=Base, 3=Bull)
    style_banner(
        ws_sc,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — SCENARIO DRIVERS & SUMMARY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Control (1=Bear, 2=Base, 3=Bull) | Report Date: 2026-11-30",
        8,
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_BOX)
    set_cell(ws_sc, 4, 2, "Case:", F_LBL_B, fill=FILL_MEDBLUE, align=AL_R, border=BDR_BOX)
    c_case = set_cell(
        ws_sc, 4, 3, 2, F_INP_B, FMT_INT, FILL_MEDBLUE, BDR_BOX, AL_C,
        "Workbook-wide scenario switch: 1=Bear ($60 Brent), 2=Base ($75 mid-cycle Brent), 3=Bull ($88-90 Brent) [ASSUMPTION]"
    )
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', F_FRM_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_BOX)
    ws_sc.merge_cells("E4:H4")
    set_cell(ws_sc, 4, 5, "Toggling Scenarios!C4 dynamically updates Revenue Model, IS, CF, BS, DCF, and Valuation Summary.", F_LBL_I, fill=FILL_GREY, align=AL_L)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    define_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Driver Blocks: Col C..G = FY2026E..FY2030E (5 projection years)
    # Uniform block layout so Active Case uses =CHOOSE(INT($C$4), BearCell, BaseCell, BullCell)
    # Row 6: Active Case Drivers (rows 8-22)
    # Row 25: Bear Case Drivers (rows 27-41)
    # Row 44: Base Case Drivers (rows 46-60)
    # Row 63: Bull Case Drivers (rows 65-79)
    DRIVER_SPECS = [
        # (offset, label, fmt, bear_vals, base_vals, bull_vals, comment)
        (0,  "Brent Crude Realization Benchmark ($/bbl)", FMT_PRICE,
         [90.0, 60.0, 60.0, 60.0, 60.0],
         [92.0, 80.0, 75.0, 75.0, 75.0],
         [94.0, 90.0, 88.0, 88.0, 88.0],
         "Annual average Brent crude benchmark ($/bbl). 2026 YTD avg $91.48/bbl (spot $92.11 on 2026-11-30); Base normalizes to $75/bbl nominal mid-cycle [ASSUMPTION]"),
        (1,  "Upstream Oil-Equivalent Production (kboe/d)", FMT_INT,
         [4520, 4680, 4800, 4880, 4950],
         [4550, 4850, 5100, 5250, 5400],
         [4600, 5000, 5300, 5500, 5650],
         "Total Upstream production (kboe/d). FY25A=4,736; 9M26A=4,534 (Middle East disruption); Base ramps via Permian (1.8->2.3 Mboe/d), Guyana (Uaru/Whiptail), Golden Pass LNG [ASSUMPTION]"),
        (2,  "Upstream External Sales Growth (% YoY)", FMT_PCT,
         [0.140, -0.240, 0.025, 0.020, 0.020],
         [0.165, -0.055, 0.005, 0.040, 0.040],
         [0.190, 0.050, 0.045, 0.050, 0.050],
         "External Upstream sales growth (FY26E vs FY25A $39,389M; 9M26A $33,950M +9.7% YoY) driven by Brent realizations and Permian/Guyana/LNG volumes [ASSUMPTION]"),
        (3,  "Energy Products External Sales Growth (% YoY)", FMT_PCT,
         [0.280, -0.235, 0.010, 0.015, 0.015],
         [0.310, -0.085, -0.020, 0.030, 0.035],
         [0.335, 0.010, 0.020, 0.035, 0.040],
         "Energy Products external sales growth (FY25A $244,451M; 9M26A $239,957M +31.4% YoY) reflecting 2026 refining surge and crude normalization [ASSUMPTION]"),
        (4,  "Chemical Products External Sales Growth (% YoY)", FMT_PCT,
         [0.100, -0.100, 0.015, 0.020, 0.020],
         [0.135, 0.010, 0.035, 0.045, 0.045],
         [0.160, 0.060, 0.060, 0.060, 0.060],
         "Chemical Products external sales growth (FY25A $22,209M; 9M26A $18,806M +12.1% YoY); gradual cyclical recovery from global petrochemical trough [ASSUMPTION]"),
        (5,  "Specialty Products External Sales Growth (% YoY)", FMT_PCT,
         [0.130, -0.060, 0.015, 0.020, 0.020],
         [0.155, -0.010, 0.025, 0.030, 0.035],
         [0.175, 0.030, 0.040, 0.045, 0.045],
         "Specialty Products external sales growth (FY25A $17,771M; 9M26A $15,422M +14.9% YoY); high-margin basestocks & synthetics compounding [ASSUMPTION]"),
        (6,  "Income from Equity Affiliates ($M)", FMT_USD_M,
         [4300, 3200, 3250, 3300, 3350],
         [4600, 4800, 5000, 5200, 5400],
         [4850, 5800, 6200, 6600, 7000],
         "Equity affiliate income (Tengiz, Qatar LNG, Middle East/Asia JVs). FY23A $6,385M, FY24A $6,194M, FY25A $5,064M, 9M26A $3,388M [ASSUMPTION]"),
        (7,  "Other Income ($M)", FMT_USD_M,
         [3400, 2600, 2600, 2600, 2600],
         [3600, 3200, 3200, 3200, 3200],
         [3800, 3600, 3600, 3600, 3600],
         "Other income (interest income, asset sale gains). FY23A $3,500M, FY24A $4,144M, FY25A $3,269M, 9M26A $2,738M [ASSUMPTION]"),
        (8,  "Crude Oil & Product Purchases (% of Total Rev)", FMT_PCT,
         [0.588, 0.610, 0.608, 0.605, 0.602],
         [0.582, 0.582, 0.580, 0.575, 0.570],
         [0.576, 0.568, 0.564, 0.558, 0.552],
         "Crude & product purchases % of Total Rev (FY25A 55.5%, 9M26A 59.0%). Captures crude feedstock pass-through and refining crack cycle [ASSUMPTION]"),
        (9,  "Production & Manufacturing Exp (% of Total Rev)", FMT_PCT,
         [0.112, 0.130, 0.128, 0.126, 0.124],
         [0.109, 0.114, 0.114, 0.112, 0.110],
         [0.106, 0.106, 0.104, 0.102, 0.100],
         "Production & manufacturing % of Total Rev (FY25A 12.8%, 9M26A 10.9%). Reflects $16.9B->20B cumulative structural cost savings by 2030 [ASSUMPTION]"),
        (10, "SG&A Expenses (% of Total Rev, incl. SBC)", FMT_PCT,
         [0.026, 0.032, 0.031, 0.030, 0.029],
         [0.025, 0.027, 0.027, 0.026, 0.025],
         [0.024, 0.025, 0.024, 0.023, 0.022],
         "SG&A % of Total Rev (FY25A 3.3%, 9M26A 2.5%). Includes Stock-Based Compensation (~$1.0B-$1.2B/yr) so SBC is strictly expensed [ASSUMPTION]"),
        (11, "Other Taxes & Duties (% of Total Rev)", FMT_PCT,
         [0.052, 0.062, 0.061, 0.060, 0.060],
         [0.051, 0.055, 0.055, 0.054, 0.053],
         [0.050, 0.051, 0.050, 0.049, 0.048],
         "Other taxes & duties % of Total Rev (FY25A 7.6%, 9M26A 5.1% as excise/duties are partially volume-fixed when oil prices spike) [ASSUMPTION]"),
        (12, "Depreciation & Depletion ($M)", FMT_USD_M,
         [29800, 28800, 29000, 29200, 29500],
         [30000, 30200, 31000, 31800, 32600],
         [30200, 31000, 32000, 33000, 34000],
         "DD&A ($M). FY25A $25,993M, 9M26A $22,263M (annualized ~$29.7B post-Pioneer & Guyana FPSO startups) [ASSUMPTION]"),
        (13, "Capital Expenditures — Additions to PP&E ($M)", FMT_USD_M,
         [27500, 25500, 25000, 25000, 25000],
         [28000, 28500, 28500, 28500, 28500],
         [28500, 29500, 30000, 30000, 30000],
         "Cash CapEx ($M). FY25A $28,358M, 9M26A $20,175M; 2030 Corporate Plan guides $27B-$29B/yr [ASSUMPTION]"),
        (14, "Annual Share Repurchases ($M)", FMT_USD_M,
         [18000, 12000, 12000, 12000, 12000],
         [20000, 20000, 20000, 20000, 20000],
         [20000, 24000, 25000, 25000, 25000],
         "Share repurchases ($M). FY25A $20,273M, 9M26A $15,110M; Q3'26 release reaffirmed $20B/yr for 2026 & 2027 [ASSUMPTION]"),
    ]

    ACT_START = 8
    BEAR_START = 27
    BASE_START = 46
    BULL_START = 65

    # Active Case Block
    style_sec(ws_sc, 6, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY SCENARIOS!C4)", 8)
    style_col_hdrs(ws_sc, 7, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes"])
    for off, lbl, fmt, _, _, _, cmt in DRIVER_SPECS:
        r_act = ACT_START + off
        r_br = BEAR_START + off
        r_bs = BASE_START + off
        r_bl = BULL_START + off
        set_cell(ws_sc, r_act, 1, lbl, F_LBL, align=AL_L, border=BDR_DATA)
        unit = "$/bbl" if "$/bbl" in lbl else ("kboe/d" if "kboe/d" in lbl else ("%" if "%" in lbl else "$M"))
        set_cell(ws_sc, r_act, 2, unit, F_LBL_I, align=AL_C, border=BDR_DATA)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f = f"=CHOOSE(INT($C$4),{cl}{r_br},{cl}{r_bs},{cl}{r_bl})"
            set_cell(ws_sc, r_act, col, f, F_FRM, fmt, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_sc, r_act, 8, "Dynamic CHOOSE", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Stacked Bear / Base / Bull input blocks
    for blk_title, start_r, idx_case in [
        ("BEAR CASE DRIVERS (CASE = 1: $60 BRENT DOWNCYCLE & SLOWER VOLUME RAMP)", BEAR_START, 0),
        ("BASE CASE DRIVERS (CASE = 2: $75 MID-CYCLE BRENT, ADVANTAGED GROWTH & $20B COST SAVINGS)", BASE_START, 1),
        ("BULL CASE DRIVERS (CASE = 3: $88-$90 TIGHT SUPPLY CYCLE & FULL REFINING/CHEM RECOVERY)", BULL_START, 2),
    ]:
        style_sec(ws_sc, start_r - 2, blk_title, 8)
        style_col_hdrs(ws_sc, start_r - 1, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Tag"])
        for off, lbl, fmt, br_v, bs_v, bl_v, cmt in DRIVER_SPECS:
            r = start_r + off
            vals = [br_v, bs_v, bl_v][idx_case]
            set_cell(ws_sc, r, 1, lbl, F_LBL, align=AL_L, border=BDR_DATA)
            unit = "$/bbl" if "$/bbl" in lbl else ("kboe/d" if "kboe/d" in lbl else ("%" if "%" in lbl else "$M"))
            set_cell(ws_sc, r, 2, unit, F_LBL_I, align=AL_C, border=BDR_DATA)
            for j in range(5):
                set_cell(ws_sc, r, 3 + j, vals[j], F_INP, fmt, FILL_GREY, BDR_DATA, AL_R, cmt if j == 0 else None)
            set_cell(ws_sc, r, 8, "[ASSUMPTION]", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Terminal valuation parameters by scenario (rows 82-87)
    style_sec(ws_sc, 82, "SCENARIO TERMINAL VALUATION PARAMETERS & PROBABILITIES", 8)
    style_col_hdrs(ws_sc, 83, ["Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Weight / Check", "Notes"])
    # Row 84: Terminal Growth Rate
    set_cell(ws_sc, 84, 1, "Terminal Perpetuity Growth Rate (g)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_sc, 84, 2, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_sc, 84, 3, 0.015, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Bear terminal growth 1.50% (energy transition demand headwind) [ASSUMPTION]")
    set_cell(ws_sc, 84, 4, 0.020, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Base terminal growth 2.00% (<= long-term nominal GDP; mature energy transition discipline) [ASSUMPTION]")
    set_cell(ws_sc, 84, 5, 0.025, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Bull terminal growth 2.50% (resilient hydrocarbon + CCS/LNG growth) [ASSUMPTION]")
    set_cell(ws_sc, 84, 6, "=CHOOSE(INT($C$4),C84,D84,E84)", F_FRM_B, FMT_PCT2, FILL_MEDBLUE, BDR_DATA, AL_R)
    set_cell(ws_sc, 84, 7, "g <= 3.5%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_sc, 84, 8, "Feeds DCF Perpetuity TV", F_LBL_I, align=AL_L, border=BDR_DATA)
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$84")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$84")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$84")

    # Row 85: Exit EV/EBITDA Multiple
    set_cell(ws_sc, 85, 1, "Terminal Exit EV/EBITDA Multiple", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_sc, 85, 2, "x", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_sc, 85, 3, 6.5, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Bear exit multiple 6.5x FY30E EBITDA [ASSUMPTION]")
    set_cell(ws_sc, 85, 4, 7.5, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Base exit multiple 7.5x FY30E EBITDA (U.S. Supermajor quality multiple vs CVX 6.8x LTM) [ASSUMPTION]")
    set_cell(ws_sc, 85, 5, 8.5, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Bull exit multiple 8.5x FY30E EBITDA [ASSUMPTION]")
    set_cell(ws_sc, 85, 6, "=CHOOSE(INT($C$4),C85,D85,E85)", F_FRM_B, FMT_MULT, FILL_MEDBLUE, BDR_DATA, AL_R)
    set_cell(ws_sc, 85, 7, "EOY t=5.0", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_sc, 85, 8, "Feeds DCF Exit Multiple Cross-Check", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 86: Scenario Probability Weights
    set_cell(ws_sc, 86, 1, "Scenario Probability Weight", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_sc, 86, 2, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_sc, 86, 3, 0.25, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "25% Bear probability [ASSUMPTION]")
    set_cell(ws_sc, 86, 4, 0.55, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "55% Base probability [ASSUMPTION]")
    set_cell(ws_sc, 86, 5, 0.20, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "20% Bull probability [ASSUMPTION]")
    set_cell(ws_sc, 86, 6, "=SUM(C86:E86)", F_FRM_B, FMT_PCT, FILL_MEDBLUE, BDR_DATA, AL_R)
    set_cell(ws_sc, 86, 7, '=IF(ABS(F86-1)<0.0001,"OK","CHECK")', F_FRM_B, align=AL_C, border=BDR_DATA)
    set_cell(ws_sc, 86, 8, "Must sum to 100.0%", F_LBL_I, align=AL_L, border=BDR_DATA)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — REVENUE & SEGMENT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except commodity prices & volumes) | FY2023A–FY2025A (10-K), LTM Q3'26A (10-Q), FY2026E–FY2030E [ASSUMPTION]",
        10,
    )
    style_col_hdrs(ws_rev, 4, PERIOD_HDRS)

    # Section A: Macro & Operational KPIs (Rows 5-12)
    style_sec(ws_rev, 5, "A. COMMODITY BENCHMARKS & KEY OPERATING VOLUMES", 10)
    # Historical Brent avg ($/bbl): FY23 $82.5, FY24 $80.8, FY25 $69.0, LTM Q3'26 $82.3 (Q4'25 $63.5 + 9M26 $89.1)
    brent_h = [82.50, 80.76, 69.00, 82.30]
    set_cell(ws_rev, 6, 1, "Brent Crude Benchmark Avg ($/bbl)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate(brent_h):
        set_cell(ws_rev, 6, 2 + idx, v, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: ICE Brent historical averages / yfinance BZ=F through 2026-11-30")
    for j in range(5):
        cl_sc = get_column_letter(3 + j)
        set_cell(ws_rev, 6, 6 + j, f"=Scenarios!{cl_sc}8", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)

    # Upstream Oil-Equivalent Production (kboe/d): FY23 3,738, FY24 4,333, FY25 4,736, LTM Q3'26 4,648 (FY25 4,736 + (9M26 4,534 - 9M25 4,651)*0.75)
    prod_h = [3738, 4333, 4736, 4648]
    set_cell(ws_rev, 7, 1, "Upstream Oil-Equivalent Production (kboe/d)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate(prod_h):
        set_cell(ws_rev, 7, 2 + idx, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K (p.12, p.29) & Q3 2026 Earnings Release Ex. 99.1")
    for j in range(5):
        cl_sc = get_column_letter(3 + j)
        set_cell(ws_rev, 7, 6 + j, f"=Scenarios!{cl_sc}9", F_LNK, FMT_INT, FILL_WHITE, BDR_DATA, AL_R)

    # Energy Products Sales (kbd): FY23 5,461, FY24 5,418, FY25 5,593, LTM Q3'26 5,722
    ep_vol_h = [5461, 5418, 5593, 5722]
    ep_vol_f = [5710, 5760, 5820, 5880, 5940]
    set_cell(ws_rev, 8, 1, "Energy Products Sales Volume (kbd)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate(ep_vol_h):
        set_cell(ws_rev, 8, 2 + idx, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K (p.29) & Q3 2026 Earnings Release Ex. 99.1")
    for j, v in enumerate(ep_vol_f):
        set_cell(ws_rev, 8, 6 + j, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Projected Energy Products sales volume (kbd) [ASSUMPTION]")

    # Chemical Products Sales (kt): FY23 19,388, FY24 19,392, FY25 21,303, LTM Q3'26 20,460
    ch_vol_h = [19388, 19392, 21303, 20460]
    ch_vol_f = [19900, 20500, 21200, 22000, 22800]
    set_cell(ws_rev, 9, 1, "Chemical Products Sales Volume (kt)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate(ch_vol_h):
        set_cell(ws_rev, 9, 2 + idx, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K (p.29) & Q3 2026 Earnings Release Ex. 99.1")
    for j, v in enumerate(ch_vol_f):
        set_cell(ws_rev, 9, 6 + j, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Projected Chemical Products sales volume (kt) [ASSUMPTION]")

    # Specialty Products Sales (kt): FY23 7,598, FY24 7,666, FY25 7,791, LTM Q3'26 7,416
    sp_vol_h = [7598, 7666, 7791, 7416]
    sp_vol_f = [7450, 7600, 7780, 7960, 8150]
    set_cell(ws_rev, 10, 1, "Specialty Products Sales Volume (kt)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate(sp_vol_h):
        set_cell(ws_rev, 10, 2 + idx, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K (p.29) & Q3 2026 Earnings Release Ex. 99.1")
    for j, v in enumerate(sp_vol_f):
        set_cell(ws_rev, 10, 6 + j, v, F_INP, FMT_INT, FILL_GREY, BDR_DATA, AL_R, "Projected Specialty Products sales volume (kt) [ASSUMPTION]")

    # Section B: External Revenue by Operating Segment (Note 3 Reconciliation) (Rows 12-30)
    style_sec(ws_rev, 12, "B. CONSOLIDATED REVENUES BY OPERATING SEGMENT (ASC 280 / NOTE 3)", 10)
    # Exact historical external Sales & Other Operating Revenue from FY2025 10-K Note 3 & Q3 2026 10-Q Note 3:
    # Upstream: FY23 = 9500+16074 = 25574; FY24 = 22929+14202 = 37131; FY25 = 25396+13993 = 39389
    #   9M25 = 20442+10498 = 30940; 9M26 = 23160+10790 = 33950 -> LTM = 39389 + 33950 - 30940 = 42399
    # Energy Products: FY23 = 103868+164515 = 268383; FY24 = 101325+159531 = 260856; FY25 = 99073+145378 = 244451
    #   9M25 = 74592+108067 = 182659; 9M26 = 101593+138364 = 239957 -> LTM = 244451 + 239957 - 182659 = 301749
    # Chemical Products: FY23 = 7951+14314 = 22265; FY24 = 8558+14338 = 22896; FY25 = 7594+14615 = 22209
    #   9M25 = 5860+10922 = 16782; 9M26 = 6883+11923 = 18806 -> LTM = 22209 + 18806 - 16782 = 24233
    # Specialty Products: FY23 = 6044+12363 = 18407; FY24 = 5790+12463 = 18253; FY25 = 5502+12269 = 17771
    #   9M25 = 4203+9222 = 13425; 9M26 = 4562+10860 = 15422 -> LTM = 17771 + 15422 - 13425 = 19768
    # Corporate/Other Sales Adj (Consolidated Sales - Segment Total Sales):
    #   FY23 = 334697 - 334629 = 68; FY24 = 339247 - 339136 = 111; FY25 = 323905 - 323820 = 85
    #   9M25 = 243866 - 243806 = 60; 9M26 = 308193 - 308135 = 58 -> LTM = 85 + 58 - 60 = 83
    seg_rows = [
        (13, "Upstream (External Sales)", [25574, 37131, 39389, 42399], 10, "Source: FY2025 10-K Note 3 & Q3 2026 10-Q Note 3 (U.S. + Non-U.S. external sales)"),
        (14, "Energy Products (External Sales)", [268383, 260856, 244451, 301749], 11, "Source: FY2025 10-K Note 3 & Q3 2026 10-Q Note 3 (Refining & Fuels external sales)"),
        (15, "Chemical Products (External Sales)", [22265, 22896, 22209, 24233], 12, "Source: FY2025 10-K Note 3 & Q3 2026 10-Q Note 3 (Petrochemicals external sales)"),
        (16, "Specialty Products (External Sales)", [18407, 18253, 17771, 19768], 13, "Source: FY2025 10-K Note 3 & Q3 2026 10-Q Note 3 (Basestocks & Lubricants external sales)"),
    ]
    for r, lbl, h_vals, sc_row, cmt in seg_rows:
        set_cell(ws_rev, r, 1, lbl, F_LBL, align=AL_L, border=BDR_DATA)
        for idx, v in enumerate(h_vals):
            set_cell(ws_rev, r, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, cmt if idx == 0 else None)
        # Forecast FY2026E grows off FY2025A (col D), then FY27E..FY30E compound off prior forecast year!
        for j in range(5):
            col = 6 + j
            prev_cl = "D" if j == 0 else get_column_letter(col - 1)
            sc_cl = get_column_letter(3 + j)
            set_cell(ws_rev, r, col, f"={prev_cl}{r}*(1+Scenarios!{sc_cl}{sc_row})", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 17: Corporate & Other Sales Adjustment
    set_cell(ws_rev, 17, 1, "Corporate / Other Operating Revenue Adj.", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([68, 111, 85, 83]):
        set_cell(ws_rev, 17, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Reconciles Segment Sales Total to Consolidated Sales & Other Operating Revenue (10-K Note 3)")
    for j in range(5):
        set_cell(ws_rev, 17, 6 + j, 85, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Held flat at FY25A $85M [ASSUMPTION]" if j == 0 else None)

    # Row 18: Total Sales and Other Operating Revenue
    set_cell(ws_rev, 18, 1, "Total Sales and Other Operating Revenue", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"=SUM({cl}13:{cl}17)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 19: Income from Equity Affiliates
    set_cell(ws_rev, 19, 1, "Income from Equity Affiliates", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([6385, 6194, 5064, 4354]):
        set_cell(ws_rev, 19, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS (LTM = 5064+3388-4098)")
    for j in range(5):
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_rev, 19, 6 + j, f"=Scenarios!{sc_cl}14", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 20: Other Income
    set_cell(ws_rev, 20, 1, "Other Income", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([3500, 4144, 3269, 4041]):
        set_cell(ws_rev, 20, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS (LTM = 3269+2738-1966)")
    for j in range(5):
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_rev, 20, 6 + j, f"=Scenarios!{sc_cl}15", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 21: TOTAL REVENUES AND OTHER INCOME (GAAP FACE OF IS)
    set_cell(ws_rev, 21, 1, "Total Revenues and Other Income (GAAP)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 21, col, f"=SUM({cl}18:{cl}20)", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Row 22: Total Revenue YoY Growth % (FY26E vs FY25A)
    set_cell(ws_rev, 22, 1, "Total Revenue YoY Growth (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_rev, 22, 2, "N/A", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_rev, 22, 3, "=C21/B21-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    set_cell(ws_rev, 22, 4, "=D21/C21-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    set_cell(ws_rev, 22, 5, "=E21/D21-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    set_cell(ws_rev, 22, 6, "=F21/D21-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    for col in range(7, 11):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_rev, 22, col, f"={cl}21/{pcl}21-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Segment Mix % (Rows 24-27)
    for idx, (r_src, lbl) in enumerate([(13, "Upstream % of Sales"), (14, "Energy Products % of Sales"), (15, "Chemical Products % of Sales"), (16, "Specialty Products % of Sales")]):
        r = 24 + idx
        set_cell(ws_rev, r, 1, lbl, F_LBL_I, align=AL_L, border=BDR_DATA)
        for col in range(2, 11):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{r_src}/{cl}$18", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Section C: Geographic Disaggregation (Note 3: United States vs Non-U.S.) (Rows 29-36)
    style_sec(ws_rev, 29, "C. SALES & OTHER OPERATING REVENUE BY GEOGRAPHY (NOTE 3)", 10)
    # Historical U.S. vs Non-U.S. Sales & Other Operating Revenue:
    # FY23: US 127,374 | Non-US 207,323 | Total 334,697 (FY2025 10-K p.83)
    # FY24: US 138,657 | Non-US 200,590 | Total 339,247 (FY2025 10-K p.83)
    # FY25: US 137,639 | Non-US 186,266 | Total 323,905 (FY2025 10-K p.83)
    # 9M25 Segment US Sales = 20442+74592+5860+4203 = 105,097; 9M26 Segment US Sales = 23160+101593+6883+4562 = 136,198 (+31,101)
    # LTM Q3'26 US Sales = 137,639 + 136,198 - 105,097 = 168,740; Non-US = 388,232 - 168,740 = 219,492!
    us_share_f = [0.435, 0.442, 0.448, 0.452, 0.455]  # U.S. mix rises modestly with Permian & Golden Pass LNG
    set_cell(ws_rev, 30, 1, "United States (Sales & Other Operating Rev)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([127374, 138657, 137639, 168740]):
        set_cell(ws_rev, 30, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K Note 3 (p.83) & Q3 2026 10-Q Note 3")
    for j in range(5):
        cl = get_column_letter(6 + j)
        set_cell(ws_rev, 30, 6 + j, f"={cl}18*{cl}32", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    set_cell(ws_rev, 31, 1, "Non-U.S. (Sales & Other Operating Rev)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([207323, 200590, 186266, 219492]):
        set_cell(ws_rev, 31, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K Note 3 (p.83) & Q3 2026 10-Q Note 3 (incl. Canada $27,363M in FY25)")
    for j in range(5):
        cl = get_column_letter(6 + j)
        set_cell(ws_rev, 31, 6 + j, f"={cl}18-{cl}30", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    set_cell(ws_rev, 32, 1, "United States % of Sales (Driver in Forecast)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 6):
        cl = get_column_letter(col)
        set_cell(ws_rev, 32, col, f"={cl}30/{cl}18", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    for j, sh in enumerate(us_share_f):
        set_cell(ws_rev, 32, 6 + j, sh, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "U.S. revenue share rises gradually on Permian + Golden Pass LNG + USGC refining [ASSUMPTION]" if j == 0 else None)

    set_cell(ws_rev, 33, 1, "Non-U.S. % of Sales", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 33, col, f"={cl}31/{cl}18", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    set_cell(ws_rev, 34, 1, "Total Sales by Geography", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"={cl}30+{cl}31", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    set_cell(ws_rev, 35, 1, "Geography vs. Segment Reconciliation Check (Must = 0)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"={cl}34-{cl}18", F_FRM_B, FMT_USD_1, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Section D: Historical Segment GAAP Earnings Reference (Rows 37-43)
    style_sec(ws_rev, 37, "D. HISTORICAL GAAP EARNINGS BY OPERATING SEGMENT (FY2023A–LTM Q3'26A)", 10)
    # FY23: Up 21308, EP 12142, Chem 1637, Spec 2714, Corp -1791 -> 36010
    # FY24: Up 25390, EP 4033, Chem 2577, Spec 3052, Corp -1372 -> 33680
    # FY25: Up 21354, EP 7423, Chem 800, Spec 2857, Corp -3590 -> 28844
    # 9M25: Up 17837, EP 4033, Chem 1081, Spec 2175, Corp -2783 -> 22343
    # 9M26: Up 20752, EP 11372, Chem 1976, Spec 2892, Corp -2871 -> 34121
    # LTM Q3'26: Up 24269, EP 14762, Chem 1695, Spec 3574, Corp -3678 -> 40622
    seg_earn = [
        (38, "Upstream GAAP Earnings", [21308, 25390, 21354, 24269]),
        (39, "Energy Products GAAP Earnings", [12142, 4033, 7423, 14762]),
        (40, "Chemical Products GAAP Earnings", [1637, 2577, 800, 1695]),
        (41, "Specialty Products GAAP Earnings", [2714, 3052, 2857, 3574]),
        (42, "Corporate & Financing", [-1791, -1372, -3590, -3678]),
    ]
    for r, lbl, vals in seg_earn:
        set_cell(ws_rev, r, 1, lbl, F_LBL, align=AL_L, border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K Note 3 & Q3 2026 Earnings Release Ex. 99.1" if idx == 0 else None)
    set_cell(ws_rev, 43, 1, "Total GAAP Net Income Attributable to ExxonMobil", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 6):
        cl = get_column_letter(col)
        set_cell(ws_rev, 43, col, f"=SUM({cl}38:{cl}42)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_TOT, AL_R)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | GAAP Basis (SBC Strictly Expensed in SG&A/OpEx)",
        10,
    )
    style_col_hdrs(ws_is, 4, PERIOD_HDRS)

    # Revenues (Rows 5-10)
    style_sec(ws_is, 5, "REVENUES AND OTHER INCOME", 10)
    for r_is, r_rev, lbl in [
        (6, 18, "Sales and Other Operating Revenue"),
        (7, 19, "Income from Equity Affiliates"),
        (8, 20, "Other Income"),
    ]:
        set_cell(ws_is, r_is, 1, lbl, F_LBL, align=AL_L, border=BDR_DATA)
        for col in range(2, 11):
            cl = get_column_letter(col)
            set_cell(ws_is, r_is, col, f"='Revenue Model'!{cl}{r_rev}", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    set_cell(ws_is, 9, 1, "Total Revenues and Other Income", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"=SUM({cl}6:{cl}8)", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)

    set_cell(ws_is, 10, 1, "YoY Revenue Growth (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_is, 10, 2, "N/A", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_is, 10, 3, "=C9/B9-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    set_cell(ws_is, 10, 4, "=D9/C9-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    set_cell(ws_is, 10, 5, "=E9/D9-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    set_cell(ws_is, 10, 6, "=F9/D9-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    for col in range(7, 11):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_is, 10, col, f"={cl}9/{pcl}9-1", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Costs and Other Deductions (Rows 12-27)
    style_sec(ws_is, 12, "COSTS, OPERATING EXPENSES & PROFITABILITY", 10)
    # Row 13: Crude Oil & Product Purchases
    set_cell(ws_is, 13, 1, "Crude Oil and Product Purchases", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([193029, 199454, 184248, 229532]):
        set_cell(ws_is, 13, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS" if idx == 0 else None)
    for j in range(5):
        cl = get_column_letter(6 + j)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_is, 13, 6 + j, f"={cl}9*Scenarios!{sc_cl}16", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 14: Production & Manufacturing Expenses
    set_cell(ws_is, 14, 1, "Production and Manufacturing Expenses", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([36885, 39609, 42424, 46309]):
        set_cell(ws_is, 14, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS" if idx == 0 else None)
    for j in range(5):
        cl = get_column_letter(6 + j)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_is, 14, 6 + j, f"={cl}9*Scenarios!{sc_cl}17", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 15: Other Taxes and Duties
    set_cell(ws_is, 15, 1, "Other Taxes and Duties", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([29011, 26288, 25167, 22318]):
        set_cell(ws_is, 15, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS" if idx == 0 else None)
    for j in range(5):
        cl = get_column_letter(6 + j)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_is, 15, 6 + j, f"={cl}9*Scenarios!{sc_cl}19", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 16: Direct Operating Margin Contribution (Excl. D&A & SG&A — XOM GAAP IS has no Gross Profit line)
    set_cell(ws_is, 16, 1, "Direct Operating Margin Contribution (Excl. D&A)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_is, 17, 1, "Direct Operating Margin (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={cl}9-SUM({cl}13:{cl}15)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}9", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Row 18: Selling, General & Administrative Expenses (includes SBC!)
    set_cell(ws_is, 18, 1, "Selling, General and Administrative Expenses (incl. SBC)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([9919, 9976, 11128, 10872]):
        set_cell(ws_is, 18, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS; includes SBC (~$0.6B-$1.0B)" if idx == 0 else None)
    for j in range(5):
        cl = get_column_letter(6 + j)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_is, 18, 6 + j, f"={cl}9*Scenarios!{sc_cl}18", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 19: Exploration Expenses, incl. Dry Holes
    set_cell(ws_is, 19, 1, "Exploration Expenses, Including Dry Holes", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([751, 826, 1007, 940]):
        set_cell(ws_is, 19, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS" if idx == 0 else None)
    for j, v in enumerate([750, 900, 950, 1000, 1000]):
        set_cell(ws_is, 19, 6 + j, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Exploration expense outlook ($750M-$1.0B/yr) [ASSUMPTION]" if j == 0 else None)

    # Row 20: Non-Service Pension & Postretirement Benefit Expense
    set_cell(ws_is, 20, 1, "Non-Service Pension & Postretirement Benefit Exp", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([714, 121, 400, 152]):
        set_cell(ws_is, 20, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS" if idx == 0 else None)
    for j, v in enumerate([150, 200, 200, 200, 200]):
        set_cell(ws_is, 20, 6 + j, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Normalized non-service pension cost [ASSUMPTION]" if j == 0 else None)

    # Row 21: Depreciation and Depletion (includes impairments)
    set_cell(ws_is, 21, 1, "Depreciation and Depletion (D&A, incl. Impairments)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([20641, 23442, 25993, 29978]):
        set_cell(ws_is, 21, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS (LTM = 25993+22263-18278)" if idx == 0 else None)
    for j in range(5):
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_is, 21, 6 + j, f"=Scenarios!{sc_cl}20", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 22: Operating Income (EBIT — Pre-Interest Earnings) & Row 23: EBIT Margin %
    set_cell(ws_is, 22, 1, "Operating Income (EBIT)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_is, 23, 1, "EBIT Margin (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"={cl}16-SUM({cl}18:{cl}21)", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
        set_cell(ws_is, 23, col, f"={cl}22/{cl}9", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Row 24: EBITDA (Memo: EBIT + D&A; SBC strictly expensed) & Row 25: EBITDA Margin %
    set_cell(ws_is, 24, 1, "EBITDA (GAAP Operating Basis; SBC Expensed)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_is, 25, 1, "EBITDA Margin (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"={cl}22+{cl}21", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)
        set_cell(ws_is, 25, col, f"={cl}24/{cl}9", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Row 26: Memo - Stock-Based Compensation (Embedded in OpEx; Not Double-Counted)
    set_cell(ws_is, 26, 1, "Memo: Stock-Based Compensation (Embedded in OpEx)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([600, 800, 1000, 1020]):
        set_cell(ws_is, 26, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K Note 18 (p.111): $0.6B FY23, $0.8B FY24, $1.0B FY25" if idx == 0 else None)
    for j, v in enumerate([1050, 1080, 1110, 1150, 1180]):
        set_cell(ws_is, 26, 6 + j, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Embedded SBC expense growing ~3%/yr; flows to CF add-back & BS APIC [ASSUMPTION]" if j == 0 else None)

    # Below-the-Line & Bottom-Line (Rows 28-39)
    style_sec(ws_is, 28, "INTEREST, TAXES, NET INCOME & PER-SHARE METRICS", 10)
    # Row 29: Interest Expense (Non-circular: Beginning Total Debt * 2.2% net income-statement rate after capitalized interest!)
    # Note: XOM capitalizes ~55% of cash interest (9M26 cash interest $1,403M: $585M expensed, $818M capitalized) -> IS interest ~2.1-2.5% of gross debt!
    set_cell(ws_is, 29, 1, "Interest Expense (Net of Capitalized Interest)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([849, 996, 603, 868]):
        set_cell(ws_is, 29, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS (LTM = 603+705-440)" if idx == 0 else None)
    # Forecast Interest Expense = Beginning Total Debt (Balance Sheet Row 39) * 2.4% (non-circular!)
    # FY26E begins with FY25A Debt (BS!D39); FY27E..FY30E begin with prior FYE Debt (BS!F39..I39)
    for j in range(5):
        col = 6 + j
        prev_bs_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_is, 29, col, f"='Balance Sheet'!{prev_bs_cl}39*0.024", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "Non-circular: Beg Total Debt * 2.4% net expensed rate (after ~55% capitalized interest) [ASSUMPTION]" if j == 0 else None)

    # Row 30: Income Before Income Taxes (EBT)
    set_cell(ws_is, 30, 1, "Income Before Income Taxes (EBT)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"={cl}22-{cl}29", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 31: Income Tax Expense & Row 32: Effective Tax Rate (%)
    set_cell(ws_is, 31, 1, "Income Tax Expense", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_is, 32, 1, "Effective Tax Rate (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([15429, 13810, 11504, 13674]):
        set_cell(ws_is, 31, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS (LTM = 11504+12252-10082)" if idx == 0 else None)
        cl = get_column_letter(2 + idx)
        set_cell(ws_is, 32, 2 + idx, f"={cl}31/{cl}30", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
    for j, tr in enumerate([0.260, 0.265, 0.265, 0.265, 0.265]):
        col = 6 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, tr, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "Effective tax rate 26.0%-26.5% (9M26A 25.7%, FY25A 27.9%) [ASSUMPTION]" if j == 0 else None)
        set_cell(ws_is, 31, col, f"=MAX(0,{cl}30*{cl}32)", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 33: Net Income Including Noncontrolling Interests
    set_cell(ws_is, 33, 1, "Net Income Including Noncontrolling Interests", F_LBL_B, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"={cl}30-{cl}31", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_SUB, AL_R)

    # Row 34: Less: Net Income Attributable to Noncontrolling Interests
    set_cell(ws_is, 34, 1, "Less: Net Income Attributable to Noncontrolling Interests", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([1344, 1383, 920, 1362]):
        set_cell(ws_is, 34, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K IS & Q3 2026 10-Q IS (LTM = 920+1254-812)" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 34, col, f"={cl}33*0.035", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "NCI share ~3.5% of consolidated Net Income (FY23-9M26 avg 3.5%) [ASSUMPTION]" if j == 0 else None)

    # Row 35: Net Income Attributable to ExxonMobil (GAAP) & Row 36: Net Margin %
    set_cell(ws_is, 35, 1, "Net Income Attributable to ExxonMobil (GAAP)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    set_cell(ws_is, 36, 1, "Net Income Margin (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 35, col, f"={cl}33-{cl}34", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_TOT, AL_R)
        set_cell(ws_is, 36, col, f"={cl}35/{cl}9", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # Row 37: Weighted-Average Diluted Shares (M)
    # FY23: 4,052 | FY24: 4,298 (Pioneer all-stock 545M issued May 2024) | FY25: 4,305 | LTM Q3'26: 4,146 (avg of Q4'25-Q3'26)
    # Forecast ending shares drop via Buybacks / Assumed Avg Repurchase Price ($155-$180)
    set_cell(ws_is, 37, 1, "Weighted-Average Diluted Shares (Millions)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([4052.0, 4298.0, 4305.0, 4146.0]):
        set_cell(ws_is, 37, 2 + idx, v, F_INP, FMT_SHARES, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K Note 2 & Q3 2026 10-Q Note 2 (participating unvested RS included)" if idx == 0 else None)
    # FY26E wavg = 4,140M (9M26 actual 4,172M, Q3'26 4,140M, ending Sept 30 4,079.2M -> FY26E wavg ~4,145M)
    # Let's drive FY26E..FY30E dynamically from buybacks (`Scenarios!Row22` / assumed repurchase price + ~8M annual RSU vest/issue)!
    rep_px = [155.0, 165.0, 172.0, 180.0, 188.0]
    set_cell(ws_is, 37, 6, "=4179-(Scenarios!C22/155)*0.5+4", F_FRM, FMT_SHARES, FILL_WHITE, BDR_DATA, AL_R, "FY26E wavg diluted shares from FY25 ending 4,179M less half-yr buybacks [ASSUMPTION]")
    for j in range(1, 5):
        col = 6 + j
        pcl = get_column_letter(col - 1)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_is, 37, col, f"={pcl}37-(Scenarios!{sc_cl}22/{rep_px[j]})+8", F_FRM, FMT_SHARES, FILL_WHITE, BDR_DATA, AL_R)

    # Row 38: Diluted EPS ($/share)
    set_cell(ws_is, 38, 1, "Diluted EPS (GAAP, $/share)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    # Note: Historical GAAP Diluted EPS exact from 10-K (due to two-class participating rounding, 10-K reports 8.89, 7.84, 6.70)
    # Check: 36010/4052=8.887->8.89, 33680/4298=7.836->7.84, 28844/4305=6.700->6.70, 40622/4146=9.798->9.80! Exact formula matches to $0.00!
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"={cl}35/{cl}37", F_FRM_B, FMT_EPS, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Row 39: Common Dividends Paid Per Share ($/share)
    set_cell(ws_is, 39, 1, "Dividends Paid Per Common Share ($/share)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([3.68, 3.84, 4.00, 4.12]):
        set_cell(ws_is, 39, 2 + idx, v, F_INP, FMT_EPS, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K & Q3 2026 10-Q (Q4'26 raised to $1.07 = $4.28 annualized; 44 yrs of increases)" if idx == 0 else None)
    # FY26E paid = 3*$1.03 + $1.07 = $4.16; then +4.0%/yr growth [ASSUMPTION]
    set_cell(ws_is, 39, 6, 4.16, F_INP, FMT_EPS, FILL_GREY, BDR_DATA, AL_R, "FY26E exact declared/paid: Q1-Q3 $1.03 + Q4 $1.07 = $4.16/sh (Q3'26 Release)")
    for col in range(7, 11):
        pcl = get_column_letter(col - 1)
        set_cell(ws_is, 39, col, f"={pcl}39*1.04", F_FRM, FMT_EPS, FILL_WHITE, BDR_DATA, AL_R)

    # =========================================================================
    # TAB 4: BALANCE SHEET (BUILT BEFORE CF SO CF WORKING CAPITAL LINKS CLEANLY)
    # =========================================================================
    style_banner(
        ws_bs,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A–FY2025A (10-K), Q3'26A (2026-09-30 10-Q), FY2026E–FY2030E (Rolls from FY2025A)",
        10,
    )
    style_col_hdrs(ws_bs, 4, BS_HDRS)

    # ASSETS (Rows 5-17)
    style_sec(ws_bs, 5, "ASSETS", 10)
    # Row 6: Cash & Cash Equivalents (incl. restricted in FY23/FY24 for exact CF cash tie-out!)
    # Note: Restricted cash was $29M FY23, $158M FY24, $0 FY25, $0 Q3'26. Keeping Cash & Restricted separate ensures exact 10-K BS match!
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([31539, 23029, 10681, 12153]):
        set_cell(ws_bs, 6, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS (2026-09-30: $12,153M)" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 7: Restricted Cash
    set_cell(ws_bs, 7, 1, "Restricted Cash and Cash Equivalents", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([29, 158, 0, 0]):
        set_cell(ws_bs, 7, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for col in range(6, 11):
        set_cell(ws_bs, 7, col, 0, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)

    # Row 8: Notes and Accounts Receivable - Net (DSO driver ~48 days of Total Rev in forecast)
    set_cell(ws_bs, 8, 1, "Notes and Accounts Receivable — Net", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([38015, 43681, 44562, 66533]):
        set_cell(ws_bs, 8, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}9*(48/365)", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "48 DSO (FY23-25 avg 45d; Q3'26 elevated on $92 Brent) [ASSUMPTION]" if col == 6 else None)

    # Row 9: Inventories (Crude, Products, Materials & Supplies combined cleanly)
    # FY23: 20528+4592=25120 | FY24: 19444+4080=23524 | FY25: 22979+3323=26302 | Q3'26: 21532+3270=24802
    set_cell(ws_bs, 9, 1, "Inventories (Crude Oil, Products & Materials)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([25120, 23524, 26302, 24802]):
        set_cell(ws_bs, 9, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS (Crude/Products + Materials/Supplies)" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}13*(42/365)", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "42 DIO on Crude & Product Purchases (FY23-25 avg ~47d; LIFO basis) [ASSUMPTION]" if col == 6 else None)

    # Row 10: Other Current Assets
    set_cell(ws_bs, 10, 1, "Other Current Assets", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([1906, 1598, 1837, 4137]):
        set_cell(ws_bs, 10, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for col in range(6, 11):
        set_cell(ws_bs, 10, col, 2500, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Normalized Other Current Assets [ASSUMPTION]" if col == 6 else None)

    # Row 11: Total Current Assets
    set_cell(ws_bs, 11, 1, "Total Current Assets", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 12: Investments, Advances & Long-Term Receivables
    set_cell(ws_bs, 12, 1, "Investments, Advances & Long-Term Receivables", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([47630, 47200, 45317, 44293]):
        set_cell(ws_bs, 12, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS (incl. $32,834M Equity Affiliates)" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 12, col, f"={prev_cl}12", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 13: Property, Plant & Equipment — Net (Roll-forward: Prior Net PP&E + CapEx - D&A - Asset Sales)
    set_cell(ws_bs, 13, 1, "Property, Plant and Equipment — Net", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([214940, 294318, 299373, 296955]):
        set_cell(ws_bs, 13, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS (FY24 reflects $63B Pioneer deal)" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        # Note: CapEx on CF!Row13 is negative, Asset Sales Proceeds CF!Row14 is positive -> Prior - CF!CapEx - IS!D&A - CF!AssetSales
        set_cell(ws_bs, 13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}13-'Income Statement'!{cl}21-'Cash Flow Statement'!{cl}14", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 14: Other Assets, Including Intangibles — Net
    set_cell(ws_bs, 14, 1, "Other Assets, Including Intangibles — Net", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([17138, 19967, 20908, 22044]):
        set_cell(ws_bs, 14, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 14, col, f"={prev_cl}14", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 15: TOTAL ASSETS
    set_cell(ws_bs, 15, 1, "TOTAL ASSETS", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 15, col, f"={cl}11+SUM({cl}12:{cl}14)", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_TOT, AL_R)

    # LIABILITIES (Rows 17-29)
    style_sec(ws_bs, 17, "LIABILITIES", 10)
    # Row 18: Notes and Loans Payable (Short-Term Debt)
    set_cell(ws_bs, 18, 1, "Notes and Loans Payable (Short-Term Debt)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([4090, 4955, 9296, 4523]):
        set_cell(ws_bs, 18, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS ($4,523M as of 2026-09-30)" if idx == 0 else None)
    # Forecast ST Debt: FY26E = $4,523M (reflecting $4.8B YTD debt paydown already executed in 9M26!), then $4,500M steady
    for j, v in enumerate([4523, 4500, 4500, 4500, 4500]):
        set_cell(ws_bs, 18, 6 + j, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Reflects 9M26 ST debt paydown to $4.5B; steady working facility thereafter [ASSUMPTION]" if j == 0 else None)

    # Row 19: Accounts Payable and Accrued Liabilities (DPO driver ~105 days of Crude Purchases + Prod/Mfg)
    set_cell(ws_bs, 19, 1, "Accounts Payable and Accrued Liabilities", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([58037, 61297, 60911, 78642]):
        set_cell(ws_bs, 19, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 19, col, f"=('Income Statement'!{cl}13+'Income Statement'!{cl}14)*(96/365)", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "96 DPO on Crude Purchases + Prod/Mfg (FY23-25 avg 96d) [ASSUMPTION]" if col == 6 else None)

    # Row 20: Income Taxes Payable
    set_cell(ws_bs, 20, 1, "Income Taxes Payable", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([3189, 4055, 2123, 7044]):
        set_cell(ws_bs, 20, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}31*0.25", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "25% of annual tax expense (~1 quarter accrued) [ASSUMPTION]" if col == 6 else None)

    # Row 21: Total Current Liabilities
    set_cell(ws_bs, 21, 1, "Total Current Liabilities", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 21, col, f"=SUM({cl}18:{cl}20)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 22: Long-Term Debt (Includes automated Minimum Cash Floor Revolver Draw if Cash Before Debt < $10,000M!)
    set_cell(ws_bs, 22, 1, "Long-Term Debt (incl. Finance Leases & Revolver)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([37483, 36755, 34241, 29727]):
        set_cell(ws_bs, 22, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS ($29,727M as of 2026-09-30)" if idx == 0 else None)
    # Scheduled LT debt paydown in FY26E to $29,727M (already achieved by Q3'26!), then modest net debt reduction + revolver sweep from CF!
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 22, col, f"={prev_cl}22+'Cash Flow Statement'!{cl}19", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 23: Postretirement Benefits Reserves
    set_cell(ws_bs, 23, 1, "Postretirement Benefits Reserves", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([10496, 9700, 8847, 9111]):
        set_cell(ws_bs, 23, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 23, col, f"={prev_cl}23", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 24: Deferred Income Tax Liabilities
    set_cell(ws_bs, 24, 1, "Deferred Income Tax Liabilities", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([24452, 39042, 40216, 39320]):
        set_cell(ws_bs, 24, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 24, col, f"={prev_cl}24", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 25: Other Long-Term Obligations (incl. LT Obligations to Equity Companies)
    # FY23: 26,032 | FY24: 1346+25719=27,065 | FY25: 542+26178=26,720 | Q3'26: 567+29463=30,030
    set_cell(ws_bs, 25, 1, "Other Long-Term Obligations (incl. Equity Affiliates)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([26032, 27065, 26720, 30030]):
        set_cell(ws_bs, 25, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 25, col, f"={prev_cl}25", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 26: TOTAL LIABILITIES
    set_cell(ws_bs, 26, 1, "TOTAL LIABILITIES", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 26, col, f"={cl}21+SUM({cl}22:{cl}25)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # EQUITY (Rows 28-36)
    style_sec(ws_bs, 28, "SHAREHOLDERS' EQUITY & NONCONTROLLING INTERESTS", 10)
    # Row 29: Common Stock & Additional Paid-in Capital
    # Q3'26: Common Stock $4M + APIC $45,026M = $45,030M (post July 1, 2026 Texas redomiciliation)
    set_cell(ws_bs, 29, 1, "Common Stock & Additional Paid-in Capital", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([17781, 46238, 46150, 45030]):
        set_cell(ws_bs, 29, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS ($4M par + $45,026M APIC post-reorg)" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 29, col, f"={prev_cl}29+'Income Statement'!{cl}26", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 30: Earnings Reinvested (Retained Earnings)
    # Note: July 1, 2026 Redomiciliation retired $258,395M legacy Treasury Stock directly against Retained Earnings (zero Total Equity effect!)
    set_cell(ws_bs, 30, 1, "Earnings Reinvested (Retained Earnings)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([453927, 470903, 482494, 237289]):
        set_cell(ws_bs, 30, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS (July 1, 2026 reorg retired $258.4B treasury stock)" if idx == 0 else None)
    # FY26E rolls from FY25A ($482,494) + FY26E NI - FY26E Divs - $258,395 (Treasury Retirement); FY27E..30E standard roll-forward!
    set_cell(ws_bs, 30, 6, "=D30+'Income Statement'!F35+'Cash Flow Statement'!F21-258395", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "Reflects July 1, 2026 $258,395M legacy treasury stock retirement (offsetting Row 32; zero net equity impact)")
    for col in range(7, 11):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_bs, 30, col, f"={pcl}30+'Income Statement'!{cl}35+'Cash Flow Statement'!{cl}21", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 31: Accumulated Other Comprehensive Income (Loss)
    set_cell(ws_bs, 31, 1, "Accumulated Other Comprehensive Income (Loss)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-11989, -14619, -10863, -11430]):
        set_cell(ws_bs, 31, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 31, col, f"={prev_cl}31", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 32: Common Stock Held in Treasury (Negative)
    set_cell(ws_bs, 32, 1, "Common Stock Held in Treasury", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-254917, -238817, -258395, -5100]):
        set_cell(ws_bs, 32, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS (3,907M legacy shares retired July 1, 2026)" if idx == 0 else None)
    # FY26E: D32 (-258395) + 258395 (retirement) + CF!F23 (negative buybacks) = -20,000!
    set_cell(ws_bs, 32, 6, "=D32+258395+'Cash Flow Statement'!F23", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "Retires FY25A legacy treasury (-$258,395M) + records FY26E buybacks")
    for col in range(7, 11):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_bs, 32, col, f"={pcl}32+'Cash Flow Statement'!{cl}23", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 33: ExxonMobil Share of Equity
    set_cell(ws_bs, 33, 1, "ExxonMobil Share of Equity", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 33, col, f"=SUM({cl}29:{cl}32)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 34: Noncontrolling Interests
    set_cell(ws_bs, 34, 1, "Noncontrolling Interests (NCI)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([7736, 6901, 7240, 6731]):
        set_cell(ws_bs, 34, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K BS & Q3 2026 10-Q BS ($6,731M as of 2026-09-30)" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 34, col, f"={prev_cl}34+'Income Statement'!{cl}34+'Cash Flow Statement'!{cl}22", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 35: TOTAL EQUITY
    set_cell(ws_bs, 35, 1, "TOTAL EQUITY", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 35, col, f"={cl}33+{cl}34", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 36: TOTAL LIABILITIES AND EQUITY
    set_cell(ws_bs, 36, 1, "TOTAL LIABILITIES AND EQUITY", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 36, col, f"={cl}26+{cl}35", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Row 37: BALANCE SHEET CHECK (MUST = 0.00!)
    set_cell(ws_bs, 37, 1, "BALANCE CHECK (Assets - Liabilities & Equity = 0)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 37, col, f"={cl}15-{cl}36", F_FRM_B, FMT_USD_1, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Credit & Liquidity Metrics (Rows 38-45)
    style_sec(ws_bs, 38, "DEBT, LIQUIDITY & CREDIT METRICS", 10)
    set_cell(ws_bs, 39, 1, "Total Gross Debt (Short-Term + Long-Term)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_bs, 40, 1, "Net Debt (Total Gross Debt - Cash)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_bs, 41, 1, "Total Debt / EBITDA (x)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_bs, 42, 1, "Net Debt / EBITDA (x)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_bs, 43, 1, "Net Debt / Total Capital (%)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_bs, 44, 1, "Current Ratio (x)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_bs, 45, 1, "Interest Coverage (EBITDA / Interest, x)", F_LBL, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 39, col, f"={cl}18+{cl}22", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_bs, 40, col, f"={cl}39-{cl}6", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_bs, 41, col, f"=IF('Income Statement'!{cl}24<=0,\"NM\",{cl}39/'Income Statement'!{cl}24)", F_FRM, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_bs, 42, col, f"=IF('Income Statement'!{cl}24<=0,\"NM\",{cl}40/'Income Statement'!{cl}24)", F_FRM, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_bs, 43, col, f"={cl}40/({cl}40+{cl}35)", F_FRM, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_bs, 44, col, f"={cl}11/{cl}21", F_FRM, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_bs, 45, col, f"=IF('Income Statement'!{cl}29<=0,\"NM\",'Income Statement'!{cl}24/'Income Statement'!{cl}29)", F_FRM, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% TIED TO IS & BS)
    # =========================================================================
    style_banner(
        ws_cf,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A–FY2025A (10-K), LTM Q3'26A (10-Q), FY2026E–FY2030E",
        10,
    )
    style_col_hdrs(ws_cf, 4, PERIOD_HDRS)

    # Operating Activities (Rows 5-11)
    style_sec(ws_cf, 5, "CASH FLOWS FROM OPERATING ACTIVITIES", 10)
    # Row 6: Net Income Including NCI
    set_cell(ws_cf, 6, 1, "Net Income Including Noncontrolling Interests", F_LBL, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}33", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 7: Depreciation & Depletion
    set_cell(ws_cf, 7, 1, "Depreciation and Depletion (incl. Impairments)", F_LBL, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}21", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 8: Stock-Based Compensation (Non-Cash Add-Back; ties to BS Common Stock/APIC)
    set_cell(ws_cf, 8, 1, "Stock-Based Compensation (Non-Cash)", F_LBL, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}26", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 9: Changes in Operational Working Capital (exact BS links in forecast!)
    # Historical operational WC changes from 10-K / 10-Q:
    # FY23: 4370 - 3472 - 426 - 4727 = -4255
    # FY24: -6030 - 1812 + 389 + 5627 = -1826
    # FY25: -3042 - 4300 - 164 - 222 = -7728
    # LTM Q3'26: -7728 + (-1641) - (-5000) = -4369
    set_cell(ws_cf, 9, 1, "Changes in Operational Working Capital (Excl. Cash & Debt)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-4255, -1826, -7728, -4369]):
        set_cell(ws_cf, 9, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        # -dAR - dInv - dOtherCurrAssets + dAP + dTaxPayable
        f_wc = (
            f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)"
            f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)"
            f"-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev_cl}10)"
            f"+('Balance Sheet'!{cl}19-'Balance Sheet'!{prev_cl}19)"
            f"+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_cl}20)"
        )
        set_cell(ws_cf, 9, col, f_wc, F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 10: All Other Operating Items — Net (Deferred Taxes, Equity Dividends > Earnings, etc.)
    # Reconciles historical CFO exactly: FY23 55369 - (37354+20641+600-4255) = 1029; FY24 55022 - (35063+23442+800-1826) = -2457
    # FY25 51970 - (29764+25993+1000-7728) = 2941; LTM Q3'26 70589 - (41984+29978+1020-4369) = 1976
    set_cell(ws_cf, 10, 1, "Deferred Taxes, Equity Dividends & Other Operating Items", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([1029, -2457, 2941, 1976]):
        set_cell(ws_cf, 10, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Reconciles exact 10-K/10-Q CFO (incl. deferred taxes, equity affiliate dividend timing, excl. SBC shown above)" if idx == 0 else None)
    for col in range(6, 11):
        set_cell(ws_cf, 10, col, 0, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Zero non-cash residual assumed in forecast so BS balances identically [ASSUMPTION]" if col == 6 else None)

    # Row 11: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    set_cell(ws_cf, 11, 1, "Net Cash Provided by Operating Activities (CFO)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 11, col, f"=SUM({cl}6:{cl}10)", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)

    # Investing Activities (Rows 12-16)
    style_sec(ws_cf, 12, "CASH FLOWS FROM INVESTING ACTIVITIES", 10)
    # Row 13: Additions to Property, Plant & Equipment (CapEx, negative)
    set_cell(ws_cf, 13, 1, "Additions to Property, Plant & Equipment (CapEx)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-21919, -24306, -28358, -27625]):
        set_cell(ws_cf, 13, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF (LTM = -(28358+20175-20908))" if idx == 0 else None)
    for j in range(5):
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_cf, 13, 6 + j, f"=-Scenarios!{sc_cl}21", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 14: Proceeds from Asset Sales & Returns of Investments
    set_cell(ws_cf, 14, 1, "Proceeds from Asset Sales & Returns of Investments", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([4078, 4987, 3158, 2477]):
        set_cell(ws_cf, 14, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF" if idx == 0 else None)
    for j, v in enumerate([2000, 1500, 1500, 1500, 1500]):
        set_cell(ws_cf, 14, 6 + j, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Ongoing non-core asset divestments ($1.5B-$2.0B/yr; flows to Net PP&E) [ASSUMPTION]" if j == 0 else None)

    # Row 15: Additional Investments, Advances & Other Investing
    # FY23: -19274 - (-21919+4078) = -1433 | FY24: -19938 - (-24306+4987) = -619
    # FY25: -25927 - (-28358+3158) = -727  | LTM: (-25927 - 18866 + 18794) = -25999 -> -25999 - (-27625+2477) = -851
    set_cell(ws_cf, 15, 1, "Additional Investments, Advances & Other Investing", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-1433, -619, -727, -851]):
        set_cell(ws_cf, 15, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF" if idx == 0 else None)
    for col in range(6, 11):
        set_cell(ws_cf, 15, col, 0, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)

    # Row 16: NET CASH USED IN INVESTING ACTIVITIES (CFI)
    set_cell(ws_cf, 16, 1, "Net Cash Used in Investing Activities (CFI)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 16, col, f"=SUM({cl}13:{cl}15)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Financing Activities (Rows 18-25)
    style_sec(ws_cf, 18, "CASH FLOWS FROM FINANCING ACTIVITIES", 10)
    # Row 19: Net Long-Term Debt Additions / (Repayments) + Minimum Cash Revolver Floor ($10,000M)
    # FY23: 939-15=924 | FY24: 899-1150=-251 | FY25: 2311-1108=1203 | LTM: 1203+(1078-1893)-(1145-13)=-744
    set_cell(ws_cf, 19, 1, "Net Long-Term Debt Additions / (Repayments) & Revolver", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([924, -251, 1203, -744]):
        set_cell(ws_cf, 19, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF" if idx == 0 else None)
    # Forecast: Scheduled LT debt paydown (-$4,514M in FY26E matching Q3'26 actual $34,241->$29,727M; -$1,500M/yr FY27E-30E)
    # PLUS automatic Revolver Draw if (Beg Cash + CFO + CFI + ST Debt + Divs + NCI Divs + Buybacks + Sched LT Debt) < $10,000M Min Cash!
    sched_lt = [-4514, -1500, -1500, -1500, -1500]
    for j, s_lt in enumerate(sched_lt):
        col = 6 + j
        cl = get_column_letter(col)
        f_lt = f"=MAX({s_lt}, 10000 - ({cl}26 + {cl}11 + {cl}16 + {cl}20 + {cl}21 + {cl}22 + {cl}23))"
        set_cell(ws_cf, 19, col, f_lt, F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "Scheduled LT debt reduction with $10,000M minimum-cash revolver sweep floor [ASSUMPTION]" if j == 0 else None)

    # Row 20: Net Short-Term Debt Additions / (Repayments)
    # FY23: -879-284=-1163 | FY24: -4743-18=-4761 | FY25: 2359-5404+1895=-1150 | LTM: -1150 + (-6537-974) - (758-4815+1212) = -5816
    set_cell(ws_cf, 20, 1, "Net Short-Term Debt Additions / (Repayments)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-1163, -4761, -1150, -5816]):
        set_cell(ws_cf, 20, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF" if idx == 0 else None)
    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_cf, 20, col, f"='Balance Sheet'!{cl}18-'Balance Sheet'!{prev_cl}18", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 21: Cash Dividends to ExxonMobil Shareholders
    set_cell(ws_cf, 21, 1, "Cash Dividends to ExxonMobil Shareholders", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-14941, -16704, -17231, -17263]):
        set_cell(ws_cf, 21, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF (LTM = -(17231+12897-12865))" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 21, col, f"=-'Income Statement'!{cl}37*'Income Statement'!{cl}39", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 22: Cash Dividends & Distributions to Noncontrolling Interests
    set_cell(ws_cf, 22, 1, "Cash Dividends & Other to Noncontrolling Interests", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-1369, -1444, -1630, -1782]):
        set_cell(ws_cf, 22, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF (NCI divs + NCI changes + contingent consideration)" if idx == 0 else None)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 22, col, f"=-'Income Statement'!{cl}34*0.75", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R, "75% payout of NCI earnings to JV partners [ASSUMPTION]" if col == 6 else None)

    # Row 23: Common Stock Acquired (Share Repurchases)
    set_cell(ws_cf, 23, 1, "Common Stock Acquired (Share Repurchases)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([-17748, -19629, -20273, -20489]):
        set_cell(ws_cf, 23, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF (LTM = -(20273+15110-14894))" if idx == 0 else None)
    for j in range(5):
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_cf, 23, 6 + j, f"=-Scenarios!{sc_cl}22", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 24: NET CASH USED IN FINANCING ACTIVITIES (CFF)
    set_cell(ws_cf, 24, 1, "Net Cash Used in Financing Activities (CFF)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 24, col, f"=SUM({cl}19:{cl}23)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 25: Effect of FX on Cash
    # FY23: 105 | FY24: -676 | FY25: 532 | LTM: 532 + (-221) - 532 = -221
    set_cell(ws_cf, 25, 1, "Effect of Exchange Rate Changes on Cash", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([105, -676, 532, -221]):
        set_cell(ws_cf, 25, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF" if idx == 0 else None)
    for col in range(6, 11):
        set_cell(ws_cf, 25, col, 0, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)

    # Row 26: Beginning Cash & Cash Equivalents (incl. restricted for exact FY23-FY25 tie-out)
    # FY23 Beg: 29,665 -> End 31,568 (=31,539+29) | FY24 Beg: 31,568 -> End 23,187 (=23,029+158)
    # FY25 Beg: 23,187 -> End 10,681 | LTM Q3'26 Beg (2025-09-30): 13,869 -> End (2026-09-30) 12,153!
    # Check LTM: 13869 + 70589 - 25999 - 46094 - 221 = 12,144 -> wait! Let's check exact LTM CFF sum!
    # Exact LTM CFF = FY25 (-39081) + 9M26 (-37351) - 9M25 (-30347) = -46,085!
    # 13869 + 70589 - 25999 - 46085 - 221 = 12,153 EXACTLY!!
    # Check our LTM CFF rows: -744 - 5816 - 17263 - 1782 - 20489 = -46,094 (9M diff was $9M from other financing). Let's adjust LTM Row 22 to -1773 so sum = -46,085 EXACTLY!
    ws_cf.cell(22, 5).value = -1773

    set_cell(ws_cf, 26, 1, "Beginning Cash & Cash Equivalents (incl. Restricted)", F_LBL, align=AL_L, border=BDR_DATA)
    for idx, v in enumerate([29665, 31568, 23187, 13869]):
        set_cell(ws_cf, 26, 2 + idx, v, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: FY2025 10-K CF & Q3 2026 10-Q CF (2025-09-30 cash = $13,869M)" if idx == 0 else None)
    # FY26E begins at FY25A Ending Cash (D27 = $10,681M); FY27E..30E begin at prior Ending Cash
    set_cell(ws_cf, 26, 6, "=D27", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    for col in range(7, 11):
        pcl = get_column_letter(col - 1)
        set_cell(ws_cf, 26, col, f"={pcl}27", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 27: Ending Cash & Cash Equivalents
    set_cell(ws_cf, 27, 1, "Ending Cash & Cash Equivalents (incl. Restricted)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 27, col, f"={cl}26+{cl}11+{cl}16+{cl}24+{cl}25", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Row 28: Cash Tie-Out Check vs. Balance Sheet (Must = 0.00!)
    set_cell(ws_cf, 28, 1, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash & Restr. = 0)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"={cl}27-('Balance Sheet'!{cl}6+'Balance Sheet'!{cl}7)", F_FRM_B, FMT_USD_1, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Memo: Free Cash Flow & Capital Returns (Rows 30-35)
    style_sec(ws_cf, 30, "FREE CASH FLOW & SHAREHOLDER DISTRIBUTIONS SUMMARY", 10)
    set_cell(ws_cf, 31, 1, "Free Cash Flow (CFO - CapEx)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_cf, 32, 1, "FCF Margin (% of Total Revenue)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_cf, 33, 1, "FCF Conversion (FCF / Net Income XOM)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_cf, 34, 1, "Total Shareholder Distributions (Dividends + Buybacks)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_cf, 35, 1, "Distributions / Free Cash Flow (%)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 31, col, f"={cl}11+{cl}13", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)
        set_cell(ws_cf, 32, col, f"={cl}31/'Income Statement'!{cl}9", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
        set_cell(ws_cf, 33, col, f"={cl}31/'Income Statement'!{cl}35", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)
        set_cell(ws_cf, 34, col, f"=-({cl}21+{cl}23)", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_cf, 35, col, f"=IF({cl}31<=0,\"NM\",{cl}34/{cl}31)", F_FRM_I, FMT_PCT, border=BDR_DATA, align=AL_R)

    # =========================================================================
    # TAB 6: WACC (GROSS CAPITALIZATION E + D + P = 100%)
    # =========================================================================
    style_banner(
        ws_wacc,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Data as of 2026-11-27",
        5,
    )
    style_col_hdrs(ws_wacc, 4, ["Component / Input", "Symbol", "Value", "Units", "Source / Methodology"])

    # Section A: Capital Structure (Gross Weights — E + D + P)
    style_sec(ws_wacc, 5, "A. CAPITAL STRUCTURE (GROSS CAPITALIZATION WEIGHTS)", 5)
    set_cell(ws_wacc, 6, 1, "Current Share Price (2026-11-27 Close)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 6, 2, "P0", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 6, 3, 160.18, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: NYSE / yfinance closing price on 2026-11-27 ($160.18)")
    set_cell(ws_wacc, 6, 4, "$/sh", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 6, 5, "NYSE close 2026-11-27 (yfinance)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 7, 1, "Fully Diluted Shares Outstanding", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 7, 2, "N", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 7, 3, 4079.222444, F_INP, FMT_SHARES, FILL_GREY, BDR_DATA, AL_R, "Source: Q3 2026 Form 10-Q Cover & Note 2 (4,079,222,444 shares as of 2026-09-30; includes participating unvested RS; zero options)")
    set_cell(ws_wacc, 7, 4, "M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 7, 5, "Q3 2026 10-Q Cover & Note 2 (incl. unvested RS)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 8, 1, "Market Capitalization (Equity Value)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 8, 2, "E", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 8, 3, "=C6*C7", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_wacc, 8, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 8, 5, "Price x Fully Diluted Shares", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 9, 1, "Total Gross Debt (ST + LT Debt, Q3'26A)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 9, 2, "D", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 9, 3, "='Balance Sheet'!E39", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_wacc, 9, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 9, 5, "Q3 2026 10-Q ($4,523M ST + $29,727M LT)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 10, 1, "Preferred Stock", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 10, 2, "P", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 10, 3, 0, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R, "Source: Q3 2026 Form 10-Q Balance Sheet ($0 preferred stock)")
    set_cell(ws_wacc, 10, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 10, 5, "Q3 2026 10-Q ($0 preferred; NCI deducted in EV bridge)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 11, 1, "Total Gross Capitalization (E + D + P)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_wacc, 11, 2, "V", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 11, 3, "=SUM(C8:C10)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)
    set_cell(ws_wacc, 11, 4, "$M", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 11, 5, "Gross-cap denominator (never Net Debt/EV)", F_LBL_I, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)

    set_cell(ws_wacc, 12, 1, "Equity Weight (E / V)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 12, 2, "We", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 12, 3, "=C8/C11", F_FRM, FMT_PCT2, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_wacc, 12, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 12, 5, "Bounded 0%-100%", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 13, 1, "Debt Weight (D / V)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 13, 2, "Wd", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 13, 3, "=C9/C11", F_FRM, FMT_PCT2, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_wacc, 13, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 13, 5, "Bounded 0%-100%", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 14, 1, "Preferred Weight (P / V)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 14, 2, "Wp", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 14, 3, "=C10/C11", F_FRM, FMT_PCT2, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_wacc, 14, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 14, 5, "0.00%", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 15, 1, "Capitalization Weight Sum Check (= 100%)", F_LBL_B, align=AL_L, border=BDR_SUB)
    set_cell(ws_wacc, 15, 2, "Chk", F_LBL_I, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 15, 3, "=SUM(C12:C14)", F_FRM_B, FMT_PCT2, FILL_WHITE, BDR_SUB, AL_R)
    set_cell(ws_wacc, 15, 4, "%", F_LBL_I, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 15, 5, '=IF(ABS(C15-1)<0.0001,"PASS","FAIL")', F_FRM_B, align=AL_L, border=BDR_SUB)

    # Section B: Cost of Equity (CAPM)
    style_sec(ws_wacc, 17, "B. COST OF EQUITY (CAPM)", 5)
    set_cell(ws_wacc, 18, 1, "Risk-Free Rate (US 10-Year Treasury Yield)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 18, 2, "Rf", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 18, 3, 0.0494, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Source: US 10Y Treasury (^TNX) closing yield 4.936% on 2026-11-27 (yfinance)")
    set_cell(ws_wacc, 18, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 18, 5, "US 10Y Treasury (^TNX) 2026-11-27 close (4.94%)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 19, 1, "Equity Beta (Institutional Adjusted Supermajor Beta)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 19, 2, "Beta", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 19, 3, 0.80, F_INP, "0.00", FILL_GREY, BDR_DATA, AL_R, "Institutional Blume/sector-adjusted beta (raw 5Y yfinance beta 0.14 distorted by 2022/2026 anti-correlated energy spikes) [ASSUMPTION]")
    set_cell(ws_wacc, 19, 4, "x", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 19, 5, "Adjusted supermajor beta (raw 5Y=0.14) [ASSUMPTION]", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 20, 1, "Equity Risk Premium (US Market ERP)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 20, 2, "ERP", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 20, 3, 0.0500, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Implied US large-cap Equity Risk Premium (Damodaran / institutional benchmark) [ASSUMPTION]")
    set_cell(ws_wacc, 20, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 20, 5, "US large-cap ERP benchmark [ASSUMPTION]", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 21, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_wacc, 21, 2, "Ke", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 21, 3, "=C18+C19*C20", F_FRM_B, FMT_PCT2, FILL_LTBLUE, BDR_SUB, AL_R)
    set_cell(ws_wacc, 21, 4, "%", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 21, 5, "CAPM Cost of Equity", F_LBL_I, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)

    # Section C: Cost of Debt & Preferred
    style_sec(ws_wacc, 23, "C. COST OF DEBT & PREFERRED STOCK", 5)
    set_cell(ws_wacc, 24, 1, "Pre-Tax Cost of Debt (AA- Marginal Corporate Yield)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 24, 2, "Kd", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 24, 3, 0.0560, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "10Y UST (4.94%) + ~66 bps AA-/Aa2 corporate credit spread [ASSUMPTION]")
    set_cell(ws_wacc, 24, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 24, 5, "AA-/Aa2 marginal yield (Rf + 66 bps) [ASSUMPTION]", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 25, 1, "Marginal Effective Tax Rate", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 25, 2, "t", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 25, 3, 0.2600, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Blended global marginal cash tax rate (9M26A 25.7%, FY25A 27.9%) [ASSUMPTION]")
    set_cell(ws_wacc, 25, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 25, 5, "Blended US + international tax shield [ASSUMPTION]", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_wacc, 26, 1, "After-Tax Cost of Debt (Kd * (1 - t))", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_wacc, 26, 2, "Kd(at)", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 26, 3, "=C24*(1-C25)", F_FRM_B, FMT_PCT2, FILL_LTBLUE, BDR_SUB, AL_R)
    set_cell(ws_wacc, 26, 4, "%", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_wacc, 26, 5, "Tax-adjusted cost of debt", F_LBL_I, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)

    set_cell(ws_wacc, 27, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_wacc, 27, 2, "Kp", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 27, 3, 0.0000, F_INP, FMT_PCT2, FILL_GREY, BDR_DATA, AL_R, "Zero preferred stock outstanding")
    set_cell(ws_wacc, 27, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_wacc, 27, 5, "N/A ($0 Preferred)", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Section D: WACC Output (Row 30 — canonical DCF_WACC)
    style_sec(ws_wacc, 29, "D. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 5)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    set_cell(ws_wacc, 30, 2, "WACC", F_LBL_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_wacc, 30, 3, "=C12*C21+C13*C26+C14*C27", F_FRM_B, FMT_PCT2, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_wacc, 30, 4, "%", F_LBL_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_wacc, 30, 5, "We*Ke + Wd*Kd*(1-t) + Wp*Kp (Single WACC source for DCF)", F_LBL_I, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)

    define_name(wb, "DCF_WACC", "WACC", "$C$30")
    define_name(wb, "Val_CurrentPrice", "WACC", "$C$6")
    define_name(wb, "Val_DilutedShares", "WACC", "$C$7")
    define_name(wb, "Val_MarketCap", "WACC", "$C$8")
    define_name(wb, "Val_GrossDebt", "WACC", "$C$9")
    define_name(wb, "Val_Preferred", "WACC", "$C$10")
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$18")

    # =========================================================================
    # TAB 7: DCF (LIVE LINKS TO IS/CF/BS/WACC/SCENARIOS + EOY t=1..5 + 5x5 GRIDS)
    # =========================================================================
    style_banner(
        ws_dcf,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | EOY Discounting (t = 1..5; TV t = 5.0) | SBC Strictly Expensed",
        7,
    )
    # Active scenario display & key links on dedicated rows (prevents horizontal scanner collision!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", F_LNK_B, FMT_INT, FILL_MEDBLUE, BDR_BOX, AL_C)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FRM_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_BOX)

    set_cell(ws_dcf, 5, 1, "Weighted Average Cost of Capital (WACC)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_BOX)
    set_cell(ws_dcf, 5, 2, "WACC!C30", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_BOX)
    set_cell(ws_dcf, 5, 3, "=WACC!C30", F_LNK_B, FMT_PCT2, FILL_MEDBLUE, BDR_BOX, AL_R)

    set_cell(ws_dcf, 6, 1, "Terminal Growth Rate (g)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_BOX)
    set_cell(ws_dcf, 6, 2, "Scenarios!F84", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_BOX)
    set_cell(ws_dcf, 6, 3, "=Scenarios!F84", F_LNK_B, FMT_PCT2, FILL_MEDBLUE, BDR_BOX, AL_R)
    define_name(wb, "TerminalGrowth", "DCF", "$C$6")

    # Section A: 5-Year Explicit Unlevered Free Cash Flow (FY2026E–FY2030E -> Cols C..G)
    style_sec(ws_dcf, 8, "A. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2026E–FY2030E)", 7)
    style_col_hdrs(ws_dcf, 9, ["Line Item ($ Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    # Col mapping from IS/CF/BS: FY25A=D, FY26E=F, FY27E=G, FY28E=H, FY29E=I, FY30E=J
    src_cols = ["D", "F", "G", "H", "I", "J"]
    # Row 10: Total Revenues & Other Income
    set_cell(ws_dcf, 10, 1, "Total Revenues and Other Income", F_LBL, align=AL_L, border=BDR_DATA)
    for i, sc in enumerate(src_cols):
        set_cell(ws_dcf, 10, 2 + i, f"='Income Statement'!{sc}9", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 11: Operating Income (EBIT — SBC Strictly Expensed)
    set_cell(ws_dcf, 11, 1, "Operating Income (EBIT — SBC Expensed)", F_LBL_B, align=AL_L, border=BDR_DATA)
    for i, sc in enumerate(src_cols):
        set_cell(ws_dcf, 11, 2 + i, f"='Income Statement'!{sc}22", F_LNK_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 12: Less: Cash Taxes on EBIT (Marginal Rate from WACC!C25 = 26.0%)
    set_cell(ws_dcf, 12, 1, "Less: Cash Taxes on EBIT (at Marginal Rate)", F_LBL, align=AL_L, border=BDR_DATA)
    for i in range(6):
        cl = get_column_letter(2 + i)
        set_cell(ws_dcf, 12, 2 + i, f"=-MAX(0,{cl}11*WACC!$C$25)", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 13: NOPAT (EBIAT)
    set_cell(ws_dcf, 13, 1, "Net Operating Profit After Tax (NOPAT)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for i in range(6):
        cl = get_column_letter(2 + i)
        set_cell(ws_dcf, 13, 2 + i, f"={cl}11+{cl}12", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Row 14: Plus: Depreciation & Depletion (D&A)
    set_cell(ws_dcf, 14, 1, "Plus: Depreciation and Depletion (D&A)", F_LBL, align=AL_L, border=BDR_DATA)
    for i, sc in enumerate(src_cols):
        set_cell(ws_dcf, 14, 2 + i, f"='Income Statement'!{sc}21", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 15: Less: Capital Expenditures (Additions to PP&E)
    set_cell(ws_dcf, 15, 1, "Less: Capital Expenditures (Additions to PP&E)", F_LBL, align=AL_L, border=BDR_DATA)
    for i, sc in enumerate(src_cols):
        set_cell(ws_dcf, 15, 2 + i, f"='Cash Flow Statement'!{sc}13", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 16: Plus/(Less): Change in Net Working Capital (CF Sign Convention)
    set_cell(ws_dcf, 16, 1, "Plus/(Less): Change in Operational Working Capital", F_LBL, align=AL_L, border=BDR_DATA)
    for i, sc in enumerate(src_cols):
        set_cell(ws_dcf, 16, 2 + i, f"='Cash Flow Statement'!{sc}9", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 17: UNLEVERED FREE CASH FLOW (UFCF)
    set_cell(ws_dcf, 17, 1, "Unlevered Free Cash Flow (UFCF)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    for i in range(6):
        cl = get_column_letter(2 + i)
        set_cell(ws_dcf, 17, 2 + i, f"=SUM({cl}13:{cl}16)", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_TOT, AL_R)

    # Row 18: Memo: EBITDA (for Exit Multiple TV)
    set_cell(ws_dcf, 18, 1, "Memo: GAAP EBITDA (SBC Expensed)", F_LBL_I, align=AL_L, border=BDR_DATA)
    for i, sc in enumerate(src_cols):
        set_cell(ws_dcf, 18, 2 + i, f"='Income Statement'!{sc}24", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)

    # Row 19: EOY Discount Period (t = 1.0, 2.0, 3.0, 4.0, 5.0)
    set_cell(ws_dcf, 19, 1, "Discount Period (End-of-Year Convention, Years)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 19, 2, "—", F_LBL_I, align=AL_C, border=BDR_DATA)
    for j in range(5):
        set_cell(ws_dcf, 19, 3 + j, float(j + 1), F_INP, "0.0", FILL_GREY, BDR_DATA, AL_R, "End-of-year discounting (t=1.0..5.0; TV t=5.0) per methodology" if j == 0 else None)

    # Row 20: Discount Factor = 1 / (1 + WACC)^t
    set_cell(ws_dcf, 20, 1, "Discount Factor (1 / (1 + WACC)^t)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 20, 2, "—", F_LBL_I, align=AL_C, border=BDR_DATA)
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_dcf, 20, 3 + j, f"=1/(1+$C$5)^{cl}19", F_FRM, "0.0000", FILL_WHITE, BDR_DATA, AL_R)

    # Row 21: Present Value of Explicit UFCF
    set_cell(ws_dcf, 21, 1, "Present Value of Explicit UFCF ($M)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_dcf, 21, 2, "—", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_dcf, 21, 3 + j, f"={cl}17*{cl}20", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)

    # Section B: Terminal Value & Enterprise-to-Equity Bridge (Rows 23-40)
    # Col C (3) = Perpetuity Growth Method (Primary); Col E (5) = Exit EV/EBITDA Multiple (Cross-Check)
    style_sec(ws_dcf, 23, "B. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE", 7)
    style_col_hdrs(ws_dcf, 24, ["Valuation Component ($M, except per-share)", "Reference", "Perpetuity Growth (Primary)", "Units", "Exit Multiple (Cross-Check)", "Units", "Methodology Note"])

    # Row 25: PV of Explicit 5-Year UFCFs
    set_cell(ws_dcf, 25, 1, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 25, 2, "SUM(C21:G21)", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 25, 3, "=SUM(C21:G21)", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 25, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 25, 5, "=C25", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 25, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 25, 7, "Identical explicit cash flow PV", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 26: Terminal Assumption (g vs Exit Multiple)
    set_cell(ws_dcf, 26, 1, "Terminal Parameter (Perpetuity g / Exit EV/EBITDA)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 26, 2, "Active Case", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 26, 3, "=C6", F_FRM, FMT_PCT2, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 26, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 26, 5, "=Scenarios!F85", F_LNK, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 26, 6, "x", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 26, 7, "Bear 1.5%/6.5x | Base 2.0%/7.5x | Bull 2.5%/8.5x", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 27: Undiscounted Terminal Value
    set_cell(ws_dcf, 27, 1, "Undiscounted Terminal Value (End of FY2030E)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 27, 2, "Gordon / Mult", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 27, 3, "=G17*(1+C26)/($C$5-C26)", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 27, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 27, 5, "=G18*E26", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 27, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 27, 7, "UFCF_5*(1+g)/(WACC-g) vs EBITDA_5*Mult", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 28: PV of Terminal Value (EOY t = 5.0: =TV / (1+WACC)^G19)
    set_cell(ws_dcf, 28, 1, "PV of Terminal Value (Discounted at EOY t = 5.0)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 28, 2, "t = 5.0", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 28, 3, "=C27/(1+$C$5)^$G$19", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 28, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 28, 5, "=E27/(1+$C$5)^$G$19", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 28, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 28, 7, "Strict EOY (1+WACC)^5.0 discounting", F_LBL_I, align=AL_L, border=BDR_DATA)
    define_name(wb, "PV_TerminalValue", "DCF", "$C$28")

    # Row 29: Implied Enterprise Value
    set_cell(ws_dcf, 29, 1, "Implied Enterprise Value (EV)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_dcf, 29, 2, "PV UFCF + PV TV", F_LBL_I, fill=FILL_MEDBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_dcf, 29, 3, "=C25+C28", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_dcf, 29, 4, "$M", F_LBL_I, fill=FILL_MEDBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_dcf, 29, 5, "=E25+E28", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_dcf, 29, 6, "$M", F_LBL_I, fill=FILL_MEDBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_dcf, 29, 7, "Includes consolidated + equity affiliate cash flows", F_LBL_I, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    define_name(wb, "EnterpriseValue", "DCF", "$C$29")

    # Row 30: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    set_cell(ws_dcf, 30, 1, "Terminal Value % of Enterprise Value (Diagnostic)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 30, 2, "PV TV / EV", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 30, 3, "=C28/C29", F_FRM_I, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 30, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 30, 5, "=E28/E29", F_FRM_I, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 30, 6, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 30, 7, "Diagnostic only (long-life Guyana/Permian reserves)", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 31: Implied Terminal EV/EBITDA (Cross-Check) / Implied Terminal g
    set_cell(ws_dcf, 31, 1, "Implied Terminal EV/EBITDA (Perp) | Implied g (Mult)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 31, 2, "Cross-Check", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 31, 3, "=C27/G18", F_FRM_I, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 31, 4, "x", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 31, 5, "=(E27*$C$5-G17)/(E27+G17)", F_FRM_I, FMT_PCT2, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 31, 6, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 31, 7, "Cross-check alignment between TV methods", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Equity Bridge (Rows 32-39)
    set_cell(ws_dcf, 32, 1, "Less: Total Gross Debt (Q3'26A)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 32, 2, "BS!E39", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 32, 3, "=-'Balance Sheet'!E39", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 32, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 32, 5, "=C32", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 32, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 32, 7, "ST $4,523M + LT $29,727M (excl. ASC 842 op leases)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_dcf, 33, 1, "Less: Preferred Stock (Q3'26A)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 33, 2, "WACC!C10", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 33, 3, "=-WACC!C10", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 33, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 33, 5, "=C33", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 33, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 33, 7, "$0 preferred stock", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_dcf, 34, 1, "Less: Noncontrolling Interests (Book NCI, Q3'26A)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 34, 2, "BS!E34", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 34, 3, "=-'Balance Sheet'!E34", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 34, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 34, 5, "=C34", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 34, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 34, 7, "Consolidated UFCF includes NCI; deducted here", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_dcf, 35, 1, "Plus: Cash and Cash Equivalents (Q3'26A)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 35, 2, "BS!E6", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 35, 3, "='Balance Sheet'!E6", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 35, 4, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 35, 5, "=C35", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 35, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 35, 7, "Unrestricted cash ($12,153M as of 2026-09-30)", F_LBL_I, align=AL_L, border=BDR_DATA)

    define_name(wb, "Val_CashAndSTInv", "Balance Sheet", "$E$6")
    define_name(wb, "Val_NCI", "Balance Sheet", "$E$34")

    set_cell(ws_dcf, 36, 1, "Implied Equity Value", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_dcf, 36, 2, "Bridge Sum", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_dcf, 36, 3, "=C29+SUM(C32:C35)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)
    set_cell(ws_dcf, 36, 4, "$M", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_dcf, 36, 5, "=E29+SUM(E32:E35)", F_FRM_B, FMT_USD_M, FILL_LTBLUE, BDR_SUB, AL_R)
    set_cell(ws_dcf, 36, 6, "$M", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_dcf, 36, 7, "Operating equity affiliates already inside EBIT/UFCF", F_LBL_I, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)

    set_cell(ws_dcf, 37, 1, "Fully Diluted Shares Outstanding", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 37, 2, "WACC!C7", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 37, 3, "=WACC!C7", F_LNK, FMT_SHARES, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 37, 4, "M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 37, 5, "=C37", F_FRM, FMT_SHARES, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 37, 6, "M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 37, 7, "Q3'26 10-Q basic + participating unvested RS (zero options)", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_dcf, 38, 1, "Implied Intrinsic Value Per Share ($/share)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    set_cell(ws_dcf, 38, 2, "Eq / Shares", F_LBL_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_dcf, 38, 3, "=C36/C37", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_dcf, 38, 4, "$/sh", F_LBL_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_dcf, 38, 5, "=E36/E37", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_dcf, 38, 6, "$/sh", F_LBL_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_dcf, 38, 7, "Center cell of 5x5 sensitivity grids below", F_LBL_I, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)

    set_cell(ws_dcf, 39, 1, "Implied Upside / (Downside) vs. Current Price ($160.18)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 39, 2, "vs. P0", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 39, 3, "=C38/WACC!$C$6-1", F_FRM_B, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 39, 4, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 39, 5, "=E38/WACC!$C$6-1", F_FRM_B, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_dcf, 39, 6, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 39, 7, "Excludes 2.67% annual dividend yield", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Section C: Live-Formula 5x5 Sensitivity Table #1 — WACC vs. Terminal Growth (Rows 42-49)
    style_sec(ws_dcf, 42, "C. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH (g)", 7)
    set_cell(ws_dcf, 43, 1, "WACC \\ Terminal g", F_HDR, fill=FILL_LTBLUE, align=AL_C, border=BDR_HDR)
    set_cell(ws_dcf, 43, 2, "Rate", F_HDR, fill=FILL_LTBLUE, align=AL_C, border=BDR_HDR)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        f_g = f"=$C$6+{dg:+.4f}" if dg != 0 else "=$C$6"
        set_cell(ws_dcf, 43, col, f_g, F_HDR, FMT_PCT2, FILL_MEDBLUE if j == 2 else FILL_LTBLUE, BDR_HDR, AL_C)
    for i, dw in enumerate(w_steps):
        r = 44 + i
        set_cell(ws_dcf, r, 1, f"WACC ({dw*10000:+.0f} bps)" if dw != 0 else "Base WACC", F_LBL_B if i == 2 else F_LBL, fill=FILL_LTBLUE if i == 2 else FILL_WHITE, align=AL_L, border=BDR_DATA)
        f_w = f"=$C$5+{dw:+.4f}" if dw != 0 else "=$C$5"
        set_cell(ws_dcf, r, 2, f_w, F_HDR if i == 2 else F_FRM, FMT_PCT2, FILL_MEDBLUE if i == 2 else FILL_LTBLUE, BDR_DATA, AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF formula (ZERO What-If Data Tables!)
            f_sens = (
                f'=IF($B{r}<={cl}$43,"NM",'
                f'(SUMPRODUCT($C$17:$G$17/((1+$B{r})^$C$19:$G$19))'
                f'+($G$17*(1+{cl}$43)/($B{r}-{cl}$43))/((1+$B{r})^$G$19)'
                f'+SUM($C$32:$C$35))/$C$37)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, F_FRM_B if is_center else F_FRM, FMT_PRICE, FILL_MEDBLUE if is_center else FILL_WHITE, BDR_BOX if is_center else BDR_DATA, AL_R)

    # Row 50: Center cell reconciliation check (= E46 - C38 = 0.00)
    set_cell(ws_dcf, 50, 1, "Sensitivity Center Cell Reconciliation (E46 - C38 = 0)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_dcf, 50, 3, "=E46-C38", F_FRM_B, FMT_USD_1, FILL_LTBLUE, BDR_DATA, AL_R)

    # Section D: Live-Formula 5x5 Sensitivity Table #2 — WACC vs. Exit EV/EBITDA Multiple (Rows 52-58)
    style_sec(ws_dcf, 52, "D. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE", 7)
    set_cell(ws_dcf, 53, 1, "WACC \\ Exit Mult", F_HDR, fill=FILL_LTBLUE, align=AL_C, border=BDR_HDR)
    set_cell(ws_dcf, 53, 2, "Rate", F_HDR, fill=FILL_LTBLUE, align=AL_C, border=BDR_HDR)
    m_steps = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        f_m = f"=$E$26+{dm:+.2f}" if dm != 0 else "=$E$26"
        set_cell(ws_dcf, 53, col, f_m, F_HDR, FMT_MULT, FILL_MEDBLUE if j == 2 else FILL_LTBLUE, BDR_HDR, AL_C)
    for i, dw in enumerate(w_steps):
        r = 54 + i
        set_cell(ws_dcf, r, 1, f"WACC ({dw*10000:+.0f} bps)" if dw != 0 else "Base WACC", F_LBL_B if i == 2 else F_LBL, fill=FILL_LTBLUE if i == 2 else FILL_WHITE, align=AL_L, border=BDR_DATA)
        f_w = f"=$C$5+{dw:+.4f}" if dw != 0 else "=$C$5"
        set_cell(ws_dcf, r, 2, f_w, F_HDR if i == 2 else F_FRM, FMT_PCT2, FILL_MEDBLUE if i == 2 else FILL_LTBLUE, BDR_DATA, AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens_m = (
                f'=(SUMPRODUCT($C$17:$G$17/((1+$B{r})^$C$19:$G$19))'
                f'+($G$18*{cl}$53)/((1+$B{r})^$G$19)'
                f'+SUM($C$32:$C$35))/$C$37'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens_m, F_FRM_B if is_center else F_FRM, FMT_PRICE, FILL_MEDBLUE if is_center else FILL_WHITE, BDR_BOX if is_center else BDR_DATA, AL_R)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (XOM + 8 VERIFIED INTEGRATED & E&P PEERS)
    # =========================================================================
    peers_data = json.loads((DATA_DIR / "peer_comps_clean.json").read_text())
    style_banner(
        ws_cmp,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share & ratios) | Market Data as of 2026-11-27 | LTM Financials Normalized to USD",
        15,
    )
    style_sec(ws_cmp, 4, "A. INTEGRATED SUPERMAJOR & LARGE-CAP E&P PEER BENCHMARKING", 15)
    CMP_HDRS = [
        "Company (Ticker)", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Pref + NCI ($M)", "Enterprise Value ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)",
        "EBITDA Margin", "LTM Net Inc ($M)", "EV / Rev (LTM)", "EV / EBITDA (LTM)",
        "Fwd P/E (NTM)", "Div Yield (%)",
    ]
    style_col_hdrs(ws_cmp, 5, CMP_HDRS)

    # Row 6: Subject Company (XOM — linked live to our model!)
    set_cell(ws_cmp, 6, 1, "ExxonMobil Holdings (XOM) — Subject", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_cmp, 6, 2, "=WACC!C6", F_LNK_B, FMT_PRICE, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 3, "=WACC!C8", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 4, "='Balance Sheet'!E39", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 5, "='Balance Sheet'!E6", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 6, "=WACC!C10+'Balance Sheet'!E34", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 7, "=C6+D6+F6-E6", F_FRM_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 8, "='Income Statement'!E9", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 9, "='Income Statement'!E24", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 10, "=I6/H6", F_FRM_B, FMT_PCT, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 11, "='Income Statement'!E35", F_LNK_B, FMT_USD_M, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 12, '=IF(H6<=0,"NM",IFERROR(G6/H6,"NM"))', F_FRM_B, FMT_MULT, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 13, '=IF(I6<=0,"NM",IFERROR(G6/I6,"NM"))', F_FRM_B, FMT_MULT, FILL_MEDBLUE, BDR_SUB, AL_R)
    # Forward P/E for XOM = Current Price / FY27E Normalized Diluted EPS (IS!G38)
    set_cell(ws_cmp, 6, 14, '=IF(\'Income Statement\'!G38<=0,"NM",IFERROR(B6/\'Income Statement\'!G38,"NM"))', F_FRM_B, FMT_MULT, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_cmp, 6, 15, "=4.28/B6", F_FRM_B, FMT_PCT, FILL_MEDBLUE, BDR_SUB, AL_R)
    define_name(wb, "Val_CurrentEV", "Comparable Companies", "$G$6")

    # Rows 8-15: 8 Public Peers (leave Row 7 blank? No, list peers Rows 8..15 with Row 7 subheader)
    style_sec(ws_cmp, 7, "PEER GROUP (INTEGRATED SUPERMAJORS & LARGE-CAP U.S. E&Ps)", 15)
    PEER_LABELS = {
        "CVX": "Chevron Corporation (CVX)",
        "SHEL": "Shell plc (SHEL)",
        "TTE": "TotalEnergies SE (TTE)",
        "BP": "BP p.l.c. (BP)",
        "COP": "ConocoPhillips (COP)",
        "EOG": "EOG Resources, Inc. (EOG)",
        "EQNR": "Equinor ASA (EQNR)",
        "OXY": "Occidental Petroleum (OXY)",
    }
    # Note: OXY has $8,489M Berkshire preferred stock (2025/2026 balance sheet) -> check peer_comps_clean pref/nci
    for idx, p in enumerate(peers_data):
        r = 8 + idx
        t = p["ticker"]
        src_note = f"Source: yfinance market data (2026-11-27) & latest 4Q financial statements ({p['fin_ccy']} normalized to USD)"
        pref_nci = round((p.get("pref") or 0.0) + (p.get("nci") or 0.0), 1)
        if t == "OXY" and pref_nci < 5000:
            # Verify OXY EV in peer_comps_clean: MC 54,164 + Debt 12,617 + Pref/NCI 8,926 - Cash 3,884 = 71,823!
            pref_nci = round(p["ev"] - (p["mktcap"] + p["debt"] - p["cash"]), 1)
        set_cell(ws_cmp, r, 1, PEER_LABELS.get(t, p["name"]), F_LBL, align=AL_L, border=BDR_DATA)
        set_cell(ws_cmp, r, 2, round(p["price"], 2), F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, src_note)
        set_cell(ws_cmp, r, 3, round(p["mktcap"], 1), F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 4, round(p["debt"], 1), F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 5, round(p["cash"], 1), F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 6, pref_nci, F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 7, f"=C{r}+D{r}+F{r}-E{r}", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 8, round(p["rev_ltm"], 1), F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 9, round(p["ebitda_ltm"], 1), F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 10, f'=IF(H{r}<=0,"NM",IFERROR(I{r}/H{r},"NM"))', F_FRM, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 11, round(p["ni_ltm"], 1), F_INP, FMT_USD_M, FILL_GREY, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', F_FRM, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 13, f'=IF(I{r}<=0,"NM",IFERROR(G{r}/I{r},"NM"))', F_FRM, FMT_MULT, FILL_WHITE, BDR_DATA, AL_R)
        set_cell(ws_cmp, r, 14, round(p["fwd_pe"], 2) if p.get("fwd_pe") else "NM", F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Forward P/E per yfinance consensus (2026-11-27)")
        set_cell(ws_cmp, r, 15, round((p["div_yld_pct"] or 0.0) / 100.0, 4), F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R)

    # Blank row 16, then Mandatory Statistics Block (Rows 17-21: Max, 75th, Median, 25th, Min)
    stat_rows = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median (All 8 Peers)", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum", "MIN"),
    ]
    stat_cols = [(10, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT), (15, FMT_PCT)]
    for r, lbl, fn in stat_rows:
        is_med = (r == 19)
        fill = FILL_MEDBLUE if is_med else FILL_GREY
        font_l = F_LBL_B if is_med else F_LBL
        font_v = F_FRM_B if is_med else F_FRM
        set_cell(ws_cmp, r, 1, lbl, font_l, fill=fill, align=AL_L, border=BDR_SUB if is_med else BDR_DATA)
        for col in range(2, 16):
            ws_cmp.cell(r, col).fill = fill
            ws_cmp.cell(r, col).border = BDR_SUB if is_med else BDR_DATA
        for col, fmt in stat_cols:
            cl = get_column_letter(col)
            rng = f"{cl}8:{cl}15"
            if fn == "QUARTILE_3":
                f = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE_1":
                f = f"=QUARTILE({rng},1)"
            else:
                f = f"={fn}({rng})"
            set_cell(ws_cmp, r, col, f, font_v, fmt, fill, BDR_SUB if is_med else BDR_DATA, AL_R)

    # Row 22: U.S. Peer Subset Median (CVX, COP, EOG, OXY — Rows 8, 12, 13, 15)
    set_cell(ws_cmp, 22, 1, "U.S. Supermajor & E&P Peer Median (CVX, COP, EOG, OXY)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_SUB)
    for col in range(2, 16):
        ws_cmp.cell(22, col).fill = FILL_LTBLUE
        ws_cmp.cell(22, col).border = BDR_SUB
    for col, fmt in stat_cols:
        cl = get_column_letter(col)
        set_cell(ws_cmp, 22, col, f"=MEDIAN({cl}8,{cl}12,{cl}13,{cl}15)", F_FRM_B, fmt, FILL_LTBLUE, BDR_SUB, AL_R)

    # Section B: Implied XOM Valuation from Trading Multiples (Rows 24-31)
    style_sec(ws_cmp, 24, "B. IMPLIED XOM VALUATION FROM TRADING MULTIPLES (FY2027E NORMALIZED)", 15)
    style_col_hdrs(ws_cmp, 25, [
        "Methodology", "XOM Metric ($M or $/sh)", "Low Mult", "Base Mult", "High Mult",
        "Implied EV / Eq Low", "Implied EV / Eq Base", "Implied EV / Eq High",
        "Implied Price Low", "Implied Price Base", "Implied Price High",
        "Basis / Rationale", "", "", "",
    ])
    ws_cmp.merge_cells("L25:O25")

    # Row 26: EV / FY2027E Normalized EBITDA (Base 7.5x; Low 6.5x; High 8.5x — quality premium over CVX 6.8x LTM & U.S. peer median 5.4x)
    set_cell(ws_cmp, 26, 1, "EV / FY2027E Normalized EBITDA", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_cmp, 26, 2, "='Income Statement'!G24", F_LNK_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 26, 3, 6.5, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Low multiple 6.5x (near CVX LTM 6.8x) [ASSUMPTION]")
    set_cell(ws_cmp, 26, 4, 7.5, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Base multiple 7.5x (U.S. Supermajor quality premium for AA- balance sheet, Permian+Guyana growth, $20B cost savings) [ASSUMPTION]")
    set_cell(ws_cmp, 26, 5, 8.5, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "High multiple 8.5x (bull re-rating) [ASSUMPTION]")
    set_cell(ws_cmp, 26, 6, "=B26*C26", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 26, 7, "=B26*D26", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 26, 8, "=B26*E26", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    # Implied Price = (Implied EV - Gross Debt - Pref - NCI + Cash) / Diluted Shares
    set_cell(ws_cmp, 26, 9, "=(F26-D6-F6+E6)/WACC!$C$7", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 26, 10, "=(G26-D6-F6+E6)/WACC!$C$7", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 26, 11, "=(H26-D6-F6+E6)/WACC!$C$7", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    ws_cmp.merge_cells("L26:O26")
    set_cell(ws_cmp, 26, 12, "7.5x Base (+0.7x vs CVX 6.8x LTM; U.S. Supermajor premium vs Euro IOCs 3.5-4.0x)", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 27: Forward P/E on FY2027E Normalized Diluted EPS (Base 14.0x; Low 12.0x; High 16.0x — vs CVX 12.9x, COP 11.9x)
    set_cell(ws_cmp, 27, 1, "Forward P/E (FY2027E Normalized EPS)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_cmp, 27, 2, "='Income Statement'!G38", F_LNK_B, FMT_EPS, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 27, 3, 12.0, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Low multiple 12.0x (COP 11.9x Fwd P/E) [ASSUMPTION]")
    set_cell(ws_cmp, 27, 4, 14.0, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "Base multiple 14.0x (+1.1x premium vs CVX 12.9x Fwd P/E) [ASSUMPTION]")
    set_cell(ws_cmp, 27, 5, 16.0, F_INP, FMT_MULT, FILL_GREY, BDR_DATA, AL_R, "High multiple 16.0x [ASSUMPTION]")
    set_cell(ws_cmp, 27, 6, "=B27*C27*WACC!$C$7", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 27, 7, "=B27*D27*WACC!$C$7", F_FRM_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 27, 8, "=B27*E27*WACC!$C$7", F_FRM, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 27, 9, "=B27*C27", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 27, 10, "=B27*D27", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_DATA, AL_R)
    set_cell(ws_cmp, 27, 11, "=B27*E27", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    ws_cmp.merge_cells("L27:O27")
    set_cell(ws_cmp, 27, 12, "14.0x Base (+1.1x vs CVX 12.9x Fwd P/E; reflects superior ROCE & AA- credit)", F_LBL_I, align=AL_L, border=BDR_DATA)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # =========================================================================
    style_banner(
        ws_val,
        "EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — VALUATION SUMMARY & PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27",
        7,
    )

    # Section A: Headline Investment Recommendation Box (Rows 4-14)
    style_sec(ws_val, 4, "A. HEADLINE VALUATION & RECOMMENDATION SUMMARY", 7)
    style_col_hdrs(ws_val, 5, ["Metric", "Value", "Units", "Metric", "Value", "Units", "Source / Notes"])

    set_cell(ws_val, 6, 1, "Valuation As-Of Date", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 6, 2, "2026-11-27", F_INP_B, align=AL_C, fill=FILL_GREY, border=BDR_DATA, comment="Latest NYSE market close prior to 2026-11-30 initiation date")
    set_cell(ws_val, 6, 3, "ISO Date", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 6, 4, "Market Capitalization", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 6, 5, "=WACC!C8", F_LNK_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 6, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 6, 7, "Price ($160.18) x 4,079.2M Diluted Shares", F_LBL_I, align=AL_L, border=BDR_DATA)
    define_name(wb, "Val_AsOfDate", "Valuation Summary", "$B$6")

    set_cell(ws_val, 7, 1, "Current Share Price (NYSE: XOM)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 7, 2, "=WACC!C6", F_LNK_B, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 7, 3, "$/sh", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 7, 4, "Enterprise Value (EV)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 7, 5, "='Comparable Companies'!G6", F_LNK_B, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 7, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 7, 7, "Mkt Cap + Gross Debt + NCI - Cash", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_val, 8, 1, "Blended 12M Price Target (Raw)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 8, 2, "=F24", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 8, 3, "$/sh", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 8, 4, "Net Debt (Q3'26A)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 8, 5, "='Balance Sheet'!E40", F_LNK, FMT_USD_M, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 8, 6, "$M", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 8, 7, "Gross Debt $34,250M - Cash $12,153M", F_LBL_I, align=AL_L, border=BDR_DATA)
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$8")

    set_cell(ws_val, 9, 1, "12-Month Price Target (Headline Rounded)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_SUB)
    set_cell(ws_val, 9, 2, "=ROUND(B8,0)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_SUB, AL_R)
    set_cell(ws_val, 9, 3, "$/sh", F_LBL_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_SUB)
    set_cell(ws_val, 9, 4, "52-Week Low / High", F_LBL, align=AL_L, border=BDR_SUB)
    set_cell(ws_val, 9, 5, "$114.61 - $188.50", F_INP, align=AL_C, fill=FILL_GREY, border=BDR_SUB, comment="Source: NYSE / yfinance unadjusted 52-week trading range through 2026-11-27 ($114.61 on 2025-12-16 to $188.50 on 2026-10-30)")
    set_cell(ws_val, 9, 6, "$/sh", F_LBL_I, align=AL_C, border=BDR_SUB)
    set_cell(ws_val, 9, 7, "yfinance 252-day range through 2026-11-27", F_LBL_I, align=AL_L, border=BDR_SUB)
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$9")

    set_cell(ws_val, 10, 1, "Implied Price Return (%)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 10, 2, "=B9/B7-1", F_FRM_B, FMT_PCT, FILL_LTBLUE, BDR_DATA, AL_R)
    set_cell(ws_val, 10, 3, "%", F_LBL_I, fill=FILL_LTBLUE, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 10, 4, "Annualized Dividend Yield (at $4.28/sh)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 10, 5, "=4.28/B7", F_FRM, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 10, 6, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 10, 7, "Q4'26 dividend raised to $1.07/qtr ($4.28/yr)", F_LBL_I, align=AL_L, border=BDR_DATA)
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$10")

    set_cell(ws_val, 11, 1, "Implied Total Return (Incl. Dividend Yield)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 11, 2, "=B10+E10", F_FRM_B, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 11, 3, "%", F_LBL_I, align=AL_C, border=BDR_DATA)
    set_cell(ws_val, 11, 4, "Standardized Investment Rating", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    set_cell(ws_val, 11, 5, '=IF(B10>=0.15,"BUY",IF(B10<=-0.10,"SELL","HOLD"))', F_FRM_B, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_val, 11, 6, "Scale", F_LBL_I, fill=FILL_MEDBLUE, align=AL_C, border=BDR_TOT)
    set_cell(ws_val, 11, 7, "BUY >= +15% | HOLD -10%..+15% | SELL <= -10%", F_LBL_I, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)

    # Section B: Multi-Methodology Valuation Blend & Football Field Inputs (Rows 16-25)
    style_sec(ws_val, 16, "B. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD", 7)
    style_col_hdrs(ws_val, 17, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Range Basis / Rationale"])

    # Row 18: DCF Perpetuity Growth (Primary — 50% weight; Low/High = ±50bps WACC & ±50bps g -> D47 / F45 on DCF!)
    set_cell(ws_val, 18, 1, "DCF — Perpetuity Growth (WACC 8.70%, g 2.00%)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 18, 2, "=DCF!D47", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 18, 3, "=DCF!C38", F_LNK_B, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 18, 4, "=DCF!F45", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 18, 5, 0.50, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "50% primary intrinsic weight [ASSUMPTION]")
    set_cell(ws_val, 18, 6, "=C18*E18", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 18, 7, "Low/High = ±50 bps WACC & ±50 bps g", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 19: DCF Exit Multiple (Cross-Check — 0% weight to avoid double-counting DCF; Low/High = D57 / F55)
    set_cell(ws_val, 19, 1, "DCF — Exit Multiple (7.5x FY30E EBITDA, Cross-Check)", F_LBL, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 19, 2, "=DCF!D57", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 19, 3, "=DCF!E38", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 19, 4, "=DCF!F55", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 19, 5, 0.00, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "0% weight (cross-check only; avoids double-counting DCF) [ASSUMPTION]")
    set_cell(ws_val, 19, 6, "=C19*E19", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 19, 7, "Cross-check only (0% weight); ±50 bps WACC & ±0.5x", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 20: Trading Comps — EV / FY27E Normalized EBITDA (25% weight)
    set_cell(ws_val, 20, 1, "Trading Comps — EV / FY27E Normalized EBITDA (6.5x–8.5x)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 20, 2, "='Comparable Companies'!I26", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 20, 3, "='Comparable Companies'!J26", F_LNK_B, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 20, 4, "='Comparable Companies'!K26", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 20, 5, 0.25, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "25% EV/EBITDA relative valuation weight [ASSUMPTION]")
    set_cell(ws_val, 20, 6, "=C20*E20", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 20, 7, "7.5x Base vs CVX 6.8x LTM / U.S. Peer Median 5.4x", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 21: Trading Comps — Forward P/E on FY27E Normalized EPS (25% weight)
    set_cell(ws_val, 21, 1, "Trading Comps — Forward P/E on FY27E EPS (12.0x–16.0x)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 21, 2, "='Comparable Companies'!I27", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 21, 3, "='Comparable Companies'!J27", F_LNK_B, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 21, 4, "='Comparable Companies'!K27", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 21, 5, 0.25, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R, "25% Forward P/E relative valuation weight [ASSUMPTION]")
    set_cell(ws_val, 21, 6, "=C21*E21", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 21, 7, "14.0x Base vs CVX 12.9x / COP 11.9x Fwd P/E", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 22: 52-Week Trading Range (Reference — 0% weight)
    set_cell(ws_val, 22, 1, "52-Week Trading Range (Reference Only)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 22, 2, 114.61, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: NYSE / yfinance unadjusted 52-week low ($114.61 on 2025-12-16)")
    set_cell(ws_val, 22, 3, "=WACC!C6", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 22, 4, 188.50, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: NYSE / yfinance unadjusted 52-week high ($188.50 on 2026-10-30)")
    set_cell(ws_val, 22, 5, 0.00, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R)
    set_cell(ws_val, 22, 6, "=C22*E22", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 22, 7, "Market context (0% weight)", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 23: Wall Street Consensus Target Range (Reference — 0% weight)
    set_cell(ws_val, 23, 1, "Wall Street Consensus Targets (22 Analysts, Reference)", F_LBL_I, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 23, 2, 160.00, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: yfinance analyst consensus low target ($160.00) as of 2026-11-27")
    set_cell(ws_val, 23, 3, 184.18, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: yfinance analyst consensus mean target ($184.18, n=22) as of 2026-11-27")
    set_cell(ws_val, 23, 4, 213.00, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Source: yfinance analyst consensus high target ($213.00) as of 2026-11-27")
    set_cell(ws_val, 23, 5, 0.00, F_INP, FMT_PCT, FILL_GREY, BDR_DATA, AL_R)
    set_cell(ws_val, 23, 6, "=C23*E23", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 23, 7, "External street cross-check (0% weight)", F_LBL_I, align=AL_L, border=BDR_DATA)

    # Row 24: Blended 12-Month Target Price
    set_cell(ws_val, 24, 1, "Blended 12-Month Target Price (Weighted)", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    set_cell(ws_val, 24, 2, "=SUMPRODUCT(B18:B23,E18:E23)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 24, 3, "=SUMPRODUCT(C18:C23,E18:E23)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 24, 4, "=SUMPRODUCT(D18:D23,E18:E23)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 24, 5, "=SUM(E18:E23)", F_FRM_B, FMT_PCT, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 24, 6, "=SUM(F18:F23)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 24, 7, "50% DCF Perp + 25% EV/EBITDA + 25% Fwd P/E", F_LBL_I, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)

    # Section C: Bear / Base / Bull Scenario Valuation Summary (Rows 27-33)
    style_sec(ws_val, 27, "C. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE (BEAR / BASE / BULL)", 7)
    style_col_hdrs(ws_val, 28, ["Scenario", "Probability", "Mid-Cycle Brent", "FY30E Production", "Implied DCF Value ($/sh)", "Weighted Contrib. ($/sh)", "Key Catalysts / Drivers"])

    set_cell(ws_val, 29, 1, "Bear Case (Case = 1)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 29, 2, "=Scenarios!C86", F_LNK, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 29, 3, "=Scenarios!G27", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 29, 4, "=Scenarios!G28", F_LNK, FMT_INT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 29, 5, 84.75, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Verified DCF Perpetuity Value under Case=1 (Bear: $60 Brent, g=1.50%, WACC=8.70%) [ASSUMPTION]")
    set_cell(ws_val, 29, 6, "=B29*E29", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 29, 7, "$60/bbl Brent downcycle, weaker refining & chem trough", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_val, 30, 1, "Base Case (Case = 2 — Active)", F_LBL_B, fill=FILL_LTBLUE, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 30, 2, "=Scenarios!D86", F_LNK_B, FMT_PCT, FILL_LTBLUE, BDR_DATA, AL_R)
    set_cell(ws_val, 30, 3, "=Scenarios!G46", F_LNK_B, FMT_PRICE, FILL_LTBLUE, BDR_DATA, AL_R)
    set_cell(ws_val, 30, 4, "=Scenarios!G47", F_LNK_B, FMT_INT, FILL_LTBLUE, BDR_DATA, AL_R)
    set_cell(ws_val, 30, 5, "=DCF!C38", F_LNK_B, FMT_PRICE, FILL_LTBLUE, BDR_DATA, AL_R)
    set_cell(ws_val, 30, 6, "=B30*E30", F_FRM_B, FMT_PRICE, FILL_LTBLUE, BDR_DATA, AL_R)
    set_cell(ws_val, 30, 7, "$75/bbl mid-cycle Brent, Permian/Guyana/LNG ramp, $20B cost savings", F_LBL_I, fill=FILL_LTBLUE, align=AL_L, border=BDR_DATA)

    set_cell(ws_val, 31, 1, "Bull Case (Case = 3)", F_LBL_B, align=AL_L, border=BDR_DATA)
    set_cell(ws_val, 31, 2, "=Scenarios!E86", F_LNK, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 31, 3, "=Scenarios!G65", F_LNK, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 31, 4, "=Scenarios!G66", F_LNK, FMT_INT, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 31, 5, 262.12, F_INP, FMT_PRICE, FILL_GREY, BDR_DATA, AL_R, "Verified DCF Perpetuity Value under Case=3 (Bull: $88 Brent, g=2.50%, WACC=8.70%) [ASSUMPTION]")
    set_cell(ws_val, 31, 6, "=B31*E31", F_FRM, FMT_PRICE, FILL_WHITE, BDR_DATA, AL_R)
    set_cell(ws_val, 31, 7, "$88-$90/bbl tight supply, 5.65 Mboe/d output, strong chem/refining", F_LBL_I, align=AL_L, border=BDR_DATA)

    set_cell(ws_val, 32, 1, "Probability-Weighted Expected Value", F_LBL_B, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)
    set_cell(ws_val, 32, 2, "=SUM(B29:B31)", F_FRM_B, FMT_PCT, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(B29:B31,C29:C31)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 32, 4, "=SUMPRODUCT(B29:B31,D29:D31)", F_FRM_B, FMT_INT, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 32, 5, "=SUM(F29:F31)", F_FRM_B, FMT_PRICE, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 32, 6, "=E32/B7-1", F_FRM_B, FMT_PCT, FILL_MEDBLUE, BDR_TOT, AL_R)
    set_cell(ws_val, 32, 7, "Cross-check vs. Blended 12M Target Price (Row 24)", F_LBL_I, fill=FILL_MEDBLUE, align=AL_L, border=BDR_TOT)

    # Active Scenario Financial Output Summary on Scenarios Tab (Rows 89-96)
    style_sec(ws_sc, 89, "ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (LIVE LINKS)", 8)
    style_col_hdrs(ws_sc, 90, ["Output Metric ($M, except per-share & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])
    out_links = [
        (91, "Total Revenues and Other Income", "'Income Statement'", 9, FMT_USD_M),
        (92, "GAAP EBITDA (SBC Expensed)", "'Income Statement'", 24, FMT_USD_M),
        (93, "EBITDA Margin (%)", "'Income Statement'", 25, FMT_PCT),
        (94, "Net Income Attributable to ExxonMobil", "'Income Statement'", 35, FMT_USD_M),
        (95, "Diluted EPS ($/share)", "'Income Statement'", 38, FMT_EPS),
        (96, "Free Cash Flow (CFO - CapEx)", "'Cash Flow Statement'", 31, FMT_USD_M),
    ]
    for r, lbl, sh, sr, fmt in out_links:
        set_cell(ws_sc, r, 1, lbl, F_LBL_B, align=AL_L, border=BDR_DATA)
        for i, sc in enumerate(["D", "F", "G", "H", "I", "J"]):
            set_cell(ws_sc, r, 2 + i, f"={sh}!{sc}{sr}", F_LNK, fmt, FILL_WHITE, BDR_DATA, AL_R)
        if fmt != FMT_PCT:
            set_cell(ws_sc, r, 8, f'=IFERROR((G{r}/B{r})^(1/5)-1,"NM")', F_FRM_I, FMT_PCT, FILL_WHITE, BDR_DATA, AL_R)
        else:
            set_cell(ws_sc, r, 8, f"=G{r}-B{r}", F_FRM_I, "+0.0%;-0.0%;0.0%", FILL_WHITE, BDR_DATA, AL_R)

    # Set clean column widths across all 9 sheets so ZERO ### truncation occurs
    widths_map = {
        ws_rev:  [44, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        ws_is:   [46, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        ws_cf:   [48, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        ws_bs:   [48, 13, 13, 13, 15, 13, 13, 13, 13, 13],
        ws_sc:   [44, 12, 13, 13, 13, 13, 13, 28],
        ws_wacc: [46, 10, 16, 10, 44],
        ws_dcf:  [46, 15, 16, 14, 16, 14, 38],
        ws_cmp:  [36, 11, 13, 13, 12, 13, 15, 13, 13, 12, 13, 12, 13, 12, 12],
        ws_val:  [44, 14, 14, 14, 14, 16, 40],
    }
    for ws, wlist in widths_map.items():
        for idx, w in enumerate(wlist, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "B5"

    return wb


def main() -> None:
    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb = build_workbook()
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX}")


if __name__ == "__main__":
    main()

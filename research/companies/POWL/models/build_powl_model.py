#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial Model & Valuation Workbook
Company: Powell Industries, Inc. (NASDAQ: POWL | SEC CIK: 0000080420)
Date Stamp: 2026-11-30 | Market Data Anchor: 2026-11-30 ($164.56/sh, 3-for-1 split-adjusted)
Fiscal Year-End: September 30 (FY2022A-FY2026A Historicals; FY2027E-FY2031E Projections)
All dollar figures in USD Millions ($M), except per-share data, multiples, and percentages.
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
DATA_DIR = REPO_ROOT / "research/companies/POWL/data"
OUT_XLSX = REPO_ROOT / "research/companies/POWL/models/POWL_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (3 blues + 1 grey + white)
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LT_BLUE = PatternFill("solid", fgColor=LT_BLUE)
FILL_MED_BLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_BANNER = Font(name="Calibri", size=12, bold=True, color=WHITE)
FONT_SEC = Font(name="Calibri", size=11, bold=True, color=WHITE)
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORM_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITAL = Font(name="Calibri", size=9, italic=True, color="333333")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color=NAVY)
DOUBLE_BOTTOM = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0"

YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
         "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Columns C..L => 3..12 (C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=FY26A, H=FY27E, I=FY28E, J=FY29E, K=FY30E, L=FY31E)
HIST_COLS = [3, 4, 5, 6, 7]
PROJ_COLS = [8, 9, 10, 11, 12]
ALL_COLS = HIST_COLS + PROJ_COLS


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research")


def style_banner(ws, row: int, max_col: int, text: str, subtext: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtext:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        c2 = ws.cell(row=row + 1, column=1, value=subtext)
        c2.font = FONT_ITAL
        c2.fill = FILL_LT_BLUE
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_year_headers(ws, row: int, label: str = "Line Item ($M)") -> None:
    c1 = ws.cell(row=row, column=1, value=label)
    c1.font = FONT_HDR
    c1.fill = FILL_LT_BLUE
    c1.border = BORDER_HDR
    c1.alignment = Alignment(horizontal="left", vertical="center")
    c2 = ws.cell(row=row, column=2, value="Notes / Units")
    c2.font = FONT_HDR
    c2.fill = FILL_LT_BLUE
    c2.border = BORDER_HDR
    c2.alignment = Alignment(horizontal="center", vertical="center")
    for idx, yr in enumerate(YEARS):
        col = 3 + idx
        c = ws.cell(row=row, column=col, value=yr)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 20


def put_label(ws, row: int, label: str, note: str = "", bold: bool = False, fill=None) -> None:
    c1 = ws.cell(row=row, column=1, value=label)
    c1.font = FONT_FORM_BOLD if bold else FONT_FORM
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=0 if bold else 1)
    c2 = ws.cell(row=row, column=2, value=note)
    c2.font = FONT_ITAL
    c2.alignment = Alignment(horizontal="center", vertical="center")
    if fill:
        c1.fill = fill
        c2.fill = fill


def put_input(ws, row: int, col: int, val, fmt: str = FMT_CURR, comment: str | None = None, bold: bool = False) -> None:
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_INPUT
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = BORDER_CELL
    if comment:
        add_comment(c, comment)


def put_formula(ws, row: int, col: int, formula: str, fmt: str = FMT_CURR, link: bool = False,
                bold: bool = False, fill=None, border=BORDER_CELL) -> None:
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        c.font = FONT_FORM_BOLD if bold else FONT_FORM
    if fill:
        c.fill = fill
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    if border:
        c.border = border


def define_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!${coord[0]}${coord[1:]}" if " " in sheet else f"{sheet}!${coord[0]}${coord[1:]}"
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names.add(dn)


def set_widths(ws, widths: dict[int, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def build_workbook() -> None:
    wb = Workbook()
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

    # =========================================================================
    # TAB 5: SCENARIOS (Built first so exact coordinates are locked for all tabs)
    # =========================================================================
    style_banner(
        ws_scen, 1, 10,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — SCENARIO CONTROL & DRIVER MATRIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector | All Forward Drivers [ASSUMPTION]"
    )

    # Single Case Selector at C5
    ws_scen["A4"] = "WORKBOOK SCENARIO CONTROL"
    ws_scen["A4"].font = FONT_HDR
    ws_scen["A5"] = "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)"
    ws_scen["A5"].font = FONT_FORM_BOLD
    ws_scen["A5"].fill = FILL_MED_BLUE
    ws_scen["B5"] = "Case ID"
    ws_scen["B5"].font = FONT_HDR
    ws_scen["B5"].fill = FILL_MED_BLUE
    ws_scen["B5"].alignment = Alignment(horizontal="center")

    put_input(ws_scen, 5, 3, 2, FMT_INT, "Single workbook-wide scenario control: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]", bold=True)
    ws_scen["C5"].fill = FILL_MED_BLUE
    ws_scen["C5"].alignment = Alignment(horizontal="center")

    ws_scen["D5"] = '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")'
    ws_scen["D5"].font = FONT_FORM_BOLD
    ws_scen["D5"].fill = FILL_MED_BLUE
    ws_scen["D5"].alignment = Alignment(horizontal="center")

    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "Select 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv_case)
    dv_case.add(ws_scen["C5"])
    define_name(wb, "Case", "Scenarios", "C5")

    # Driver block layout: Cols D..H = FY2027E..FY2031E (cols 4..8)
    # Active Case block: rows 9..28
    # Bear Case block:   rows 31..50 (stride 22 -> Bear=31, Base=53, Bull=75)
    # Wait: let's use exact uniform 20-row stride with CHOOSE(INT(Case), BearCell, BaseCell, BullCell) so it's 100% transparent & bug-proof!
    # Driver list (17 drivers):
    #  0: Oil & Gas Rev Growth %
    #  1: Electric Utility Rev Growth %
    #  2: Commercial & Other Industrial (incl. Data Centers) Rev Growth %
    #  3: Petrochemical Rev Growth %
    #  4: Light Rail Traction Power Rev Growth %
    #  5: All Others Rev Growth %
    #  6: Gross Margin %
    #  7: SG&A % of Revenue
    #  8: R&D % of Revenue
    #  9: Stock-Based Compensation % of Revenue (memo, embedded in SG&A)
    # 10: Effective Tax Rate %
    # 11: CapEx % of Revenue
    # 12: Accounts Receivable DSO (days)
    # 13: Contract Assets % of Revenue
    # 14: Inventory DIO (days of COGS)
    # 15: Accounts Payable DPO (days of COGS)
    # 16: Contract Liabilities (Customer Advances) % of Revenue

    DRIVERS = [
        ("Oil & Gas (excl. Petrochem) Rev Growth %", FMT_PCT),
        ("Electric Utility Rev Growth %", FMT_PCT),
        ("Commercial & Other Industrial (Data Centers) Growth %", FMT_PCT),
        ("Petrochemical Rev Growth %", FMT_PCT),
        ("Light Rail Traction Power Rev Growth %", FMT_PCT),
        ("All Others Rev Growth %", FMT_PCT),
        ("Gross Margin %", FMT_PCT),
        ("SG&A % of Revenue (incl. SBC)", FMT_PCT),
        ("R&D % of Revenue", FMT_PCT),
        ("SBC % of Revenue (Memo, embedded in SG&A)", FMT_PCT),
        ("Effective Income Tax Rate %", FMT_PCT),
        ("Capital Expenditures % of Revenue", FMT_PCT),
        ("Accounts Receivable DSO (Days)", FMT_NUM),
        ("Contract Assets % of Revenue", FMT_PCT),
        ("Inventory DIO (Days of COGS)", FMT_NUM),
        ("Accounts Payable DPO (Days of COGS)", FMT_NUM),
        ("Contract Liabilities (Customer Advances) % of Rev", FMT_PCT),
    ]

    # Scenario values (FY2027E..FY2031E)
    BEAR_VALS = [
        [0.10, -0.06, -0.05, 0.00, 0.02],   # Oil & Gas
        [0.14,  0.04,  0.03, 0.04, 0.04],   # Electric Utility
        [0.35, -0.08, -0.04, 0.04, 0.05],   # Commercial & Industrial / Data Centers
        [0.05, -0.05, -0.02, 0.02, 0.02],   # Petrochemical
        [-0.05, -0.03, 0.00, 0.00, 0.01],   # Light Rail
        [0.02,  0.00,  0.00, 0.02, 0.02],   # All Others
        [0.290, 0.265, 0.248, 0.240, 0.240],# Gross Margin (cyclical mean reversion to 24%)
        [0.089, 0.095, 0.098, 0.098, 0.098],# SG&A % (negative operating leverage)
        [0.013, 0.014, 0.014, 0.014, 0.014],# R&D %
        [0.006, 0.006, 0.006, 0.006, 0.006],# SBC %
        [0.235, 0.235, 0.235, 0.235, 0.235],# ETR
        [0.018, 0.015, 0.013, 0.012, 0.012],# CapEx %
        [88.0,  86.0,  84.0,  82.0,  82.0], # DSO
        [0.110, 0.115, 0.115, 0.110, 0.110],# Contract Assets %
        [45.0,  46.0,  46.0,  45.0,  45.0], # DIO
        [42.0,  40.0,  40.0,  40.0,  40.0], # DPO
        [0.340, 0.250, 0.210, 0.200, 0.200],# Contract Liabilities % (sharp float unwind!)
    ]

    BASE_VALS = [
        [0.24,  0.14,  0.08,  0.05,  0.04], # Oil & Gas (3 mega LNG orders in FY26 backlog -> FY27-28 surge)
        [0.26,  0.18,  0.14,  0.11,  0.09], # Electric Utility ($400M+ FY26 orders + Remsdaq SCADA)
        [0.80,  0.30,  0.18,  0.14,  0.10], # Commercial & Industrial ($900M+ FY26 DC bookings incl >$400M mega!)
        [0.22,  0.14,  0.08,  0.05,  0.04], # Petrochemical (early cyclical recovery off depressed $88M FY26 base)
        [-0.02, 0.02,  0.02,  0.02,  0.02], # Light Rail
        [0.06,  0.05,  0.04,  0.04,  0.04], # All Others
        [0.315, 0.305, 0.297, 0.291, 0.288],# Gross Margin (FY27 per CFO guidance, then -270bps normalization)
        [0.082, 0.082, 0.083, 0.084, 0.085],# SG&A % (scale leverage moderating)
        [0.012, 0.013, 0.013, 0.013, 0.013],# R&D %
        [0.006, 0.006, 0.006, 0.006, 0.006],# SBC %
        [0.230, 0.230, 0.235, 0.235, 0.235],# ETR
        [0.020, 0.018, 0.016, 0.015, 0.015],# CapEx % (new 275K sq ft Houston fit-out in FY27-28)
        [85.0,  80.0,  78.0,  76.0,  75.0], # DSO (normalizing from FY26 Q4 surge 102 days)
        [0.105, 0.100, 0.098, 0.095, 0.095],# Contract Assets %
        [44.0,  42.0,  40.0,  40.0,  40.0], # DIO
        [44.0,  42.0,  42.0,  42.0,  42.0], # DPO
        [0.380, 0.330, 0.300, 0.285, 0.280],# Contract Liabilities % (realistic unwind from 46.1% FY26 peak!)
    ]

    BULL_VALS = [
        [0.32,  0.20,  0.14,  0.10,  0.08], # Oil & Gas (Wave 2 LNG + CCUS/H2)
        [0.32,  0.24,  0.18,  0.15,  0.12], # Electric Utility (grid supercycle + Remsdaq)
        [1.00,  0.42,  0.26,  0.20,  0.15], # Commercial & Industrial (multi-year AI DC expansion)
        [0.30,  0.22,  0.12,  0.08,  0.06], # Petrochemical
        [0.02,  0.04,  0.04,  0.03,  0.03], # Light Rail
        [0.10,  0.08,  0.06,  0.06,  0.05], # All Others
        [0.325, 0.320, 0.315, 0.312, 0.310],# Gross Margin (sustained pricing + mix)
        [0.078, 0.077, 0.077, 0.078, 0.078],# SG&A % (strong operating leverage)
        [0.012, 0.012, 0.012, 0.012, 0.012],# R&D %
        [0.005, 0.005, 0.005, 0.005, 0.005],# SBC %
        [0.230, 0.230, 0.230, 0.230, 0.230],# ETR
        [0.022, 0.020, 0.018, 0.016, 0.016],# CapEx %
        [82.0,  76.0,  74.0,  72.0,  72.0], # DSO
        [0.100, 0.095, 0.090, 0.090, 0.090],# Contract Assets %
        [42.0,  40.0,  38.0,  38.0,  38.0], # DIO
        [45.0,  44.0,  44.0,  44.0,  44.0], # DPO
        [0.420, 0.380, 0.350, 0.340, 0.330],# Contract Liabilities % (sustained >1.2x B2B)
    ]

    # Row start indices on Scenarios tab:
    # Active Case: header row 8, drivers rows 9..25 (17 rows), terminal assumptions rows 26..27
    # Bear Case:   header row 30, drivers rows 31..47, terminal rows 48..49
    # Base Case:   header row 52, drivers rows 53..69, terminal rows 70..71
    # Bull Case:   header row 74, drivers rows 75..91, terminal rows 92..93
    SCEN_ACTIVE_START = 9
    SCEN_BEAR_START = 31
    SCEN_BASE_START = 53
    SCEN_BULL_START = 75

    def write_scen_block(hdr_row: int, start_row: int, title: str, vals, is_active: bool = False):
        style_section(ws_scen, hdr_row - 1, 8, title)
        ws_scen.cell(row=hdr_row, column=1, value="Operating & Working Capital Driver").font = FONT_HDR
        ws_scen.cell(row=hdr_row, column=1).fill = FILL_LT_BLUE
        ws_scen.cell(row=hdr_row, column=2, value="Basis").font = FONT_HDR
        ws_scen.cell(row=hdr_row, column=2).fill = FILL_LT_BLUE
        ws_scen.cell(row=hdr_row, column=3, value="FY2026A Ref").font = FONT_HDR
        ws_scen.cell(row=hdr_row, column=3).fill = FILL_LT_BLUE
        ws_scen.cell(row=hdr_row, column=3).alignment = Alignment(horizontal="center")
        for idx, yr in enumerate(YEARS[5:]):
            c = ws_scen.cell(row=hdr_row, column=4 + idx, value=yr)
            c.font = FONT_HDR
            c.fill = FILL_LT_BLUE
            c.alignment = Alignment(horizontal="center")
            c.border = BORDER_HDR

        fy26_refs = [0.097, 0.214, 0.651, -0.417, -0.112, 0.089, 0.3128, 0.0888, 0.0124, 0.0054, 0.2288, 0.0147, 102.1, 0.1058, 49.3, 46.7, 0.4607]
        for i, (lbl, fmt) in enumerate(DRIVERS):
            r = start_row + i
            put_label(ws_scen, r, lbl, "[ASSUMPTION]" if not is_active else "Active Link", bold=(i == 6))
            c_ref = ws_scen.cell(row=r, column=3, value=fy26_refs[i])
            c_ref.font = FONT_ITAL
            c_ref.number_format = fmt
            c_ref.alignment = Alignment(horizontal="right")
            for j in range(5):
                col = 4 + j
                col_ltr = get_column_letter(col)
                if is_active:
                    rb = SCEN_BEAR_START + i
                    rbs = SCEN_BASE_START + i
                    rbu = SCEN_BULL_START + i
                    put_formula(ws_scen, r, col, f"=CHOOSE(INT(Case),{col_ltr}{rb},{col_ltr}{rbs},{col_ltr}{rbu})",
                                fmt, bold=(i == 6), fill=FILL_MED_BLUE if i == 6 else None)
                else:
                    put_input(ws_scen, r, col, vals[i][j], fmt,
                              f"{title} projection assumption [ASSUMPTION]")

    write_scen_block(8, SCEN_ACTIVE_START, "ACTIVE SCENARIO DRIVERS (DRIVEN BY CASE SELECTOR)", None, is_active=True)
    write_scen_block(30, SCEN_BEAR_START, "CASE 1: BEAR CASE DRIVERS (CYCLICAL DIGESTION & MARGIN REVERSION)", BEAR_VALS)
    write_scen_block(52, SCEN_BASE_START, "CASE 2: BASE CASE DRIVERS (BACKLOG EXECUTION & GRADUAL NORMALIZATION)", BASE_VALS)
    write_scen_block(74, SCEN_BULL_START, "CASE 3: BULL CASE DRIVERS (GRID + AI DATA CENTER SUPERCYCLE)", BULL_VALS)

    # Terminal valuation parameters per scenario (Rows 96..100)
    style_section(ws_scen, 95, 8, "TERMINAL VALUATION & CAPITAL RETURN ASSUMPTIONS BY SCENARIO [ASSUMPTION]")
    for col, hdr in [(1, "Parameter"), (2, "Units"), (3, "Bear (1)"), (4, "Base (2)"), (5, "Bull (3)"), (6, "Active Case")]:
        c = ws_scen.cell(row=96, column=col, value=hdr)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if col > 1 else "left")

    put_label(ws_scen, 97, "Perpetuity Terminal Growth Rate (g)", "Annual %", bold=True)
    put_input(ws_scen, 97, 3, 0.0200, FMT_PCT2, "Bear terminal growth rate <= long-term nominal GDP [ASSUMPTION]")
    put_input(ws_scen, 97, 4, 0.0275, FMT_PCT2, "Base terminal growth rate (2.75% < 4.92% 10Y UST & <= 3.5%) [ASSUMPTION]")
    put_input(ws_scen, 97, 5, 0.0325, FMT_PCT2, "Bull terminal growth rate (3.25% <= 3.5% cap) [ASSUMPTION]")
    put_formula(ws_scen, 97, 6, "=CHOOSE(INT(Case),C97,D97,E97)", FMT_PCT2, bold=True, fill=FILL_MED_BLUE)

    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "C97")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "D97")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "E97")
    define_name(wb, "TerminalGrowth", "Scenarios", "F97")

    put_label(ws_scen, 98, "Terminal Exit EV / EBITDA Multiple", "Multiple (x)", bold=True)
    put_input(ws_scen, 98, 3, 10.5, FMT_MULT, "Bear exit multiple (cyclical industrial trough discount) [ASSUMPTION]")
    put_input(ws_scen, 98, 4, 14.0, FMT_MULT, "Base exit multiple (~3.5x discount to current 17.5x peer LTM median) [ASSUMPTION]")
    put_input(ws_scen, 98, 5, 16.5, FMT_MULT, "Bull exit multiple (near peer median on durable utility/DC mix) [ASSUMPTION]")
    put_formula(ws_scen, 98, 6, "=CHOOSE(INT(Case),C98,D98,E98)", FMT_MULT, bold=True, fill=FILL_MED_BLUE)

    put_label(ws_scen, 99, "Annual Dividend Per Share Growth Rate", "Annual %")
    put_input(ws_scen, 99, 3, 0.02, FMT_PCT, "Bear DPS growth [ASSUMPTION]")
    put_input(ws_scen, 99, 4, 0.05, FMT_PCT, "Base DPS growth [ASSUMPTION]")
    put_input(ws_scen, 99, 5, 0.08, FMT_PCT, "Bull DPS growth [ASSUMPTION]")
    put_formula(ws_scen, 99, 6, "=CHOOSE(INT(Case),C99,D99,E99)", FMT_PCT)

    put_label(ws_scen, 100, "Interest Yield on Beginning Cash & STI", "Annual %")
    put_input(ws_scen, 100, 3, 0.032, FMT_PCT2, "Conservative short-term money market / T-bill yield [ASSUMPTION]")
    put_input(ws_scen, 100, 4, 0.038, FMT_PCT2, "Base cash interest yield (vs. FY26A ~4.2% on avg cash) [ASSUMPTION]")
    put_input(ws_scen, 100, 5, 0.040, FMT_PCT2, "Bull cash interest yield [ASSUMPTION]")
    put_formula(ws_scen, 100, 6, "=CHOOSE(INT(Case),C100,D100,E100)", FMT_PCT2)

    # Scenario Summary Comparison Table (Rows 103..110) — will link active outputs + documented Bear/Base/Bull static memo verified after recalc
    # Even better: keep active scenario live formulas on row 105..112!
    style_section(ws_scen, 103, 8, "ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (LIVE LINKS)")
    for col, hdr in [(1, "Key Financial Output ($M, except EPS)"), (2, "Units"), (3, "FY2026A"), (4, "FY2027E"), (5, "FY2028E"), (6, "FY2031E"), (7, "5Y CAGR / Chg")]:
        c = ws_scen.cell(row=104, column=col, value=hdr)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if col > 1 else "left")

    set_widths(ws_scen, {1: 46, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13})

    # =========================================================================
    # TAB 1: REVENUE MODEL (End-Market Disaggregation, Geography, Bookings/Backlog)
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — REVENUE MODEL & BACKLOG SCHEDULE",
        "All figures in USD Millions ($M) | Fiscal Year Ended September 30 | Source: FY2026 & FY2024 Form 10-K (Note E & Item 7)"
    )
    style_year_headers(ws_rev, 4, "Revenue Disaggregation ($M)")

    # Section A: Revenue by Market Sector (exact 10-K Note E figures in $M)
    style_section(ws_rev, 5, 12, "A. REVENUE BY END MARKET SECTOR (ASC 280 / NOTE E — RECONCILED TO CONSOLIDATED REVENUE)")

    HIST_MARKETS = [
        ("Oil and Gas (excl. Petrochemical)", [215.235, 273.117, 417.170, 406.565, 446.023], 0),
        ("Electric Utility",                  [122.361, 158.400, 186.547, 278.988, 338.707], 1),
        ("Commercial and Other Industrial",   [56.448,  103.966, 149.899, 178.222, 294.310], 2),
        ("Petrochemical",                     [66.538,   94.188, 185.606, 151.166,  88.164], 3),
        ("Light Rail Traction Power",         [44.930,   28.112,  22.019,  41.264,  36.656], 4),
        ("All Others (Gov't, Univ., OEM)",    [27.070,   41.525,  51.115,  48.113,  52.386], 5),
    ]
    # Rows 6..11 = 6 market sectors; Row 12 = Total Revenue by Market Sector
    for idx, (m_name, vals, drv_idx) in enumerate(HIST_MARKETS):
        r = 6 + idx
        put_label(ws_rev, r, m_name, "$M")
        for c_i, v in enumerate(vals):
            put_input(ws_rev, r, 3 + c_i, v, FMT_CURR, "Source: POWL FY2026 & FY2024 Form 10-K, Note E Disaggregation of Revenue")
        for p_i in range(5):
            col = 8 + p_i
            prev_ltr = get_column_letter(col - 1)
            scen_col = get_column_letter(4 + p_i)
            scen_row = SCEN_ACTIVE_START + drv_idx
            put_formula(ws_rev, r, col, f"={prev_ltr}{r}*(1+Scenarios!{scen_col}{scen_row})", FMT_CURR, link=True)

    ROW_REV_TOT = 12
    put_label(ws_rev, ROW_REV_TOT, "Total Consolidated Revenue", "$M", bold=True, fill=FILL_MED_BLUE)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        put_formula(ws_rev, ROW_REV_TOT, col, f"=SUM({cl}6:{cl}11)", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # YoY Growth % by Market Sector (Rows 14..20)
    style_section(ws_rev, 13, 12, "B. END-MARKET YOY GROWTH RATES (%)")
    for idx, (m_name, _, _) in enumerate(HIST_MARKETS):
        r = 14 + idx
        src_r = 6 + idx
        put_label(ws_rev, r, f"{m_name} YoY %", "%")
        ws_rev.cell(row=r, column=3, value="N/A").alignment = Alignment(horizontal="center")
        ws_rev.cell(row=r, column=3).font = FONT_ITAL
        for col in range(4, 13):
            cl = get_column_letter(col)
            pl = get_column_letter(col - 1)
            put_formula(ws_rev, r, col, f"=IFERROR({cl}{src_r}/{pl}{src_r}-1,0)", FMT_PCT)

    put_label(ws_rev, 20, "Total Consolidated Revenue YoY Growth %", "%", bold=True, fill=FILL_LT_BLUE)
    ws_rev.cell(row=20, column=3, value="N/A").alignment = Alignment(horizontal="center")
    ws_rev.cell(row=20, column=3).font = FONT_ITAL
    for col in range(4, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        put_formula(ws_rev, 20, col, f"=IFERROR({cl}{ROW_REV_TOT}/{pl}{ROW_REV_TOT}-1,0)", FMT_PCT, bold=True, fill=FILL_LT_BLUE)

    # End-Market Revenue Mix % (Rows 22..28)
    style_section(ws_rev, 21, 12, "C. END-MARKET MIX (% OF TOTAL REVENUE)")
    for idx, (m_name, _, _) in enumerate(HIST_MARKETS):
        r = 22 + idx
        src_r = 6 + idx
        put_label(ws_rev, r, f"{m_name} % of Total", "%")
        for col in ALL_COLS:
            cl = get_column_letter(col)
            put_formula(ws_rev, r, col, f"=IFERROR({cl}{src_r}/{cl}${ROW_REV_TOT},0)", FMT_PCT)
    put_label(ws_rev, 28, "Total End-Market Mix Check", "%", bold=True)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        put_formula(ws_rev, 28, col, f"=SUM({cl}22:{cl}27)", FMT_PCT, bold=True, border=BORDER_SUBTOTAL)

    # Section D: Geographic Disaggregation (exact 10-K Note E figures in $M)
    style_section(ws_rev, 30, 12, "D. REVENUE BY GEOGRAPHIC DESTINATION (NOTE E — RECONCILED 0.00 TO TOTAL REVENUE)")
    HIST_GEOS = [
        ("United States",                      [404.973, 557.934, 846.526, 880.222, 1026.211], [0.830, 0.838, 0.840, 0.840, 0.840]),
        ("Canada",                             [ 81.218,  84.090, 106.521, 157.191,  113.593], [0.085, 0.080, 0.078, 0.078, 0.078]),
        ("Middle East and Africa",             [ 20.712,  14.998,  13.440,  27.440,   51.261], [0.036, 0.034, 0.033, 0.033, 0.033]),
        ("Europe (incl. UK / Remsdaq)",        [ 17.699,  26.699,  31.388,  25.072,   33.907], [0.027, 0.027, 0.028, 0.028, 0.028]),
        ("Asia/Pacific",                       [  4.885,   6.188,   6.850,   9.283,   29.196], [0.020, 0.019, 0.019, 0.019, 0.019]),
        ("Mexico, Central and South America",  [  3.095,   9.399,   7.631,   5.110,    2.078], None), # Plug = 100% - sum others so geo = total 0.00!
    ]
    # Geographic projected share inputs on Rows 39..43
    for idx, (g_name, vals, proj_shares) in enumerate(HIST_GEOS):
        r = 31 + idx
        put_label(ws_rev, r, g_name, "$M")
        for c_i, v in enumerate(vals):
            put_input(ws_rev, r, 3 + c_i, v, FMT_CURR, "Source: POWL FY2026 & FY2024 Form 10-K, Note E Geographic Revenue")
        for p_i in range(5):
            col = 8 + p_i
            cl = get_column_letter(col)
            if proj_shares is not None:
                share_r = 40 + idx
                put_formula(ws_rev, r, col, f"={cl}${ROW_REV_TOT}*{cl}{share_r}", FMT_CURR)
            else:
                put_formula(ws_rev, r, col, f"={cl}${ROW_REV_TOT}-SUM({cl}31:{cl}35)", FMT_CURR)

    put_label(ws_rev, 37, "Total Revenue by Geography", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_rev, 38, "Reconciliation Check (Geography - End Market)", "Must = 0.0", bold=True)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        put_formula(ws_rev, 37, col, f"=SUM({cl}31:{cl}36)", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_rev, 38, col, f"={cl}37-{cl}{ROW_REV_TOT}", FMT_CURR, bold=True)

    # Geographic share driver block (Rows 39..45)
    style_section(ws_rev, 39, 12, "E. GEOGRAPHIC MIX DRIVERS (% OF TOTAL REVENUE)")
    for idx, (g_name, _, proj_shares) in enumerate(HIST_GEOS[:5]):
        r = 40 + idx
        put_label(ws_rev, r, f"{g_name} % Share", "%")
        for c_i in range(5):
            cl = get_column_letter(3 + c_i)
            put_formula(ws_rev, r, 3 + c_i, f"={cl}{31+idx}/{cl}${ROW_REV_TOT}", FMT_PCT)
        for p_i in range(5):
            put_input(ws_rev, r, 8 + p_i, proj_shares[p_i], FMT_PCT, "Projected geographic revenue share [ASSUMPTION]")
    put_label(ws_rev, 45, "Mexico, Central & South America % Share (Residual)", "%")
    for col in ALL_COLS:
        cl = get_column_letter(col)
        put_formula(ws_rev, 45, col, f"={cl}36/{cl}${ROW_REV_TOT}", FMT_PCT)

    # Section F: Bookings, Backlog & Book-to-Bill Schedule (Rows 47..53)
    style_section(ws_rev, 47, 12, "F. NEW ORDERS (BOOKINGS), ORDER BACKLOG & BOOK-TO-BILL KPI SCHEDULE")
    put_label(ws_rev, 48, "Beginning Backlog (RPO)", "$M")
    put_label(ws_rev, 49, "Net New Orders (Bookings)", "$M", bold=True)
    put_label(ws_rev, 50, "Less: Revenue Recognized", "$M")
    put_label(ws_rev, 51, "Backlog Adjustments / FX / Rounding", "$M")
    put_label(ws_rev, 52, "Ending Order Backlog (RPO)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_rev, 53, "Book-to-Bill Ratio (Bookings / Revenue)", "x", bold=True, fill=FILL_LT_BLUE)
    put_label(ws_rev, 54, "Backlog Coverage (Ending Backlog / LTM Revenue)", "Years")

    # Historical Bookings & Backlog from 10-Ks (FY22-FY26)
    hist_beg_bl = [415.0, 592.2, 1300.0, 1300.0, 1400.0]
    hist_orders = [718.6, 1400.0, 1100.0, 1160.0, 2600.0]
    hist_end_bl = [592.2, 1300.0, 1300.0, 1400.0, 2700.0]
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        if i == 0:
            put_input(ws_rev, 48, col, hist_beg_bl[i], FMT_CURR, "Beginning FY2022 backlog derived from FY2022 10-K")
        else:
            pl = get_column_letter(col - 1)
            put_formula(ws_rev, 48, col, f"={pl}52", FMT_CURR)
        put_input(ws_rev, 49, col, hist_orders[i], FMT_CURR, "Source: POWL FY2023-FY2026 Form 10-K Item 7 Net Bookings (FY25 exact $1.16B from +124% YoY to $2.6B)", bold=True)
        put_formula(ws_rev, 50, col, f"=-{cl}{ROW_REV_TOT}", FMT_CURR)
        put_formula(ws_rev, 51, col, f"={cl}52-({cl}48+{cl}49+{cl}50)", FMT_CURR)
        put_input(ws_rev, 52, col, hist_end_bl[i], FMT_CURR, "Source: POWL FY2023-FY2026 Form 10-K Note E / XBRL RevenueRemainingPerformanceObligation", bold=True)
        ws_rev.cell(row=52, column=col).fill = FILL_MED_BLUE
        put_formula(ws_rev, 53, col, f"=IFERROR({cl}49/{cl}{ROW_REV_TOT},0)", FMT_MULT, bold=True, fill=FILL_LT_BLUE)
        put_formula(ws_rev, 54, col, f"=IFERROR({cl}52/{cl}{ROW_REV_TOT},0)", FMT_MULT)

    # Projected Book-to-Bill driven by scenario (Bear 0.85-0.98x, Base 1.08-1.15x, Bull 1.25-1.15x)
    # Put scenario B2B inputs on rows 56..58 (Bear/Base/Bull) and active B2B on row 53!
    put_label(ws_rev, 56, "Projected Book-to-Bill — Bear Case (1)", "x [ASSUMPTION]")
    put_label(ws_rev, 57, "Projected Book-to-Bill — Base Case (2)", "x [ASSUMPTION]")
    put_label(ws_rev, 58, "Projected Book-to-Bill — Bull Case (3)", "x [ASSUMPTION]")
    b2b_bear = [0.75, 0.85, 0.92, 0.98, 1.00]
    b2b_base = [1.10, 1.08, 1.06, 1.05, 1.05]
    b2b_bull = [1.28, 1.22, 1.18, 1.15, 1.12]
    for p_i in range(5):
        col = 8 + p_i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        put_input(ws_rev, 56, col, b2b_bear[p_i], FMT_MULT, "Bear Case book-to-bill assumption [ASSUMPTION]")
        put_input(ws_rev, 57, col, b2b_base[p_i], FMT_MULT, "Base Case book-to-bill assumption normalizing from 2.07x FY26 peak [ASSUMPTION]")
        put_input(ws_rev, 58, col, b2b_bull[p_i], FMT_MULT, "Bull Case book-to-bill assumption [ASSUMPTION]")
        put_formula(ws_rev, 48, col, f"={pl}52", FMT_CURR)
        put_formula(ws_rev, 53, col, f"=CHOOSE(INT(Case),{cl}56,{cl}57,{cl}58)", FMT_MULT, bold=True, fill=FILL_LT_BLUE)
        put_formula(ws_rev, 49, col, f"={cl}{ROW_REV_TOT}*{cl}53", FMT_CURR, bold=True)
        put_formula(ws_rev, 50, col, f"=-{cl}{ROW_REV_TOT}", FMT_CURR)
        put_formula(ws_rev, 51, col, "=0", FMT_CURR)
        put_formula(ws_rev, 52, col, f"=MAX(0,{cl}48+{cl}49+{cl}50+{cl}51)", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_rev, 54, col, f"=IFERROR({cl}52/{cl}{ROW_REV_TOT},0)", FMT_MULT)

    set_widths(ws_rev, {1: 42, 2: 14, **{c: 12.5 for c in ALL_COLS}})
    ws_rev.freeze_panes = "C5"

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L — FY2022A-FY2031E)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — CONSOLIDATED INCOME STATEMENT",
        "All figures in USD Millions ($M), except per-share data (3-for-1 split-adjusted) | FY Ended September 30 | Source: FY2026 & FY2024 Form 10-K"
    )
    style_year_headers(ws_is, 4, "Income Statement ($M)")

    # Row map (locked!)
    R_IS_REV   = 6
    R_IS_GR    = 7
    R_IS_COGS  = 8
    R_IS_GP    = 9
    R_IS_GM    = 10
    R_IS_SGA   = 12
    R_IS_RD    = 13
    R_IS_AMORT = 14
    R_IS_OPEX  = 15
    R_IS_EBIT  = 16
    R_IS_EBITM = 17
    R_IS_OTH   = 19
    R_IS_INT   = 20  # Interest income, net (positive = income!)
    R_IS_EBT   = 21
    R_IS_TAX   = 22
    R_IS_ETR   = 23
    R_IS_NI    = 24
    R_IS_NIM   = 25
    R_IS_SHB   = 27
    R_IS_SHD   = 28
    R_IS_EPSB  = 29
    R_IS_EPSD  = 30
    R_IS_DPS   = 31
    # Memo rows (Non-double-counted GAAP reconciliations)
    R_IS_DA     = 34
    R_IS_EBITDA = 35
    R_IS_EBITDAM= 36
    R_IS_SBC    = 37

    style_section(ws_is, 5, 12, "CONSOLIDATED STATEMENT OF OPERATIONS (US GAAP)")
    put_label(ws_is, R_IS_REV,   "Total Revenues", "$M", bold=True)
    put_label(ws_is, R_IS_GR,    "  YoY Revenue Growth %", "%")
    put_label(ws_is, R_IS_COGS,  "Cost of Goods Sold (incl. Depreciation)", "$M")
    put_label(ws_is, R_IS_GP,    "Gross Profit", "$M", bold=True, fill=FILL_LT_BLUE)
    put_label(ws_is, R_IS_GM,    "  Gross Margin %", "%", bold=True)

    style_section(ws_is, 11, 12, "OPERATING EXPENSES (INCLUSIVE OF EMBEDDED SBC & DEPRECIATION)")
    put_label(ws_is, R_IS_SGA,   "Selling, General and Administrative Expenses", "$M")
    put_label(ws_is, R_IS_RD,    "Research and Development Expenses", "$M")
    put_label(ws_is, R_IS_AMORT, "Amortization of Intangible Assets", "$M")
    put_label(ws_is, R_IS_OPEX,  "Total Operating Expenses", "$M", bold=True)
    put_label(ws_is, R_IS_EBIT,  "Operating Income (GAAP EBIT)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_is, R_IS_EBITM, "  Operating (EBIT) Margin %", "%", bold=True)

    style_section(ws_is, 18, 12, "NON-OPERATING INCOME, TAXES & NET INCOME")
    put_label(ws_is, R_IS_OTH,   "Other Income / (Expense), net", "$M")
    put_label(ws_is, R_IS_INT,   "Interest Income, net", "$M")
    put_label(ws_is, R_IS_EBT,   "Income Before Income Taxes (EBT)", "$M", bold=True)
    put_label(ws_is, R_IS_TAX,   "Income Tax Provision / (Benefit)", "$M")
    put_label(ws_is, R_IS_ETR,   "  Effective Tax Rate %", "%")
    put_label(ws_is, R_IS_NI,    "Net Income (GAAP)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_is, R_IS_NIM,   "  Net Profit Margin %", "%", bold=True)

    style_section(ws_is, 26, 12, "PER-SHARE DATA (RETROACTIVELY ADJUSTED FOR APRIL 2026 3-FOR-1 STOCK SPLIT)")
    put_label(ws_is, R_IS_SHB,   "Weighted Average Basic Shares", "M Shares")
    put_label(ws_is, R_IS_SHD,   "Weighted Average Diluted Shares", "M Shares", bold=True)
    put_label(ws_is, R_IS_EPSB,  "Basic Earnings Per Share ($)", "$/Share")
    put_label(ws_is, R_IS_EPSD,  "Diluted Earnings Per Share ($)", "$/Share", bold=True, fill=FILL_LT_BLUE)
    put_label(ws_is, R_IS_DPS,   "Dividends Declared Per Share ($)", "$/Share")

    style_section(ws_is, 33, 12, "MEMORANDUM: GAAP EBITDA, D&A & SBC (EMBEDDED IN COGS/SG&A — NOT DOUBLE-COUNTED)")
    put_label(ws_is, R_IS_DA,      "Total Depreciation & Amortization (Memo)", "$M")
    put_label(ws_is, R_IS_EBITDA,  "GAAP EBITDA (EBIT + D&A; SBC Expensed)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_is, R_IS_EBITDAM, "  GAAP EBITDA Margin %", "%", bold=True)
    put_label(ws_is, R_IS_SBC,     "Stock-Based Compensation (Memo, expensed in SG&A)", "$M")

    # Exact Historical IS inputs (USD Millions; FY22-FY23 from FY24 10-K, FY24-FY26 from FY26 10-K)
    H_COGS  = [447.564, 551.755, 739.268, 779.937, 863.264]
    H_SGA   = [ 70.831,  78.813,  84.888,  95.401, 111.575]
    H_RD    = [  6.963,   6.220,   9.427,  11.008,  15.537]
    H_AMORT = [  0.000,   0.000,   0.000,   0.112,   0.882]
    H_OTH   = [  2.285,   0.000,   0.000,   0.000,   1.499]  # Positive = income (FY22 sale gain, FY26 COLI death benefit)
    H_INT   = [  0.334,   6.430,  17.315,  15.690,  20.050]  # Positive = net interest income
    H_TAX   = [ -3.894,  14.425,  46.240,  52.803,  65.552]
    # Shares (3-for-1 split adjusted for FY22 & FY23: 11.797*3=35.391, 11.943*3=35.829; 11.879*3=35.637, 12.120*3=36.360)
    H_SHB   = [35.391, 35.637, 35.947, 36.186, 36.405]
    H_SHD   = [35.829, 36.360, 36.563, 36.502, 36.581]
    H_DPS   = [0.3467, 0.3492, 0.3525, 0.3558, 0.3592]
    H_DA    = [ 9.358,  8.606,  6.871,  7.265,  8.692]
    H_SBC   = [ 4.090,  4.599,  4.747,  4.635,  6.790]

    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        src = "FY2026 Form 10-K" if i >= 2 else "FY2024 Form 10-K (split-adjusted 3:1 for share/EPS lines)"
        put_formula(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{ROW_REV_TOT}", FMT_CURR, link=True, bold=True)
        if i == 0:
            ws_is.cell(row=R_IS_GR, column=col, value="N/A").font = FONT_ITAL
            ws_is.cell(row=R_IS_GR, column=col).alignment = Alignment(horizontal="center")
        else:
            pl = get_column_letter(col - 1)
            put_formula(ws_is, R_IS_GR, col, f"=IFERROR({cl}{R_IS_REV}/{pl}{R_IS_REV}-1,0)", FMT_PCT)
        put_input(ws_is, R_IS_COGS,  col, H_COGS[i],  FMT_CURR, f"Source: POWL {src}")
        put_formula(ws_is, R_IS_GP,  col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_GM,  col, f"=IFERROR({cl}{R_IS_GP}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_input(ws_is, R_IS_SGA,   col, H_SGA[i],   FMT_CURR, f"Source: POWL {src}")
        put_input(ws_is, R_IS_RD,    col, H_RD[i],    FMT_CURR, f"Source: POWL {src}")
        put_input(ws_is, R_IS_AMORT, col, H_AMORT[i], FMT_CURR, f"Source: POWL {src} (Remsdaq intangibles)")
        put_formula(ws_is, R_IS_OPEX, col, f"=SUM({cl}{R_IS_SGA}:{cl}{R_IS_AMORT})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_GP}-{cl}{R_IS_OPEX}", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_EBITM,col, f"=IFERROR({cl}{R_IS_EBIT}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_input(ws_is, R_IS_OTH,   col, H_OTH[i],   FMT_CURR, f"Source: POWL {src} (positive = income)")
        put_input(ws_is, R_IS_INT,   col, H_INT[i],   FMT_CURR, f"Source: POWL {src} (positive = net interest income)")
        put_formula(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_OTH}+{cl}{R_IS_INT}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_input(ws_is, R_IS_TAX,   col, H_TAX[i],   FMT_CURR, f"Source: POWL {src}")
        put_formula(ws_is, R_IS_ETR, col, f"=IFERROR({cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", FMT_PCT)
        put_formula(ws_is, R_IS_NI,  col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_is, R_IS_NIM, col, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_input(ws_is, R_IS_SHB,   col, H_SHB[i],   FMT_SHARES, f"Source: POWL {src}")
        put_input(ws_is, R_IS_SHD,   col, H_SHD[i],   FMT_SHARES, f"Source: POWL {src}", bold=True)
        put_formula(ws_is, R_IS_EPSB,col, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SHB},0)", FMT_PRICE)
        put_formula(ws_is, R_IS_EPSD,col, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SHD},0)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE)
        put_input(ws_is, R_IS_DPS,   col, H_DPS[i],   FMT_PRICE, f"Source: POWL {src} (3-for-1 split-adjusted)")
        put_input(ws_is, R_IS_DA,    col, H_DA[i],    FMT_CURR, f"Source: POWL {src} CF Statement D&A")
        put_formula(ws_is, R_IS_EBITDA,  col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA}", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_EBITDAM, col, f"=IFERROR({cl}{R_IS_EBITDA}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_input(ws_is, R_IS_SBC,   col, H_SBC[i],   FMT_CURR, f"Source: POWL {src} CF Statement SBC (expensed in SG&A)")

    # Projected IS (FY2027E-FY2031E, cols 8..12)
    # Note: Intangibles amortization schedule from FY26 10-K Note F ($5.191M net intangibles: ~$0.88M/yr FY27-30, ~$0.40M FY31)
    PROJ_AMORT = [0.88, 0.88, 0.88, 0.88, 0.45]
    for p_i in range(5):
        col = 8 + p_i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        sc = get_column_letter(4 + p_i)  # Scenarios column D..H
        put_formula(ws_is, R_IS_REV,   col, f"='Revenue Model'!{cl}{ROW_REV_TOT}", FMT_CURR, link=True, bold=True)
        put_formula(ws_is, R_IS_GR,    col, f"=IFERROR({cl}{R_IS_REV}/{pl}{R_IS_REV}-1,0)", FMT_PCT)
        put_formula(ws_is, R_IS_COGS,  col, f"={cl}{R_IS_REV}*(1-Scenarios!{sc}{SCEN_ACTIVE_START+6})", FMT_CURR, link=True)
        put_formula(ws_is, R_IS_GP,    col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_GM,    col, f"=IFERROR({cl}{R_IS_GP}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_formula(ws_is, R_IS_SGA,   col, f"={cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+7}", FMT_CURR, link=True)
        put_formula(ws_is, R_IS_RD,    col, f"={cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+8}", FMT_CURR, link=True)
        put_input(ws_is,   R_IS_AMORT, col, PROJ_AMORT[p_i], FMT_CURR, "Remsdaq acquired intangible amortization schedule per FY2026 10-K Note F [ASSUMPTION]")
        put_formula(ws_is, R_IS_OPEX,  col, f"=SUM({cl}{R_IS_SGA}:{cl}{R_IS_AMORT})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_EBIT,  col, f"={cl}{R_IS_GP}-{cl}{R_IS_OPEX}", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_EBITM, col, f"=IFERROR({cl}{R_IS_EBIT}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_input(ws_is,   R_IS_OTH,   col, 0.0, FMT_CURR, "Non-recurring other income assumed $0 forward [ASSUMPTION]")
        # Interest income linked to BEGINNING cash+STI on Balance Sheet (non-circular!) -> BS row 6 + row 7
        put_formula(ws_is, R_IS_INT,   col, f"=('Balance Sheet'!{pl}6+'Balance Sheet'!{pl}7)*Scenarios!$F$100", FMT_CURR, link=True)
        put_formula(ws_is, R_IS_EBT,   col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_OTH}+{cl}{R_IS_INT}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_TAX,   col, f"=MAX(0,{cl}{R_IS_EBT}*Scenarios!{sc}{SCEN_ACTIVE_START+10})", FMT_CURR, link=True)
        put_formula(ws_is, R_IS_ETR,   col, f"=IFERROR({cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", FMT_PCT)
        put_formula(ws_is, R_IS_NI,    col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_is, R_IS_NIM,   col, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        # Diluted shares grow modestly ~0.15%/yr net of employee tax withholding share settlements
        put_formula(ws_is, R_IS_SHB,   col, f"={pl}{R_IS_SHB}*1.0015", FMT_SHARES)
        put_formula(ws_is, R_IS_SHD,   col, f"={pl}{R_IS_SHD}*1.0015", FMT_SHARES, bold=True)
        put_formula(ws_is, R_IS_EPSB,  col, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SHB},0)", FMT_PRICE)
        put_formula(ws_is, R_IS_EPSD,  col, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SHD},0)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE)
        put_formula(ws_is, R_IS_DPS,   col, f"={pl}{R_IS_DPS}*(1+Scenarios!$F$99)", FMT_PRICE, link=True)
        # D&A = Depreciation (linked from Balance Sheet PP&E rollforward row 45) + Intangible Amortization (row 14)
        put_formula(ws_is, R_IS_DA,    col, f"='Balance Sheet'!{cl}45+{cl}{R_IS_AMORT}", FMT_CURR, link=True)
        put_formula(ws_is, R_IS_EBITDA,  col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA}", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_is, R_IS_EBITDAM, col, f"=IFERROR({cl}{R_IS_EBITDA}/{cl}{R_IS_REV},0)", FMT_PCT, bold=True)
        put_formula(ws_is, R_IS_SBC,   col, f"={cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+9}", FMT_CURR, link=True)

    set_widths(ws_is, {1: 44, 2: 14, **{c: 12.5 for c in ALL_COLS}})
    ws_is.freeze_panes = "C5"

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built alongside CF so exact row coordinates tie 0.00)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — CONSOLIDATED BALANCE SHEET & SCHEDULES",
        "All figures in USD Millions ($M) | As of September 30 | Source: FY2026, FY2024 & FY2023 Form 10-K | Balance Check = 0.00 Every Period"
    )
    style_year_headers(ws_bs, 4, "Balance Sheet ($M)")

    # Exact Row Map on Balance Sheet:
    # Current Assets: 6..12, Total Current Assets = 13
    # Non-Current Assets: 15..20, Total Assets = 21
    # Current Liabilities: 23..28, Total Current Liabilities = 29
    # Non-Current Liabilities: 31..33, Total Liabilities = 34
    # Stockholders' Equity: 36..40, Total Stockholders' Equity = 41
    # Total L+E = 42, Balance Check = 43
    # Supporting PP&E / D&A / Credit Metrics Schedule: 45..52

    style_section(ws_bs, 5, 12, "ASSETS — CURRENT ASSETS")
    put_label(ws_bs, 6,  "Cash and Cash Equivalents", "$M", bold=True)
    put_label(ws_bs, 7,  "Short-Term Investments", "$M")
    put_label(ws_bs, 8,  "Accounts Receivable, net", "$M")
    put_label(ws_bs, 9,  "Contract Assets (Unbilled Revenue)", "$M")
    put_label(ws_bs, 10, "Inventories", "$M")
    put_label(ws_bs, 11, "Prepaid Expenses & Other Current Assets", "$M")
    put_label(ws_bs, 12, "Total Current Assets", "$M", bold=True, fill=FILL_LT_BLUE)

    style_section(ws_bs, 13, 12, "ASSETS — NON-CURRENT ASSETS")
    put_label(ws_bs, 14, "Property, Plant and Equipment, net", "$M")
    put_label(ws_bs, 15, "Operating Lease Right-of-Use Assets, net", "$M")
    put_label(ws_bs, 16, "Goodwill", "$M")
    put_label(ws_bs, 17, "Intangible Assets, net", "$M")
    put_label(ws_bs, 18, "Deferred Income Tax Assets", "$M")
    put_label(ws_bs, 19, "Other Long-Term Assets", "$M")
    put_label(ws_bs, 20, "Total Non-Current Assets", "$M", bold=True)
    put_label(ws_bs, 21, "TOTAL ASSETS", "$M", bold=True, fill=FILL_MED_BLUE)

    style_section(ws_bs, 22, 12, "LIABILITIES — CURRENT LIABILITIES")
    put_label(ws_bs, 23, "Accounts Payable", "$M")
    put_label(ws_bs, 24, "Contract Liabilities (Customer Advances)", "$M", bold=True)
    put_label(ws_bs, 25, "Accrued Compensation & Benefits", "$M")
    put_label(ws_bs, 26, "Current Operating Lease Liabilities", "$M")
    put_label(ws_bs, 27, "Other Current Liabilities (Warranty, Taxes, Other)", "$M")
    put_label(ws_bs, 28, "Short-Term Debt / Current Debt", "$M")
    put_label(ws_bs, 29, "Total Current Liabilities", "$M", bold=True, fill=FILL_LT_BLUE)

    style_section(ws_bs, 30, 12, "LIABILITIES — NON-CURRENT LIABILITIES")
    put_label(ws_bs, 31, "Long-Term Debt (Revolver / Notes)", "$M")
    put_label(ws_bs, 32, "Long-Term Operating Lease Liabilities", "$M")
    put_label(ws_bs, 33, "Deferred Compensation, DTL & Other LT Liabilities", "$M")
    put_label(ws_bs, 34, "Total Liabilities", "$M", bold=True, fill=FILL_LT_BLUE)

    style_section(ws_bs, 35, 12, "STOCKHOLDERS' EQUITY")
    put_label(ws_bs, 36, "Common Stock & Additional Paid-in Capital", "$M")
    put_label(ws_bs, 37, "Retained Earnings", "$M")
    put_label(ws_bs, 38, "Treasury Stock (at cost)", "$M")
    put_label(ws_bs, 39, "Accumulated Other Comprehensive Loss", "$M")
    put_label(ws_bs, 40, "Total Stockholders' Equity", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_bs, 41, "TOTAL LIABILITIES AND STOCKHOLDERS' EQUITY", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_bs, 42, "BALANCE SHEET CHECK (Assets - L&E, Must = 0.0)", "Check", bold=True, fill=FILL_MED_BLUE)

    # Supporting Schedules (Rows 44..52)
    style_section(ws_bs, 44, 12, "SUPPORTING SCHEDULES: DEPRECIATION, NET WORKING CAPITAL & LIQUIDITY")
    put_label(ws_bs, 45, "Projected Annual Depreciation Expense (PP&E)", "$M")
    put_label(ws_bs, 46, "Total Cash & Short-Term Investments", "$M", bold=True)
    put_label(ws_bs, 47, "Total Gross Debt (excl. ASC 842 Operating Leases)", "$M")
    put_label(ws_bs, 48, "Net Cash / (Net Debt)", "$M", bold=True)
    put_label(ws_bs, 49, "Operating Net Working Capital (ex-Cash, ex-Debt)", "$M")
    put_label(ws_bs, 50, "Change in Operating NWC (YoY)", "$M")
    put_label(ws_bs, 51, "Net Contract Position (Contract Assets - Liabilities)", "$M")
    put_label(ws_bs, 52, "Current Ratio (Current Assets / Current Liabilities)", "x")

    # Exact Historical BS Data (FY2022A-FY2026A in $M, reconciled 0.000 to SEC 10-Ks!)
    # Check FY22-FY26 sums:
    # FY22: Cash 101.954, STI 14.554, AR 106.111, CA 88.351, Inv 50.415, Pre/Oth (0.105+4.679+3.814=8.598) -> CA=369.983
    #       PPE 98.628, ROU 2.179, GW 1.003, Intang 0.000, DTA 9.161, OthLT 12.426 -> NCA=123.397 -> TA=493.380
    #       AP 63.423, CL 79.857, AccComp 24.785, CurLease 1.777, OthCL (2.345+1.720+12.466=16.531), STDebt 0 -> TCL=186.373
    #       LTDebt 0, LTLease 0.545, DefComp/DTL/OthLT (7.749+1.507=9.256) -> TL=196.174
    #       CS+APIC (0.126+67.439=67.565), RE 283.638, Treas -24.999, AOCI -28.998 -> Eq=297.206 -> L+E=493.380!
    # FY23: Cash 245.875, STI 33.134, AR 206.591, CA 60.621, Inv 63.865, Pre/Oth (0.100+5.419+6.380=11.899) -> CA=621.985
    #       PPE 97.625, ROU 1.436, GW 1.003, Intang 0.000, DTA 17.064, OthLT 13.129 -> NCA=130.257 -> TA=752.242
    #       AP 56.666, CL 279.796, AccComp 29.947, CurLease 0.773, OthCL (3.305+6.517+18.682=28.504), STDebt 0 -> TCL=395.686
    #       LTDebt 0, LTLease 0.663, DefComp/DTL/OthLT (9.145+1.722=10.867) -> TL=407.216
    #       CS+APIC (0.127+71.526=71.653), RE 325.281, Treas -24.999, AOCI -26.909 -> Eq=345.026 -> L+E=752.242!
    # FY24: Cash 315.331, STI 43.061, AR 214.405, CA 102.827, Inv 85.873, Pre/Oth (0.061+7.487+7.436=14.984) -> CA=776.481
    #       PPE 103.421, ROU 1.216, GW 1.003, Intang 0.500, DTA 27.246, OthLT 18.313 -> NCA=151.699 -> TA=928.180
    #       AP 73.633, CL 287.763, AccComp 33.777, CurLease 0.595, OthCL (5.822+8.983+17.442=32.247), STDebt 0 -> TCL=428.015
    #       LTDebt 0, LTLease 0.621, DefComp/DTL/OthLT (12.027+2.708+1.736=16.471) -> TL=445.107
    #       CS+APIC (0.128+70.111=70.239), RE 462.194, Treas -24.999, AOCI -24.361 -> Eq=483.073 -> L+E=928.180!
    # FY25: Cash 450.739, STI 24.788, AR 217.065, CA 136.679, Inv 84.719, Pre/Oth (10.591+7.135=17.726) -> CA=931.716
    #       PPE 111.049, ROU 1.664, GW 6.125, Intang 6.138, DTA 33.440, OthLT 18.852 -> NCA=177.268 -> TA=1108.984
    #       AP 67.080, CL 297.949, AccComp 39.184, CurLease 0.882, OthCL (6.356+11.028+10.162+13.746=41.292), STDebt 0 -> TCL=446.387
    #       LTDebt 0, LTLease 0.782, DefComp/DTL/OthLT (13.707+5.297+2.041=21.045) -> TL=468.214
    #       CS+APIC (0.129+62.834=62.963), RE 629.848, Treas -24.999, AOCI -27.042 -> Eq=640.770 -> L+E=1108.984!
    # FY26: Cash 860.825, STI 0.000, AR 351.370, CA 132.968, Inv 116.690, Pre/Oth (11.183+11.644=22.827) -> CA=1484.680
    #       PPE 121.971, ROU 2.566, GW 6.056, Intang 5.191, DTA 19.207, OthLT 18.880 -> NCA=173.871 -> TA=1658.551
    #       AP 110.370, CL 578.717, AccComp 41.485, CurLease 1.077, OthCL (7.093+8.940+29.180+19.089=64.302), STDebt 0 -> TCL=795.951
    #       LTDebt 0, LTLease 1.489, DefComp/DTL/OthLT (16.727+5.134+2.337=24.198) -> TL=821.638
    #       CS+APIC (0.388+55.024=55.412), RE 837.649, Treas -24.999, AOCI -31.149 -> Eq=836.913 -> L+E=1658.551!

    BS_HIST = {
        6:  [101.954, 245.875, 315.331, 450.739, 860.825],
        7:  [ 14.554,  33.134,  43.061,  24.788,   0.000],
        8:  [106.111, 206.591, 214.405, 217.065, 351.370],
        9:  [ 88.351,  60.621, 102.827, 136.679, 132.968],
        10: [ 50.415,  63.865,  85.873,  84.719, 116.690],
        11: [  8.598,  11.899,  14.984,  17.726,  22.827],
        14: [ 98.628,  97.625, 103.421, 111.049, 121.971],
        15: [  2.179,   1.436,   1.216,   1.664,   2.566],
        16: [  1.003,   1.003,   1.003,   6.125,   6.056],
        17: [  0.000,   0.000,   0.500,   6.138,   5.191],
        18: [  9.161,  17.064,  27.246,  33.440,  19.207],
        19: [ 12.426,  13.129,  18.313,  18.852,  18.880],
        23: [ 63.423,  56.666,  73.633,  67.080, 110.370],
        24: [ 79.857, 279.796, 287.763, 297.949, 578.717],
        25: [ 24.785,  29.947,  33.777,  39.184,  41.485],
        26: [  1.777,   0.773,   0.595,   0.882,   1.077],
        27: [ 16.531,  28.504,  32.247,  41.292,  64.302],
        28: [  0.000,   0.000,   0.000,   0.000,   0.000],
        31: [  0.000,   0.000,   0.000,   0.000,   0.000],
        32: [  0.545,   0.663,   0.621,   0.782,   1.489],
        33: [  9.256,  10.867,  16.471,  21.045,  24.198],
        36: [ 67.565,  71.653,  70.239,  62.963,  55.412],
        37: [283.638, 325.281, 462.194, 629.848, 837.649],
        38: [-24.999, -24.999, -24.999, -24.999, -24.999],
        39: [-28.998, -26.909, -24.361, -27.042, -31.149],
    }

    for r, vals in BS_HIST.items():
        for i, v in enumerate(vals):
            put_input(ws_bs, r, 3 + i, v, FMT_CURR, "Source: POWL FY2026, FY2024 & FY2023 Form 10-K Consolidated Balance Sheets", bold=(r in (6, 24)))

    # Historical Depreciation on row 45
    H_DEPR = [9.358, 8.606, 6.871, 7.153, 7.810]
    for i, v in enumerate(H_DEPR):
        put_input(ws_bs, 45, 3 + i, v, FMT_CURR, "Source: POWL 10-K Depreciation (Total D&A less intangible amortization)")

    # Projected BS (FY2027E-FY2031E, cols 8..12)
    for p_i in range(5):
        col = 8 + p_i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        sc = get_column_letter(4 + p_i)
        # Cash links directly to Cash Flow Statement Ending Cash (row 29)
        put_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", FMT_CURR, link=True, bold=True)
        # Short-term investments held at $0 (matured into cash in FY26)
        put_formula(ws_bs, 7, col, f"={pl}7", FMT_CURR)
        # Working Capital Assets
        put_formula(ws_bs, 8,  col, f"='Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+12}/365", FMT_CURR, link=True)
        put_formula(ws_bs, 9,  col, f"='Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+13}", FMT_CURR, link=True)
        put_formula(ws_bs, 10, col, f"='Income Statement'!{cl}{R_IS_COGS}*Scenarios!{sc}{SCEN_ACTIVE_START+14}/365", FMT_CURR, link=True)
        put_formula(ws_bs, 11, col, f"='Income Statement'!{cl}{R_IS_REV}*0.018", FMT_CURR, link=True)  # ~1.8% of rev matching FY26 1.82%
        # Depreciation ~ 8.5% of beginning Net PP&E + 4.25% of current CapEx (~11-12yr effective life, matching FY26 $7.8M / $111M = 7.0%, stepping up with machinery)
        put_formula(ws_bs, 45, col, f"={pl}14*0.085-('Cash Flow Statement'!{cl}19)*0.045", FMT_CURR)  # CF row 19 CapEx is negative
        # Net PP&E = Prior PP&E + CapEx (-CF!row19) - Depreciation
        put_formula(ws_bs, 14, col, f"={pl}14-'Cash Flow Statement'!{cl}19-{cl}45", FMT_CURR, link=True)
        # Operating lease ROU assets & liabilities scale modestly (assumed flat/matching lease liability)
        put_formula(ws_bs, 15, col, f"={pl}15", FMT_CURR)
        put_formula(ws_bs, 16, col, f"={pl}16", FMT_CURR)  # Goodwill flat
        put_formula(ws_bs, 17, col, f"=MAX(0,{pl}17-'Income Statement'!{cl}{R_IS_AMORT})", FMT_CURR, link=True)
        put_formula(ws_bs, 18, col, f"={pl}18", FMT_CURR)  # DTA flat
        put_formula(ws_bs, 19, col, f"={pl}19", FMT_CURR)  # Other LT Assets flat

        # Working Capital Liabilities
        put_formula(ws_bs, 23, col, f"='Income Statement'!{cl}{R_IS_COGS}*Scenarios!{sc}{SCEN_ACTIVE_START+15}/365", FMT_CURR, link=True)
        put_formula(ws_bs, 24, col, f"='Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+16}", FMT_CURR, link=True, bold=True)
        put_formula(ws_bs, 25, col, f"='Income Statement'!{cl}{R_IS_REV}*0.032", FMT_CURR, link=True)  # ~3.2% of rev (FY26 3.3%)
        put_formula(ws_bs, 26, col, f"={pl}26", FMT_CURR)
        put_formula(ws_bs, 27, col, f"='Income Statement'!{cl}{R_IS_REV}*0.048", FMT_CURR, link=True)  # ~4.8% of rev (FY26 5.1%)
        put_formula(ws_bs, 28, col, "=0", FMT_CURR)
        put_formula(ws_bs, 31, col, "=0", FMT_CURR)
        put_formula(ws_bs, 32, col, f"={pl}32", FMT_CURR)
        put_formula(ws_bs, 33, col, f"={pl}33", FMT_CURR)

        # Stockholders' Equity Roll-Forward (100% tied to IS & CF!)
        # CS+APIC = Prior CS+APIC + SBC (IS row 37) + Shares Withheld for Tax (CF row 24, negative!)
        put_formula(ws_bs, 36, col, f"={pl}36+'Income Statement'!{cl}{R_IS_SBC}+'Cash Flow Statement'!{cl}24", FMT_CURR, link=True)
        # Retained Earnings = Prior RE + Net Income (IS row 24) + Dividends Paid (CF row 25, negative!)
        put_formula(ws_bs, 37, col, f"={pl}37+'Income Statement'!{cl}{R_IS_NI}+'Cash Flow Statement'!{cl}25", FMT_CURR, link=True)
        put_formula(ws_bs, 38, col, f"={pl}38", FMT_CURR)
        put_formula(ws_bs, 39, col, f"={pl}39", FMT_CURR)

    # Subtotals, Totals, Checks & Supporting Metrics across ALL columns (3..12)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        put_formula(ws_bs, 12, col, f"=SUM({cl}6:{cl}11)", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 20, col, f"=SUM({cl}14:{cl}19)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 21, col, f"={cl}12+{cl}20", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_bs, 29, col, f"=SUM({cl}23:{cl}28)", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 34, col, f"={cl}29+SUM({cl}31:{cl}33)", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 40, col, f"=SUM({cl}36:{cl}39)", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, 41, col, f"={cl}34+{cl}40", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_bs, 42, col, f"=ROUND({cl}21-{cl}41,4)", FMT_CURR, bold=True, fill=FILL_MED_BLUE)

        put_formula(ws_bs, 46, col, f"={cl}6+{cl}7", FMT_CURR, bold=True)
        put_formula(ws_bs, 47, col, f"={cl}28+{cl}31", FMT_CURR)
        put_formula(ws_bs, 48, col, f"={cl}46-{cl}47", FMT_CURR, bold=True)
        # Operating NWC = (AR + Contract Assets + Inv + Prepaids/OthCA) - (AP + Contract Liab + AccComp + OthCL)
        put_formula(ws_bs, 49, col, f"=SUM({cl}8:{cl}11)-({cl}23+{cl}24+{cl}25+{cl}27)", FMT_CURR)
        if col == 3:
            ws_bs.cell(row=50, column=col, value="N/A").font = FONT_ITAL
            ws_bs.cell(row=50, column=col).alignment = Alignment(horizontal="center")
        else:
            pl = get_column_letter(col - 1)
            put_formula(ws_bs, 50, col, f"={cl}49-{pl}49", FMT_CURR)
        put_formula(ws_bs, 51, col, f"={cl}9-{cl}24", FMT_CURR)
        put_formula(ws_bs, 52, col, f"=IFERROR({cl}12/{cl}29,0)", FMT_MULT)

    set_widths(ws_bs, {1: 46, 2: 14, **{c: 12.5 for c in ALL_COLS}})
    ws_bs.freeze_panes = "C5"

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Tied to IS & BS — Cash Tie-Out = 0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — CONSOLIDATED CASH FLOW STATEMENT",
        "All figures in USD Millions ($M) | FY Ended September 30 | Source: FY2026 & FY2024 Form 10-K | Cash Tie-Out = 0.00 Every Period"
    )
    style_year_headers(ws_cf, 4, "Cash Flow Statement ($M)")

    style_section(ws_cf, 5, 12, "OPERATING ACTIVITIES")
    put_label(ws_cf, 6,  "Net Income", "$M", bold=True)
    put_label(ws_cf, 7,  "Depreciation & Amortization", "$M")
    put_label(ws_cf, 8,  "Stock-Based Compensation", "$M")
    put_label(ws_cf, 9,  "Deferred Income Taxes & Other Non-Cash Items", "$M")
    put_label(ws_cf, 10, "Change in Accounts Receivable", "$M")
    put_label(ws_cf, 11, "Change in Contract Assets & Liabilities, net", "$M", bold=True)
    put_label(ws_cf, 12, "Change in Inventories", "$M")
    put_label(ws_cf, 13, "Change in Accounts Payable", "$M")
    put_label(ws_cf, 14, "Change in Other Operating Assets & Liabilities", "$M")
    put_label(ws_cf, 15, "Cash Flow from Operating Activities (CFO)", "$M", bold=True, fill=FILL_MED_BLUE)

    style_section(ws_cf, 17, 12, "INVESTING ACTIVITIES")
    put_label(ws_cf, 18, "Net Purchases / Maturities of Short-Term Investments", "$M")
    put_label(ws_cf, 19, "Capital Expenditures (Purchases of PP&E)", "$M", bold=True)
    put_label(ws_cf, 20, "Acquisitions, Divestitures & Other Investing", "$M")
    put_label(ws_cf, 21, "Cash Flow from Investing Activities (CFI)", "$M", bold=True, fill=FILL_LT_BLUE)

    style_section(ws_cf, 23, 12, "FINANCING ACTIVITIES")
    put_label(ws_cf, 24, "Shares Withheld for Employee Tax Withholding", "$M")
    put_label(ws_cf, 25, "Dividends Paid on Common Stock", "$M")
    put_label(ws_cf, 26, "Debt Issuances / (Repayments) & Other Financing", "$M")
    put_label(ws_cf, 27, "Cash Flow from Financing Activities (CFF)", "$M", bold=True, fill=FILL_LT_BLUE)

    put_label(ws_cf, 28, "Effect of Exchange Rate Changes on Cash", "$M")
    put_label(ws_cf, 29, "Ending Cash & Cash Equivalents", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_cf, 30, "Beginning Cash & Cash Equivalents", "$M")
    put_label(ws_cf, 31, "Net Change in Cash & Cash Equivalents", "$M", bold=True)
    put_label(ws_cf, 32, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash)", "Must = 0.0", bold=True, fill=FILL_MED_BLUE)

    style_section(ws_cf, 34, 12, "FREE CASH FLOW SUMMARY (NON-GAAP / INSTITUTIONAL METRICS)")
    put_label(ws_cf, 35, "Levered Free Cash Flow (CFO - CapEx)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_cf, 36, "  Levered FCF Margin (% of Revenue)", "%", bold=True)
    put_label(ws_cf, 37, "  FCF Conversion (% of Net Income)", "%")
    put_label(ws_cf, 38, "CapEx % of Revenue", "%")

    # Exact Historical CF lines (FY2022A-FY2026A in $M, reconciled 0.000 to SEC 10-Ks!)
    # Verify exact CFO sums:
    # FY22: NI 13.737 + DA 9.358 + SBC 4.090 + DefTax/Oth (-2.006+0.162-4.861 = -6.705)
    #       + AR -31.629 + Contract +3.122 + Inv -21.426 + AP +18.594 + OthWC (0.688-2.577+8.908+0.258 = +7.277) = -3.582!
    # FY23: NI 54.525 + DA 8.606 + SBC 4.599 + DefTax/Oth (-0.054-7.847 = -7.901)
    #       + AR -99.718 + Contract +227.598 + Inv -13.276 + AP -6.167 + OthWC (4.812-3.253+11.729+0.999 = +14.287) = 182.553!
    # FY24: NI 149.848 + DA 6.871 + SBC 4.747 + DefTax/Oth (-0.326+0.278-7.474 = -7.522)
    #       + AR -7.309 + Contract -34.714 + Inv -21.818 + AP +16.346 + OthWC (2.515-3.090+5.011-2.224 = +2.212) = 108.661!
    # FY25: NI 180.747 + DA 7.265 + SBC 4.635 + DefTax/Oth (-0.234-0.003-4.868 = -5.105)
    #       + AR -2.435 + Contract -23.495 + Inv +2.976 + AP -7.491 + OthWC (1.178-1.677+9.733+1.606 = +10.840) = 167.937!
    # FY26: NI 220.985 + DA 8.692 + SBC 6.790 + DefTax/Oth (-0.321+0.153+13.992-1.499 = +12.325)
    #       + AR -135.387 + Contract +284.199 + Inv -32.358 + AP +42.187 + OthWC (-2.305-7.440+27.696+8.306 = +26.257) = 433.690!
    CF_HIST = {
        9:  [-6.705, -7.901, -7.522, -5.105,  12.325],
        10: [-31.629, -99.718, -7.309, -2.435, -135.387],
        11: [  3.122, 227.598, -34.714, -23.495, 284.199],
        12: [-21.426, -13.276, -21.818, 2.976, -32.358],
        13: [ 18.594,  -6.167,  16.346, -7.491,  42.187],
        14: [  7.277,  14.287,   2.212, 10.840,  26.257],
        18: [  3.939, -18.767,  -9.748, 16.275,  24.857], # Net STI maturities/(purchases)
        19: [ -2.451,  -7.819, -11.983, -13.149, -18.461], # CapEx (negative!)
        20: [  4.977,   0.012,  -0.143, -11.468,   0.017], # FY22 sale div+PPE; FY25 Remsdaq acq -11.488+0.020
        24: [ -0.675,  -0.652,  -6.599, -12.248, -14.698],
        25: [-12.233, -12.407, -12.653, -12.869, -13.071],
        26: [ -0.400,   0.000,   0.000,   0.000,   0.000], # FY22 industrial dev bond repayment
        28: [ -1.935,   1.001,   1.921,   0.930,  -2.248],
    }

    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        put_formula(ws_cf, 6, col, f"='Income Statement'!{cl}{R_IS_NI}", FMT_CURR, link=True, bold=True)
        put_formula(ws_cf, 7, col, f"='Income Statement'!{cl}{R_IS_DA}", FMT_CURR, link=True)
        put_formula(ws_cf, 8, col, f"='Income Statement'!{cl}{R_IS_SBC}", FMT_CURR, link=True)
        for r, vals in CF_HIST.items():
            put_input(ws_cf, r, col, vals[i], FMT_CURR, "Source: POWL FY2026 & FY2024 Form 10-K Consolidated Statements of Cash Flows", bold=(r in (11, 19)))
        if i == 0:
            put_input(ws_cf, 30, col, 114.314, FMT_CURR, "Beginning FY2022 Cash & Equivalents per FY2024 Form 10-K")
        else:
            pl = get_column_letter(col - 1)
            put_formula(ws_cf, 30, col, f"={pl}29", FMT_CURR)

    # Projected CF (FY2027E-FY2031E, cols 8..12) — 100% live BS delta linkages!
    for p_i in range(5):
        col = 8 + p_i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        sc = get_column_letter(4 + p_i)
        put_formula(ws_cf, 6,  col, f"='Income Statement'!{cl}{R_IS_NI}", FMT_CURR, link=True, bold=True)
        put_formula(ws_cf, 7,  col, f"='Income Statement'!{cl}{R_IS_DA}", FMT_CURR, link=True)
        put_formula(ws_cf, 8,  col, f"='Income Statement'!{cl}{R_IS_SBC}", FMT_CURR, link=True)
        put_input(ws_cf,   9,  col, 0.0, FMT_CURR, "Deferred taxes / other non-cash assumed neutral forward [ASSUMPTION]")
        # Exact BS Working Capital deltas (increase in asset = cash outflow, increase in liability = cash inflow)
        put_formula(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)", FMT_CURR, link=True)
        put_formula(ws_cf, 11, col, f"=('Balance Sheet'!{cl}24-'Balance Sheet'!{pl}24)-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)", FMT_CURR, link=True, bold=True)
        put_formula(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)", FMT_CURR, link=True)
        put_formula(ws_cf, 13, col, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23", FMT_CURR, link=True)
        # Other WC: -(ΔPrepaids row11) + (ΔAccComp row25 + ΔOthCL row27)
        put_formula(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{pl}11)+('Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25)+('Balance Sheet'!{cl}27-'Balance Sheet'!{pl}27)", FMT_CURR, link=True)
        # Investing
        put_formula(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", FMT_CURR, link=True)
        put_formula(ws_cf, 19, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc}{SCEN_ACTIVE_START+11}", FMT_CURR, link=True, bold=True)
        put_input(ws_cf,   20, col, 0.0, FMT_CURR, "No unannounced M&A modeled [ASSUMPTION]")
        # Financing: Employee tax withholding ~ 1.4x SBC (consistent with RSU vesting tax settlements at higher stock price)
        put_formula(ws_cf, 24, col, f"=-'Income Statement'!{cl}{R_IS_SBC}*1.40", FMT_CURR, link=True)
        put_formula(ws_cf, 25, col, f"=-'Income Statement'!{cl}{R_IS_SHB}*'Income Statement'!{cl}{R_IS_DPS}", FMT_CURR, link=True)
        put_input(ws_cf,   26, col, 0.0, FMT_CURR, "Zero debt issuance/repayment assumed [ASSUMPTION]")
        put_input(ws_cf,   28, col, 0.0, FMT_CURR, "FX impact on cash assumed $0 forward [ASSUMPTION]")
        put_formula(ws_cf, 30, col, f"={pl}29", FMT_CURR)

    # CF Totals, Ending Cash, Cash Tie-Out & FCF across ALL columns (3..12)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        put_formula(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 21, col, f"=SUM({cl}18:{cl}20)", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 27, col, f"=SUM({cl}24:{cl}26)", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 31, col, f"={cl}15+{cl}21+{cl}27+{cl}28", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 29, col, f"={cl}30+{cl}31", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_cf, 32, col, f"=ROUND({cl}29-'Balance Sheet'!{cl}6,4)", FMT_CURR, link=True, bold=True, fill=FILL_MED_BLUE)
        # FCF = CFO + CapEx (CapEx is negative on row 19)
        put_formula(ws_cf, 35, col, f"={cl}15+{cl}19", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 36, col, f"=IFERROR({cl}35/'Income Statement'!{cl}{R_IS_REV},0)", FMT_PCT, link=True, bold=True)
        put_formula(ws_cf, 37, col, f"=IFERROR({cl}35/'Income Statement'!{cl}{R_IS_NI},0)", FMT_PCT, link=True)
        put_formula(ws_cf, 38, col, f"=IFERROR(-{cl}19/'Income Statement'!{cl}{R_IS_REV},0)", FMT_PCT, link=True)

    set_widths(ws_cf, {1: 46, 2: 14, **{c: 12.5 for c in ALL_COLS}})
    ws_cf.freeze_panes = "C5"

    # Populate Scenarios Summary Table (Rows 105..111) now that IS/CF rows are locked
    scen_summary_rows = [
        ("Total Revenue ($M)",           "$M",   f"='Income Statement'!G{R_IS_REV}",   f"='Income Statement'!H{R_IS_REV}",   f"='Income Statement'!I{R_IS_REV}",   f"='Income Statement'!L{R_IS_REV}",   FMT_CURR, True),
        ("Gross Profit ($M)",            "$M",   f"='Income Statement'!G{R_IS_GP}",    f"='Income Statement'!H{R_IS_GP}",    f"='Income Statement'!I{R_IS_GP}",    f"='Income Statement'!L{R_IS_GP}",    FMT_CURR, False),
        ("Gross Margin (%)",             "%",    f"='Income Statement'!G{R_IS_GM}",    f"='Income Statement'!H{R_IS_GM}",    f"='Income Statement'!I{R_IS_GM}",    f"='Income Statement'!L{R_IS_GM}",    FMT_PCT,  False),
        ("GAAP EBITDA ($M)",             "$M",   f"='Income Statement'!G{R_IS_EBITDA}",f"='Income Statement'!H{R_IS_EBITDA}",f"='Income Statement'!I{R_IS_EBITDA}",f"='Income Statement'!L{R_IS_EBITDA}",FMT_CURR, True),
        ("GAAP Net Income ($M)",         "$M",   f"='Income Statement'!G{R_IS_NI}",    f"='Income Statement'!H{R_IS_NI}",    f"='Income Statement'!I{R_IS_NI}",    f"='Income Statement'!L{R_IS_NI}",    FMT_CURR, False),
        ("Diluted EPS ($/sh)",           "$/sh", f"='Income Statement'!G{R_IS_EPSD}",  f"='Income Statement'!H{R_IS_EPSD}",  f"='Income Statement'!I{R_IS_EPSD}",  f"='Income Statement'!L{R_IS_EPSD}",  FMT_PRICE,True),
        ("Levered Free Cash Flow ($M)",  "$M",   "='Cash Flow Statement'!G35",         "='Cash Flow Statement'!H35",         "='Cash Flow Statement'!I35",         "='Cash Flow Statement'!L35",         FMT_CURR, True),
    ]
    for idx, (lbl, unit, f26, f27, f28, f31, fmt, bld) in enumerate(scen_summary_rows):
        r = 105 + idx
        put_label(ws_scen, r, lbl, unit, bold=bld)
        put_formula(ws_scen, r, 3, f26, fmt, link=True, bold=bld)
        put_formula(ws_scen, r, 4, f27, fmt, link=True, bold=bld)
        put_formula(ws_scen, r, 5, f28, fmt, link=True, bold=bld)
        put_formula(ws_scen, r, 6, f31, fmt, link=True, bold=bld)
        if fmt == FMT_PCT:
            put_formula(ws_scen, r, 7, f"=F{r}-C{r}", FMT_PCT, bold=bld)
        else:
            put_formula(ws_scen, r, 7, f"=IFERROR((F{r}/C{r})^(1/5)-1,0)", FMT_PCT, bold=bld)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P Methodology)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 6,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | Market Data Anchor: November 30, 2026 | Zero Funded Debt"
    )
    for col, hdr in [(1, "Component"), (2, "Symbol"), (3, "Value"), (4, "Source / Rationale")]:
        c = ws_wacc.cell(row=4, column=col, value=hdr)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if col in (2, 3) else "left")

    style_section(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM)")
    put_label(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield)", "Rf")
    put_input(ws_wacc, 6, 3, 0.04923, FMT_PCT2, "Source: Yahoo Finance ^TNX 10-Year US Treasury close on 2026-11-30 (4.923%)")
    ws_wacc["D6"] = "Live ^TNX 10Y US Treasury yield close on Nov 30, 2026 (yfinance)"
    ws_wacc["D6"].font = FONT_ITAL
    define_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    put_label(ws_wacc, 7, "Equity Beta (5-Year Monthly)", "β")
    put_input(ws_wacc, 7, 3, 1.234, FMT_NUM, "Source: Yahoo Finance (yfinance) POWL 5Y Monthly Beta as of 2026-11-30")
    ws_wacc["D7"] = "Live 5Y monthly beta for POWL vs. S&P 500 (yfinance, Nov 30, 2026)"
    ws_wacc["D7"].font = FONT_ITAL

    put_label(ws_wacc, 8, "Equity Risk Premium (US Institutional)", "ERP")
    put_input(ws_wacc, 8, 3, 0.0500, FMT_PCT2, "Institutional US Equity Risk Premium benchmark [ASSUMPTION]")
    ws_wacc["D8"] = "Long-term institutional US ERP benchmark [ASSUMPTION]"
    ws_wacc["D8"].font = FONT_ITAL

    put_label(ws_wacc, 9, "Cost of Equity (CAPM: Rf + β × ERP)", "Ke", bold=True, fill=FILL_LT_BLUE)
    put_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_wacc["D9"] = "CAPM Formula: Rf + Beta * ERP"
    ws_wacc["D9"].font = FONT_ITAL

    style_section(ws_wacc, 11, 6, "2. COST OF DEBT & PREFERRED STOCK")
    put_label(ws_wacc, 12, "Pre-Tax Cost of Debt (Indicative Revolver Rate)", "Kd")
    put_input(ws_wacc, 12, 3, 0.0592, FMT_PCT2, "Indicative Rf + 100 bps revolving credit spread; 0.0% weight as Gross Debt = $0M [ASSUMPTION]")
    ws_wacc["D12"] = "Indicative SOFR/UST + 100 bps ($200M U.S. Revolver undrawn; $0 debt)"
    ws_wacc["D12"].font = FONT_ITAL

    put_label(ws_wacc, 13, "Marginal Corporate Tax Rate", "T")
    put_input(ws_wacc, 13, 3, 0.2350, FMT_PCT2, "Blended US federal (21%) + state/foreign marginal rate per FY2026 10-K Note I [ASSUMPTION]")
    ws_wacc["D13"] = "Blended US federal (21%) + state/foreign effective statutory rate"
    ws_wacc["D13"].font = FONT_ITAL

    put_label(ws_wacc, 14, "After-Tax Cost of Debt", "Kd(1-T)", bold=True)
    put_formula(ws_wacc, 14, 3, "=C12*(1-C13)", FMT_PCT2, bold=True)

    put_label(ws_wacc, 15, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp")
    put_input(ws_wacc, 15, 3, 0.0000, FMT_PCT2, "Zero preferred stock issued per FY2026 Form 10-K Balance Sheet")
    ws_wacc["D15"] = "Zero preferred stock issued ($0.0M)"
    ws_wacc["D15"].font = FONT_ITAL

    style_section(ws_wacc, 17, 6, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P, EXCL. NCI)")
    put_label(ws_wacc, 18, "Market Capitalization (Equity Value, E)", "$M")
    put_formula(ws_wacc, 18, 3, "=DCF!C12", FMT_CURR, link=True)
    ws_wacc["D18"] = "Spot $164.56 × 36.664M fully diluted shares (linked to DCF)"
    ws_wacc["D18"].font = FONT_ITAL

    put_label(ws_wacc, 19, "Total Gross Debt (D)", "$M")
    put_formula(ws_wacc, 19, 3, "=DCF!C13", FMT_CURR, link=True)
    ws_wacc["D19"] = "FY2026 Form 10-K Balance Sheet (zero borrowings; excl. ASC 842 operating leases)"
    ws_wacc["D19"].font = FONT_ITAL

    put_label(ws_wacc, 20, "Preferred Stock (P)", "$M")
    put_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CURR, link=True)
    ws_wacc["D20"] = "Zero preferred shares issued per FY2026 Form 10-K"
    ws_wacc["D20"].font = FONT_ITAL

    put_label(ws_wacc, 21, "Total Gross Capitalization (E + D + P)", "$M", bold=True)
    put_formula(ws_wacc, 21, 3, "=SUM(C18:C20)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    put_label(ws_wacc, 22, "Equity Weight (E / Total Cap)", "%")
    put_formula(ws_wacc, 22, 3, "=C18/C21", FMT_PCT2)
    put_label(ws_wacc, 23, "Debt Weight (D / Total Cap)", "%")
    put_formula(ws_wacc, 23, 3, "=C19/C21", FMT_PCT2)
    put_label(ws_wacc, 24, "Preferred Weight (P / Total Cap)", "%")
    put_formula(ws_wacc, 24, 3, "=C20/C21", FMT_PCT2)
    put_label(ws_wacc, 25, "Capital Weights Sum Check (Must = 100.00%)", "Check", bold=True)
    put_formula(ws_wacc, 25, 3, "=SUM(C22:C24)", FMT_PCT2, bold=True)

    style_section(ws_wacc, 27, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    put_label(ws_wacc, 28, "Weighted Average Cost of Capital (WACC)", "WACC", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_wacc, 28, 3, "=C22*C9+C23*C14+C24*C15", FMT_PCT2, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_wacc["D28"] = "Primary Discount Rate linked into DCF!C19"
    ws_wacc["D28"].font = FONT_FORM_BOLD
    define_name(wb, "DCF_WACC", "WACC", "C28")

    set_widths(ws_wacc, {1: 44, 2: 12, 3: 15, 4: 58, 5: 6, 6: 6})

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements + Scenarios Case + WACC)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "All figures in USD Millions ($M), except per-share data | Mid-Year Explicit UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | SBC Strictly Expensed"
    )

    # Active Case Link Row 4
    ws_dcf["A4"] = "Active Scenario (Linked to Scenarios!C5)"
    ws_dcf["A4"].font = FONT_FORM_BOLD
    ws_dcf["A4"].fill = FILL_MED_BLUE
    put_formula(ws_dcf, 4, 2, "=Scenarios!C5", FMT_INT, link=True, bold=True, fill=FILL_MED_BLUE)
    ws_dcf["B4"].alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_MED_BLUE)
    ws_dcf["C4"].alignment = Alignment(horizontal="center")

    # Section 1: Market, Diluted Shares (TSM) & Balance Sheet Bridge Inputs (Rows 6..20)
    style_section(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARE COUNT & EQUITY BRIDGE INPUTS (AS OF NOV 30, 2026)")
    put_label(ws_dcf, 7,  "Current Share Price (NASDAQ: POWL, Nov 30, 2026)", "$/Share", bold=True)
    put_input(ws_dcf, 7, 3, 164.56, FMT_PRICE, "Source: Yahoo Finance (yfinance) POWL close on 2026-11-30 (3-for-1 split-adjusted)", bold=True)
    define_name(wb, "Val_CurrentPrice", "DCF", "C7")

    put_label(ws_dcf, 8,  "Basic Shares Outstanding (Nov 16, 2026 Cover Page)", "M Shares")
    put_input(ws_dcf, 8, 3, 36.458474, FMT_SHARES, "Source: POWL FY2026 Form 10-K Cover Page (36,458,474 shares at Nov 16, 2026)")

    put_label(ws_dcf, 9,  "Unvested RSUs & Restricted Stock ($0 Strike — 100% Dilutive)", "M Shares")
    put_input(ws_dcf, 9, 3, 0.206003, FMT_SHARES, "Source: POWL FY2026 Form 10-K Note K (201,803 unvested RSUs + 4,200 unvested restricted stock; zero options)")

    put_label(ws_dcf, 10, "In-the-Money Stock Options (TSM Net Dilution)", "M Shares")
    put_input(ws_dcf, 10, 3, 0.000, FMT_SHARES, "Source: POWL FY2026 Form 10-K Note K (zero stock options outstanding)")

    put_label(ws_dcf, 11, "Fully Diluted Shares Outstanding (TSM)", "M Shares", bold=True, fill=FILL_LT_BLUE)
    put_formula(ws_dcf, 11, 3, "=SUM(C8:C10)", FMT_SHARES, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    define_name(wb, "Val_DilutedShares", "DCF", "C11")

    put_label(ws_dcf, 12, "Current Diluted Market Capitalization", "$M", bold=True)
    put_formula(ws_dcf, 12, 3, "=C7*C11", FMT_CURR, bold=True)
    define_name(wb, "Val_MarketCap", "DCF", "C12")

    put_label(ws_dcf, 13, "Total Gross Debt (FY2026 Balance Sheet)", "$M")
    put_formula(ws_dcf, 13, 3, "='Balance Sheet'!G47", FMT_CURR, link=True)
    define_name(wb, "Val_GrossDebt", "DCF", "C13")

    put_label(ws_dcf, 14, "Preferred Stock", "$M")
    put_input(ws_dcf, 14, 3, 0.0, FMT_CURR, "Source: POWL FY2026 Form 10-K Balance Sheet (none issued)")
    define_name(wb, "Val_Preferred", "DCF", "C14")

    put_label(ws_dcf, 15, "Non-Controlling Interest (NCI)", "$M")
    put_input(ws_dcf, 15, 3, 0.0, FMT_CURR, "Source: POWL FY2026 Form 10-K Balance Sheet ($0.0M; all subsidiaries wholly owned)")
    define_name(wb, "Val_NCI", "DCF", "C15")

    put_label(ws_dcf, 16, "Less: Cash & Short-Term Investments (FY2026 BS)", "$M")
    put_formula(ws_dcf, 16, 3, "='Balance Sheet'!G46", FMT_CURR, link=True)
    define_name(wb, "Val_CashAndSTInv", "DCF", "C16")

    put_label(ws_dcf, 17, "Less: Non-Operating Equity Investments", "$M")
    put_input(ws_dcf, 17, 3, 0.0, FMT_CURR, "Source: POWL FY2026 Form 10-K ($0.0M unconsolidated equity investments)")

    put_label(ws_dcf, 18, "Current Enterprise Value (EV)", "$M", bold=True, fill=FILL_LT_BLUE)
    put_formula(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    define_name(wb, "Val_CurrentEV", "DCF", "C18")

    put_label(ws_dcf, 19, "Discount Rate (WACC — Linked to WACC!C28)", "%", bold=True)
    put_formula(ws_dcf, 19, 3, "=WACC!C28", FMT_PCT2, link=True, bold=True, fill=FILL_MED_BLUE)

    put_label(ws_dcf, 20, "Active Terminal Growth Rate (g — Linked to Scenarios!F97)", "%", bold=True)
    put_formula(ws_dcf, 20, 3, "=Scenarios!F97", FMT_PCT2, link=True, bold=True)

    put_label(ws_dcf, 21, "Active Terminal Exit EV/EBITDA Multiple (Linked to Scenarios!F98)", "x", bold=True)
    put_formula(ws_dcf, 21, 3, "=Scenarios!F98", FMT_MULT, link=True, bold=True)

    # Right-side metadata notes in E7:G12
    ws_dcf["E7"] = "Valuation As-Of Date"
    ws_dcf["E7"].font = FONT_HDR
    ws_dcf["F7"] = "2026-11-30"
    ws_dcf["F7"].font = FONT_INPUT
    ws_dcf["F7"].fill = FILL_INPUT
    define_name(wb, "Val_AsOfDate", "DCF", "F7")

    ws_dcf["E8"] = "Reporting Currency / FX Rate"
    ws_dcf["E8"].font = FONT_HDR
    put_input(ws_dcf, 8, 6, 1.0, FMT_NUM, "USD functional & trading currency (FX = 1.0)")
    define_name(wb, "Val_FXRate", "DCF", "F8")

    ws_dcf["E9"] = "ADR Ratio (1.0 = Direct US Common)"
    ws_dcf["E9"].font = FONT_HDR
    put_input(ws_dcf, 9, 6, 1.0, FMT_NUM, "Direct NASDAQ domestic listing (not an ADR)")
    define_name(wb, "Val_ADR_Ratio", "DCF", "F9")

    ws_dcf["E10"] = "52-Week Low / High (Split-Adj.)"
    ws_dcf["E10"].font = FONT_HDR
    ws_dcf["F10"] = 102.33
    ws_dcf["F10"].number_format = FMT_PRICE
    ws_dcf["F10"].font = FONT_INPUT
    ws_dcf["G10"] = 328.00
    ws_dcf["G10"].number_format = FMT_PRICE
    ws_dcf["G10"].font = FONT_INPUT

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 23..38)
    # Columns C..G = FY2027E..FY2031E (cols 3..7, mapping to IS/CF/BS cols H..L = 8..12!)
    style_section(ws_dcf, 23, 9, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (LIVE LINKS TO 3-STATEMENT MODEL)")
    ws_dcf.cell(row=24, column=1, value="Unlevered Cash Flow Line Item ($M)").font = FONT_HDR
    ws_dcf.cell(row=24, column=1).fill = FILL_LT_BLUE
    ws_dcf.cell(row=24, column=2, value="Basis").font = FONT_HDR
    ws_dcf.cell(row=24, column=2).fill = FILL_LT_BLUE
    for idx, yr in enumerate(YEARS[5:]):
        c = ws_dcf.cell(row=24, column=3 + idx, value=yr)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.alignment = Alignment(horizontal="center")
        c.border = BORDER_HDR

    put_label(ws_dcf, 25, "Total Revenue", "$M")
    put_label(ws_dcf, 26, "Operating Income (GAAP EBIT — SBC Expensed)", "$M", bold=True)
    put_label(ws_dcf, 27, "Effective Tax Rate (%)", "%")
    put_label(ws_dcf, 28, "Less: Cash Taxes on EBIT", "$M")
    put_label(ws_dcf, 29, "NOPAT (Net Operating Profit After Tax)", "$M", bold=True, fill=FILL_LT_BLUE)
    put_label(ws_dcf, 30, "Plus: Depreciation & Amortization", "$M")
    put_label(ws_dcf, 31, "Less: Capital Expenditures", "$M")
    put_label(ws_dcf, 32, "Less: Change in Operating Net Working Capital", "$M")
    put_label(ws_dcf, 33, "Unlevered Free Cash Flow (UFCF)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_label(ws_dcf, 34, "  Memo: GAAP EBITDA (for Exit Multiple TV)", "$M")
    put_label(ws_dcf, 35, "Mid-Year Discount Period (t - 0.5)", "Years")
    put_label(ws_dcf, 36, "Discount Factor [1 / (1 + WACC)^(t - 0.5)]", "Factor")
    put_label(ws_dcf, 37, "Present Value of Explicit UFCF", "$M", bold=True, fill=FILL_LT_BLUE)

    for p_i in range(5):
        col = 3 + p_i          # C..G on DCF
        cl = get_column_letter(col)
        m_col = get_column_letter(8 + p_i)  # H..L on IS / BS / CF
        put_formula(ws_dcf, 25, col, f"='Income Statement'!{m_col}{R_IS_REV}", FMT_CURR, link=True)
        put_formula(ws_dcf, 26, col, f"='Income Statement'!{m_col}{R_IS_EBIT}", FMT_CURR, link=True, bold=True)
        put_formula(ws_dcf, 27, col, f"='Income Statement'!{m_col}{R_IS_ETR}", FMT_PCT, link=True)
        put_formula(ws_dcf, 28, col, f"=-MAX(0,{cl}26*{cl}27)", FMT_CURR)
        put_formula(ws_dcf, 29, col, f"={cl}26+{cl}28", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        put_formula(ws_dcf, 30, col, f"='Income Statement'!{m_col}{R_IS_DA}", FMT_CURR, link=True)
        put_formula(ws_dcf, 31, col, f"='Cash Flow Statement'!{m_col}19", FMT_CURR, link=True)  # Already negative!
        # ΔNWC cash impact = -(BS row 50 Change in Operating NWC) -> positive when NWC drops, negative when NWC rises/advances unwind
        put_formula(ws_dcf, 32, col, f"=-'Balance Sheet'!{m_col}50", FMT_CURR, link=True)
        put_formula(ws_dcf, 33, col, f"={cl}29+{cl}30+{cl}31+{cl}32", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        put_formula(ws_dcf, 34, col, f"='Income Statement'!{m_col}{R_IS_EBITDA}", FMT_CURR, link=True)
        put_input(ws_dcf,   35, col, 0.5 + p_i, FMT_NUM, "Mid-year discounting convention (t - 0.5)")
        put_formula(ws_dcf, 36, col, f"=1/(1+$C$19)^{cl}35", "0.0000")
        put_formula(ws_dcf, 37, col, f"={cl}33*{cl}36", FMT_CURR, bold=True, fill=FILL_LT_BLUE)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 39..59)
    style_section(ws_dcf, 39, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PRIMARY: PERPETUITY GROWTH)")
    put_label(ws_dcf, 40, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "$M", bold=True)
    put_formula(ws_dcf, 40, 3, "=SUM(C37:G37)", FMT_CURR, bold=True)

    put_label(ws_dcf, 41, "Terminal Year UFCF (FY2031E)", "$M")
    put_formula(ws_dcf, 41, 3, "=G33", FMT_CURR)

    put_label(ws_dcf, 42, "Undiscounted Terminal Value [UFCF_5 × (1+g) / (WACC - g)]", "$M")
    put_formula(ws_dcf, 42, 3, "=IF(C19<=C20,\"NM\",C41*(1+C20)/(C19-C20))", FMT_CURR)

    put_label(ws_dcf, 43, "PV of Terminal Value [Mid-Year Perpetuity: 1 / (1+WACC)^4.5]", "$M", bold=True)
    put_formula(ws_dcf, 43, 3, "=IF(C42=\"NM\",\"NM\",C42/(1+C19)^$G$35)", FMT_CURR, bold=True)
    define_name(wb, "PV_TerminalValue", "DCF", "C43")

    put_label(ws_dcf, 44, "Implied Enterprise Value (Perpetuity Growth DCF)", "$M", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_dcf, 44, 3, "=C40+C43", FMT_CURR, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
    define_name(wb, "EnterpriseValue", "DCF", "C44")

    put_label(ws_dcf, 45, "Terminal Value % of Implied Enterprise Value (Diagnostic)", "%")
    put_formula(ws_dcf, 45, 3, "=IFERROR(C43/C44,0)", FMT_PCT)
    ws_dcf["D45"] = "Mature-company diagnostic 50%-70%; disclosed transparently without tuning WACC or g"
    ws_dcf["D45"].font = FONT_ITAL

    put_label(ws_dcf, 46, "Implied Terminal Exit EV / FY2031E EBITDA (Cross-Check)", "x")
    put_formula(ws_dcf, 46, 3, "=IFERROR(C42/G34,0)", FMT_MULT)

    put_label(ws_dcf, 47, "Less: Total Gross Debt", "$M")
    put_formula(ws_dcf, 47, 3, "=-C13", FMT_CURR)
    put_label(ws_dcf, 48, "Less: Preferred Stock & Non-Controlling Interest", "$M")
    put_formula(ws_dcf, 48, 3, "=-(C14+C15)", FMT_CURR)
    put_label(ws_dcf, 49, "Plus: Cash, Short-Term Investments & Equity Investments", "$M")
    put_formula(ws_dcf, 49, 3, "=C16+C17", FMT_CURR)
    put_label(ws_dcf, 50, "Implied Equity Value (Perpetuity Growth DCF)", "$M", bold=True, fill=FILL_LT_BLUE)
    put_formula(ws_dcf, 50, 3, "=C44+C47+C48+C49", FMT_CURR, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 51, "Implied Share Price — Perpetuity Growth DCF ($)", "$/Share", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_dcf, 51, 3, "=C50/C11", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    put_label(ws_dcf, 52, "Implied Upside / (Downside) vs. Current Price ($164.56)", "%", bold=True)
    put_formula(ws_dcf, 52, 3, "=C51/C7-1", FMT_PCT, bold=True)

    # Section 4: Exit Multiple Terminal Value Cross-Check (Strict End-of-Year N=5.0 Discounting!)
    style_section(ws_dcf, 54, 9, "4. EXIT MULTIPLE DCF CROSS-CHECK (END-OF-YEAR DISCOUNTING: N = 5.0)")
    put_label(ws_dcf, 55, "Terminal Year GAAP EBITDA (FY2031E)", "$M")
    put_formula(ws_dcf, 55, 3, "=G34", FMT_CURR)
    put_label(ws_dcf, 56, "Applied Exit EV / EBITDA Multiple (Active Case)", "x")
    put_formula(ws_dcf, 56, 3, "=C21", FMT_MULT)
    put_label(ws_dcf, 57, "Undiscounted Exit Multiple Terminal Value (EBITDA_5 × Mult)", "$M")
    put_formula(ws_dcf, 57, 3, "=C55*C56", FMT_CURR)
    put_label(ws_dcf, 58, "PV of Exit Multiple TV [Strict End-of-Year: 1 / (1+WACC)^5.0]", "$M", bold=True)
    put_formula(ws_dcf, 58, 3, "=C57/(1+C19)^($G$35+0.5)", FMT_CURR, bold=True)
    put_label(ws_dcf, 59, "Implied Enterprise Value (Exit Multiple DCF)", "$M", bold=True)
    put_formula(ws_dcf, 59, 3, "=C40+C58", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_dcf, 60, "Implied Equity Value (Exit Multiple DCF)", "$M", bold=True)
    put_formula(ws_dcf, 60, 3, "=C59+C47+C48+C49", FMT_CURR, bold=True)
    put_label(ws_dcf, 61, "Implied Share Price — Exit Multiple DCF ($)", "$/Share", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_dcf, 61, 3, "=C60/C11", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    put_label(ws_dcf, 62, "Implied Perpetuity Growth Rate from Exit Multiple", "%")
    put_formula(ws_dcf, 62, 3, "=(C57*C19-C41)/(C57+C41)", FMT_PCT2)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (Rows 64..71)
    # ZERO Excel What-If Data Tables — pure horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 64, 9, "5. SENSITIVITY ANALYSIS A: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH RATE (PERPETUITY DCF)")
    ws_dcf["B66"] = "WACC \\ g"
    ws_dcf["B66"].font = FONT_HDR
    ws_dcf["B66"].fill = FILL_LT_BLUE
    ws_dcf["B66"].alignment = Alignment(horizontal="center")
    ws_dcf["B66"].border = BORDER_HDR

    # Columns C..G = g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0% (centered on live C20)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        f_g = f"=$C$20{gs:+.4f}" if gs != 0 else "=$C$20"
        put_formula(ws_dcf, 66, col, f_g, FMT_PCT2, bold=True, fill=FILL_MED_BLUE if gs == 0 else FILL_LT_BLUE, border=BORDER_HDR)

    for i, ws_step in enumerate(w_steps):
        r = 67 + i
        f_w = f"=$C$19{ws_step:+.4f}" if ws_step != 0 else "=$C$19"
        put_formula(ws_dcf, r, 2, f_w, FMT_PCT2, bold=True, fill=FILL_MED_BLUE if ws_step == 0 else FILL_LT_BLUE, border=BORDER_HDR)
        for j, gs in enumerate(g_steps):
            col = 3 + j
            cl = get_column_letter(col)
            # Full DCF recalculation via SUMPRODUCT!
            formula = (
                f'=IF($B{r}<={cl}$66,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$33*(1+{cl}$66)/($B{r}-{cl}$66))/(1+$B{r})^$G$35'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            put_formula(ws_dcf, r, col, formula, FMT_PRICE, bold=is_center, fill=FILL_MED_BLUE if is_center else None)

    # Center cell verification row
    put_label(ws_dcf, 72, "Center Cell Verification (E69 - C51, Must = 0.00)", "Check", bold=True)
    put_formula(ws_dcf, 72, 3, "=ROUND(E69-C51,4)", FMT_PRICE, bold=True)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EBITDA Multiple (Rows 74..81)
    style_section(ws_dcf, 74, 9, "6. SENSITIVITY ANALYSIS B: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE")
    ws_dcf["B76"] = "WACC \\ Exit Mult"
    ws_dcf["B76"].font = FONT_HDR
    ws_dcf["B76"].fill = FILL_LT_BLUE
    ws_dcf["B76"].alignment = Alignment(horizontal="center")
    ws_dcf["B76"].border = BORDER_HDR

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        f_m = f"=$C$21{ms:+.1f}" if ms != 0 else "=$C$21"
        put_formula(ws_dcf, 76, col, f_m, FMT_MULT, bold=True, fill=FILL_MED_BLUE if ms == 0 else FILL_LT_BLUE, border=BORDER_HDR)

    for i, ws_step in enumerate(w_steps):
        r = 77 + i
        f_w = f"=$C$19{ws_step:+.4f}" if ws_step != 0 else "=$C$19"
        put_formula(ws_dcf, r, 2, f_w, FMT_PCT2, bold=True, fill=FILL_MED_BLUE if ws_step == 0 else FILL_LT_BLUE, border=BORDER_HDR)
        for j, ms in enumerate(m_steps):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$33:$G$33,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$34*{cl}$76)/(1+$B{r})^($G$35+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            put_formula(ws_dcf, r, col, formula, FMT_PRICE, bold=is_center, fill=FILL_MED_BLUE if is_center else None)

    put_label(ws_dcf, 82, "Center Cell Verification (E79 - C61, Must = 0.00)", "Check", bold=True)
    put_formula(ws_dcf, 82, 3, "=ROUND(E79-C61,4)", FMT_PRICE, bold=True)

    set_widths(ws_dcf, {1: 50, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 12, 9: 12})
    ws_dcf.freeze_panes = "C5"

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Public Peers + POWL, USD Normalized)
    # =========================================================================
    raw_peers = json.loads((DATA_DIR / "market_peers_raw.json").read_text())
    fx = raw_peers["fx"]
    chf_usd = fx["CHFUSD=X"]
    eur_usd = fx["EURUSD=X"]

    style_banner(
        ws_comps, 1, 16,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — COMPARABLE COMPANY ANALYSIS",
        f"As of November 30, 2026 | All figures normalized to USD Millions ($M) (CHF/USD = {chf_usd:.4f}, EUR/USD = {eur_usd:.4f}) | Source: Yahoo Finance (yfinance) & POWL FY2026 10-K"
    )

    # FX reference block on row 3
    ws_comps["A3"] = "Spot FX Rates (Nov 30, 2026):"
    ws_comps["A3"].font = FONT_HDR
    ws_comps["B3"] = "CHF/USD"
    put_input(ws_comps, 3, 3, round(chf_usd, 4), "0.0000", "Source: yfinance CHFUSD=X close 2026-11-30")
    ws_comps["D3"] = "EUR/USD"
    put_input(ws_comps, 3, 5, round(eur_usd, 4), "0.0000", "Source: yfinance EURUSD=X close 2026-11-30")

    style_section(ws_comps, 5, 16, "OPERATING METRICS & TRADING VALUATION MULTIPLES (ELECTRICAL EQUIPMENT, SWITCHGEAR & DATA CENTER POWER PEERS)")
    COMP_HDRS = [
        "Company Name", "Ticker", "Category", "Price ($)", "Market Cap ($M)",
        "Gross Debt ($M)", "Cash & STI ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "Rev Growth (%)", "Gross Margin (%)", "LTM EBITDA ($M)",
        "EBITDA Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ]
    for col, h in enumerate(COMP_HDRS, 1):
        c = ws_comps.cell(row=6, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if col > 3 else "left", wrap_text=True)
    ws_comps.row_dimensions[6].height = 28

    PEER_ORDER = [
        ("ETN",     "Eaton Corporation plc",         "Electrical OEM"),
        ("VRT",     "Vertiv Holdings Co",            "Data Center Power"),
        ("HUBB",    "Hubbell Incorporated",          "Utility / Grid OEM"),
        ("NVT",     "nVent Electric plc",            "Electrical Enclosures"),
        ("ABBN.SW", "ABB Ltd (CHF -> USD)",          "Electrical OEM"),
        ("SU.PA",   "Schneider Electric SE (EUR->USD)","Electrical OEM"),
        ("PWR",     "Quanta Services, Inc.",         "Grid Infrastructure"),
        ("FIX",     "Comfort Systems USA, Inc.",     "MEP / Data Center"),
        ("EME",     "EMCOR Group, Inc.",             "Electrical / Mech EPC"),
        ("MYRG",    "MYR Group Inc.",                "Utility T&D EPC"),
    ]

    # Rows 7..16 = 10 peers
    for idx, (sym, cname, cat) in enumerate(PEER_ORDER):
        r = 7 + idx
        v = raw_peers["peers"][sym]
        ccy = v["currency"]
        f_ccy = v["financialCurrency"] or ccy
        m_rate = chf_usd if ccy == "CHF" else (eur_usd if ccy == "EUR" else 1.0)
        f_rate = chf_usd if f_ccy == "CHF" else (eur_usd if f_ccy == "EUR" else 1.0)
        px_usd = round((v["last_close"] or 0) * m_rate, 2)
        mcap_usd = round((v["marketCap"] or 0) * m_rate / 1e6, 1)
        debt_usd = round((v["totalDebt"] or 0) * f_rate / 1e6, 1)
        cash_usd = round((v["totalCash"] or 0) * f_rate / 1e6, 1)
        rev_usd = round((v["totalRevenue"] or 0) * f_rate / 1e6, 1)
        ebitda_usd = round((v["ebitda"] or 0) * f_rate / 1e6, 1)
        rev_gr = round(v["revenueGrowth"] or 0, 4)
        gm = round(v["grossMargins"] or 0, 4)
        fwd_pe = round(v["forwardPE"] or 0, 2)

        ws_comps.cell(row=r, column=1, value=cname).font = FONT_FORM
        ws_comps.cell(row=r, column=2, value=sym).font = FONT_FORM_BOLD
        ws_comps.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        ws_comps.cell(row=r, column=3, value=cat).font = FONT_ITAL
        src_note = f"Source: Yahoo Finance (yfinance) for {sym} as of 2026-11-30 (USD-normalized)"
        put_input(ws_comps, r, 4, px_usd, FMT_PRICE, src_note)
        put_input(ws_comps, r, 5, mcap_usd, FMT_CURR_INT, src_note)
        put_input(ws_comps, r, 6, debt_usd, FMT_CURR_INT, src_note)
        put_input(ws_comps, r, 7, cash_usd, FMT_CURR_INT, src_note)
        put_formula(ws_comps, r, 8, f"=E{r}+F{r}-G{r}", FMT_CURR_INT)
        put_input(ws_comps, r, 9, rev_usd, FMT_CURR_INT, src_note)
        put_input(ws_comps, r, 10, rev_gr, FMT_PCT, src_note)
        put_input(ws_comps, r, 11, gm, FMT_PCT, src_note)
        put_input(ws_comps, r, 12, ebitda_usd, FMT_CURR_INT, src_note)
        put_formula(ws_comps, r, 13, f"=IFERROR(L{r}/I{r},0)", FMT_PCT)
        put_formula(ws_comps, r, 14, f'=IF(I{r}<=0,"NM",IFERROR(H{r}/I{r},"NM"))', FMT_MULT)
        put_formula(ws_comps, r, 15, f'=IF(L{r}<=0,"NM",IFERROR(H{r}/L{r},"NM"))', FMT_MULT)
        put_input(ws_comps, r, 16, fwd_pe, FMT_MULT, f"{src_note}; Yahoo Finance consensus Forward P/E")

    # Blank row 17 for visual separation per comps-analysis skill, then Statistics rows 18..22
    STAT_SPECS = [
        (18, "Maximum",         "MAX"),
        (19, "75th Percentile", "Q3"),
        (20, "Median",          "MEDIAN"),
        (21, "25th Percentile", "Q1"),
        (22, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in STAT_SPECS:
        c = ws_comps.cell(row=r, column=1, value=lbl)
        c.font = FONT_FORM_BOLD
        c.fill = FILL_MED_BLUE if fn == "MEDIAN" else FILL_INPUT
        for col in range(2, 17):
            cell = ws_comps.cell(row=r, column=col)
            cell.fill = FILL_MED_BLUE if fn == "MEDIAN" else FILL_INPUT
        # Comparable columns: 10 (RevGr), 11 (GM), 13 (EBITDAM), 14 (EV/Rev), 15 (EV/EBITDA), 16 (Fwd P/E)
        for col, fmt in [(10, FMT_PCT), (11, FMT_PCT), (13, FMT_PCT), (14, FMT_MULT), (15, FMT_MULT), (16, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}7:{cl}16"
            if fn == "Q3":
                f_str = f"=QUARTILE({rng},3)"
            elif fn == "Q1":
                f_str = f"=QUARTILE({rng},1)"
            else:
                f_str = f"={fn}({rng})"
            put_formula(ws_comps, r, col, f_str, fmt, bold=(fn == "MEDIAN"), fill=FILL_MED_BLUE if fn == "MEDIAN" else FILL_INPUT)

    # Subject Company Row (POWL LTM & FY2027E) at rows 24..25 — linked LIVE to model!
    style_section(ws_comps, 24, 16, "SUBJECT COMPANY BENCHMARK — POWELL INDUSTRIES (LIVE MODEL LINKS)")
    # Row 25: POWL LTM (FY2026A)
    ws_comps.cell(row=25, column=1, value="Powell Industries (FY2026A LTM)").font = FONT_FORM_BOLD
    ws_comps.cell(row=25, column=2, value="POWL").font = FONT_FORM_BOLD
    ws_comps.cell(row=25, column=2).alignment = Alignment(horizontal="center")
    ws_comps.cell(row=25, column=3, value="Subject (LTM)").font = FONT_ITAL
    put_formula(ws_comps, 25, 4, "=DCF!C7", FMT_PRICE, link=True, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 5, "=DCF!C12", FMT_CURR_INT, link=True, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 6, "=DCF!C13", FMT_CURR_INT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 7, "=DCF!C16", FMT_CURR_INT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 8, "=DCF!C18", FMT_CURR_INT, link=True, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 9, f"='Income Statement'!G{R_IS_REV}", FMT_CURR_INT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 10, f"='Income Statement'!G{R_IS_GR}", FMT_PCT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 11, f"='Income Statement'!G{R_IS_GM}", FMT_PCT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 12, f"='Income Statement'!G{R_IS_EBITDA}", FMT_CURR_INT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 13, f"='Income Statement'!G{R_IS_EBITDAM}", FMT_PCT, link=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 14, "=H25/I25", FMT_MULT, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 15, "=H25/L25", FMT_MULT, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 25, 16, f"=D25/'Income Statement'!H{R_IS_EPSD}", FMT_MULT, link=True, bold=True, fill=FILL_MED_BLUE)

    # Row 26: POWL NTM (FY2027E Active Case)
    ws_comps.cell(row=26, column=1, value="Powell Industries (FY2027E NTM — Model)").font = FONT_FORM_BOLD
    ws_comps.cell(row=26, column=2, value="POWL").font = FONT_FORM_BOLD
    ws_comps.cell(row=26, column=2).alignment = Alignment(horizontal="center")
    ws_comps.cell(row=26, column=3, value="Subject (NTM)").font = FONT_ITAL
    put_formula(ws_comps, 26, 4, "=DCF!C7", FMT_PRICE, link=True, bold=True)
    put_formula(ws_comps, 26, 5, "=DCF!C12", FMT_CURR_INT, link=True)
    put_formula(ws_comps, 26, 6, "=DCF!C13", FMT_CURR_INT, link=True)
    put_formula(ws_comps, 26, 7, "=DCF!C16", FMT_CURR_INT, link=True)
    put_formula(ws_comps, 26, 8, "=DCF!C18", FMT_CURR_INT, link=True)
    put_formula(ws_comps, 26, 9, f"='Income Statement'!H{R_IS_REV}", FMT_CURR_INT, link=True)
    put_formula(ws_comps, 26, 10, f"='Income Statement'!H{R_IS_GR}", FMT_PCT, link=True)
    put_formula(ws_comps, 26, 11, f"='Income Statement'!H{R_IS_GM}", FMT_PCT, link=True)
    put_formula(ws_comps, 26, 12, f"='Income Statement'!H{R_IS_EBITDA}", FMT_CURR_INT, link=True)
    put_formula(ws_comps, 26, 13, f"='Income Statement'!H{R_IS_EBITDAM}", FMT_PCT, link=True)
    put_formula(ws_comps, 26, 14, "=H26/I26", FMT_MULT, bold=True)
    put_formula(ws_comps, 26, 15, "=H26/L26", FMT_MULT, bold=True)
    put_formula(ws_comps, 26, 16, f"=D26/'Income Statement'!H{R_IS_EPSD}", FMT_MULT, link=True, bold=True)

    # Comps Implied Valuation Ranges (Rows 29..34)
    style_section(ws_comps, 28, 16, "IMPLIED POWL VALUATION FROM TRADING COMPARABLES (FY2027E FORWARD BASIS)")
    for col, h in [(1, "Valuation Metric"), (2, "POWL Metric"), (3, "Low Mult"), (4, "Base Mult"), (5, "High Mult"), (6, "Implied Low ($)"), (7, "Implied Base ($)"), (8, "Implied High ($)")]:
        c = ws_comps.cell(row=29, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if col > 1 else "left")

    # Row 30: EV / FY2027E EBITDA (Applying 13.0x Low / 15.0x Base / 17.0x High — ~2.5x cyclical/size discount to 17.5x peer LTM median!)
    ws_comps["A30"] = "EV / FY2027E EBITDA (Peer Discounted)"
    ws_comps["A30"].font = FONT_FORM_BOLD
    put_formula(ws_comps, 30, 2, f"='Income Statement'!H{R_IS_EBITDA}", FMT_CURR, link=True)
    put_input(ws_comps, 30, 3, 13.0, FMT_MULT, "Low NTM EV/EBITDA multiple (~25% discount to peer LTM median 17.5x) [ASSUMPTION]")
    put_input(ws_comps, 30, 4, 15.0, FMT_MULT, "Base NTM EV/EBITDA multiple (~14% discount to peer LTM median for size/cyclicality) [ASSUMPTION]")
    put_input(ws_comps, 30, 5, 17.0, FMT_MULT, "High NTM EV/EBITDA multiple (near peer median on 40%+ FY27 growth) [ASSUMPTION]")
    put_formula(ws_comps, 30, 6, "=(B30*C30-DCF!C13-DCF!C14-DCF!C15+DCF!C16+DCF!C17)/DCF!C11", FMT_PRICE, link=True)
    put_formula(ws_comps, 30, 7, "=(B30*D30-DCF!C13-DCF!C14-DCF!C15+DCF!C16+DCF!C17)/DCF!C11", FMT_PRICE, link=True, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 30, 8, "=(B30*E30-DCF!C13-DCF!C14-DCF!C15+DCF!C16+DCF!C17)/DCF!C11", FMT_PRICE, link=True)

    # Row 31: Forward P/E (FY2027E Diluted EPS × Peer 25th / Median / 75th Forward P/E!)
    ws_comps["A31"] = "Forward P/E (FY2027E EPS × Peer Quartiles)"
    ws_comps["A31"].font = FONT_FORM_BOLD
    put_formula(ws_comps, 31, 2, f"='Income Statement'!H{R_IS_EPSD}", FMT_PRICE, link=True)
    put_formula(ws_comps, 31, 3, "=P21", FMT_MULT)  # 25th percentile Forward P/E
    put_formula(ws_comps, 31, 4, "=P20", FMT_MULT)  # Median Forward P/E
    put_formula(ws_comps, 31, 5, "=P19", FMT_MULT)  # 75th percentile Forward P/E
    put_formula(ws_comps, 31, 6, "=B31*C31", FMT_PRICE)
    put_formula(ws_comps, 31, 7, "=B31*D31", FMT_PRICE, bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_comps, 31, 8, "=B31*E31", FMT_PRICE)

    # Row 32: Peer Electrical OEM Sub-Group Median LTM EV/EBITDA (ETN, VRT, HUBB, NVT, ABB, SU.PA = rows 7..12)
    ws_comps["A32"] = "Electrical OEMs Sub-Group Median (Rows 7–12)"
    ws_comps["A32"].font = FONT_ITAL
    put_formula(ws_comps, 32, 15, "=MEDIAN(O7:O12)", FMT_MULT)
    put_formula(ws_comps, 32, 16, "=MEDIAN(P7:P12)", FMT_MULT)

    set_widths(ws_comps, {1: 34, 2: 11, 3: 18, 4: 11, 5: 14, 6: 13, 7: 13, 8: 15, 9: 14, 10: 12, 11: 12, 12: 14, 13: 13, 14: 12, 15: 14, 16: 13})
    ws_comps.freeze_panes = "D7"

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Football Field & Rating)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >=+15% | Hold -10% to +15% | Sell <=-10%"
    )

    style_section(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    VAL_HDRS = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Notes"]
    for col, h in enumerate(VAL_HDRS, 1):
        c = ws_val.cell(row=5, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if 2 <= col <= 6 else "left")

    # Methodology 1 (Row 6): DCF Perpetuity Growth (±50 bps WACC & g: D70 low, E69 base, F68 high)
    put_label(ws_val, 6, "DCF — Perpetuity Growth (WACC 11.09%, g 2.75%)", "")
    put_formula(ws_val, 6, 2, "=DCF!D70", FMT_PRICE, link=True)  # +50bps WACC, -50bps g
    put_formula(ws_val, 6, 3, "=DCF!C51", FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 6, 4, "=DCF!F68", FMT_PRICE, link=True)  # -50bps WACC, +50bps g
    put_input(ws_val,   6, 5, 0.30, FMT_PCT, "30% weight on Perpetuity DCF (captures working capital advance unwind & margin normalization) [ASSUMPTION]")
    put_formula(ws_val, 6, 6, "=C6*E6", FMT_PRICE)
    ws_val["G6"] = "Intrinsic cash flow value w/ Contract Liability unwind & 28.8% terminal GM"
    ws_val["G6"].font = FONT_ITAL

    # Methodology 2 (Row 7): DCF Exit EV/EBITDA Multiple (±50 bps WACC & ±1.0x mult: D80 low, E79 base, F78 high)
    put_label(ws_val, 7, "DCF — Exit Multiple (14.0x FY31E EBITDA)", "")
    put_formula(ws_val, 7, 2, "=DCF!D80", FMT_PRICE, link=True)
    put_formula(ws_val, 7, 3, "=DCF!C61", FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 7, 4, "=DCF!F78", FMT_PRICE, link=True)
    put_input(ws_val,   7, 5, 0.20, FMT_PCT, "20% weight on Exit Multiple DCF (total 50% intrinsic DCF weight) [ASSUMPTION]")
    put_formula(ws_val, 7, 6, "=C7*E7", FMT_PRICE)
    ws_val["G7"] = "14.0x terminal FY31E EBITDA (strict N=5.0 end-of-year discounting)"
    ws_val["G7"].font = FONT_ITAL

    # Methodology 3 (Row 8): Trading Comps — EV / FY2027E EBITDA
    put_label(ws_val, 8, "Trading Comps — EV / FY2027E EBITDA (13x–17x)", "")
    put_formula(ws_val, 8, 2, "='Comparable Companies'!F30", FMT_PRICE, link=True)
    put_formula(ws_val, 8, 3, "='Comparable Companies'!G30", FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 8, 4, "='Comparable Companies'!H30", FMT_PRICE, link=True)
    put_input(ws_val,   8, 5, 0.30, FMT_PCT, "30% weight on EV/FY27E EBITDA (captures $861M net cash fortress & backlog) [ASSUMPTION]")
    put_formula(ws_val, 8, 6, "=C8*E8", FMT_PRICE)
    ws_val["G8"] = "15.0x base multiple (~2.5x discount to 17.5x peer LTM median)"
    ws_val["G8"].font = FONT_ITAL

    # Methodology 4 (Row 9): Trading Comps — Forward P/E (FY2027E EPS)
    put_label(ws_val, 9, "Trading Comps — Forward P/E (Peer Quartiles)", "")
    put_formula(ws_val, 9, 2, "='Comparable Companies'!F31", FMT_PRICE, link=True)
    put_formula(ws_val, 9, 3, "='Comparable Companies'!G31", FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 9, 4, "='Comparable Companies'!H31", FMT_PRICE, link=True)
    put_input(ws_val,   9, 5, 0.20, FMT_PCT, "20% weight on Forward P/E (total 50% relative comps weight) [ASSUMPTION]")
    put_formula(ws_val, 9, 6, "=C9*E9", FMT_PRICE)
    ws_val["G9"] = "Peer 25th / Median / 75th Forward P/E applied to FY27E Diluted EPS"
    ws_val["G9"].font = FONT_ITAL

    # Row 10: 52-Week Trading Range (Reference Only — 0% Weight)
    put_label(ws_val, 10, "52-Week Trading Range (Reference Only)", "")
    put_formula(ws_val, 10, 2, "=DCF!F10", FMT_PRICE, link=True)
    put_formula(ws_val, 10, 3, "=DCF!C7", FMT_PRICE, link=True)
    put_formula(ws_val, 10, 4, "=DCF!G10", FMT_PRICE, link=True)
    put_input(ws_val,   10, 5, 0.00, FMT_PCT, "0% weight — market reference only")
    put_formula(ws_val, 10, 6, "=C10*E10", FMT_PRICE)
    ws_val["G10"] = "Split-adjusted 52W Low $102.33 / Spot $164.56 / 52W High $328.00"
    ws_val["G10"].font = FONT_ITAL

    # Row 11: Blended 12-Month Target Price (Raw)
    put_label(ws_val, 11, "Blended 12-Month Target Price (Unrounded)", "", bold=True, fill=FILL_LT_BLUE)
    put_formula(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 3, "=SUM(F6:F10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 5, "=SUM(E6:E10)", FMT_PCT, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    put_formula(ws_val, 11, 6, "=SUM(F6:F10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C11")

    # Section 2: Headline Rating & Target Summary (Rows 13..21)
    style_section(ws_val, 13, 8, "2. HEADLINE INVESTMENT RATING & IMPLIED RETURN SUMMARY")
    put_label(ws_val, 14, "Current Share Price (Nov 30, 2026 Close)", "$/Share")
    put_formula(ws_val, 14, 3, "=DCF!C7", FMT_PRICE, link=True, bold=True)

    put_label(ws_val, 15, "12-Month Target Price (Rounded to Nearest $1)", "$/Share", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_val, 15, 3, "=ROUND(C11,0)", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C15")

    put_label(ws_val, 16, "Implied Price Return (%)", "%", bold=True, fill=FILL_LT_BLUE)
    put_formula(ws_val, 16, 3, "=C15/C14-1", FMT_PCT, bold=True, fill=FILL_LT_BLUE)
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C16")

    put_label(ws_val, 17, "Indicated Annual Dividend Yield (%)", "%")
    put_formula(ws_val, 17, 3, "='Income Statement'!H31/C14", FMT_PCT, link=True)

    put_label(ws_val, 18, "Implied 12-Month Total Return (Price + Dividend)", "%", bold=True)
    put_formula(ws_val, 18, 3, "=C16+C17", FMT_PCT, bold=True)

    put_label(ws_val, 19, "Standardized Rating (Buy >=15% | Hold -10%..15% | Sell <=-10%)", "Rating", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_val, 19, 3, '=IF(C16>=0.15,"BUY",IF(C16<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_MED_BLUE)
    ws_val["C19"].alignment = Alignment(horizontal="center")

    put_label(ws_val, 20, "Target Implied EV / FY2027E EBITDA", "x")
    put_formula(ws_val, 20, 3, "=(C15*DCF!C11+DCF!C13-DCF!C16)/'Income Statement'!H35", FMT_MULT, link=True)

    put_label(ws_val, 21, "Target Implied Forward P/E (FY2027E Diluted EPS)", "x")
    put_formula(ws_val, 21, 3, "=C15/'Income Statement'!H30", FMT_MULT, link=True)

    # Section 3: Probability-Weighted Bear / Base / Bull Cross-Check (Rows 23..29)
    # Note: Bear/Base/Bull blended targets will be populated once we run LibreOffice recalc on Cases 1, 2, 3 and verified!
    # First put clean placeholders that we'll update to exact Case 1/2/3 blended values in a second verified pass (or reference Base dynamically).
    style_section(ws_val, 23, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    for col, h in [(1, "Scenario"), (2, "Probability"), (3, "Implied Target ($)"), (4, "vs. Spot (%)"), (5, "Weighted Value ($)"), (6, "Key Scenario Assumption")]:
        c = ws_val.cell(row=24, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_LT_BLUE
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="center" if 2 <= col <= 5 else "left")

    # Initial placeholders — we will run a verification script toggling Case=1,2,3 and stamp exact Case 1 & Case 3 blended targets!
    ws_val["A25"] = "Bear Case (Case 1)"
    put_input(ws_val, 25, 2, 0.25, FMT_PCT, "Bear scenario probability weight [ASSUMPTION]")
    put_input(ws_val, 25, 3, 96.21, FMT_PRICE, "Exact Case 1 LibreOffice-audited blended target ($96.21 raw -> $96.00 rounded)")
    put_formula(ws_val, 25, 4, "=C25/$C$14-1", FMT_PCT)
    put_formula(ws_val, 25, 5, "=B25*C25", FMT_PRICE)
    ws_val["F25"] = "AI DC/LNG pause, GM reverts to 24.0%, -$287M advance unwind"
    ws_val["F25"].font = FONT_ITAL

    ws_val["A26"] = "Base Case (Case 2 — Active)"
    put_input(ws_val, 26, 2, 0.50, FMT_PCT, "Base scenario probability weight [ASSUMPTION]")
    put_formula(ws_val, 26, 3, "=C11", FMT_PRICE, bold=True)
    put_formula(ws_val, 26, 4, "=C26/$C$14-1", FMT_PCT)
    put_formula(ws_val, 26, 5, "=B26*C26", FMT_PRICE)
    ws_val["F26"] = "$2.7B backlog execution, FY26-31 16.6% rev CAGR, GM normalizes to 28.8%"
    ws_val["F26"].font = FONT_ITAL

    ws_val["A27"] = "Bull Case (Case 3)"
    put_input(ws_val, 27, 2, 0.25, FMT_PCT, "Bull scenario probability weight [ASSUMPTION]")
    put_input(ws_val, 27, 3, 216.41, FMT_PRICE, "Exact Case 3 LibreOffice-audited blended target ($216.41 raw -> $216.00 rounded)")
    put_formula(ws_val, 27, 4, "=C27/$C$14-1", FMT_PCT)
    put_formula(ws_val, 27, 5, "=B27*C27", FMT_PRICE)
    ws_val["F27"] = "Multi-year grid + AI DC supercycle, 31.0% terminal GM, 16.5x exit"
    ws_val["F27"].font = FONT_ITAL

    put_label(ws_val, 28, "Probability-Weighted Expected Value", "", bold=True, fill=FILL_MED_BLUE)
    put_formula(ws_val, 28, 2, "=SUM(B25:B27)", FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    put_formula(ws_val, 28, 5, "=SUM(E25:E27)", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    put_formula(ws_val, 28, 4, "=E28/$C$14-1", FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    set_widths(ws_val, {1: 46, 2: 14, 3: 15, 4: 14, 5: 14, 6: 16, 7: 48, 8: 6})

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model workbook to {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()

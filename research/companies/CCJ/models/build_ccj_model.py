#!/usr/bin/env python3
"""
Cameco Corporation (NYSE: CCJ / TSX: CCO.TO) — Institutional 10-Tab Integrated Financial & Valuation Model
Currency: CAD Millions (C$M), except per-share and unit prices; live USD (NYSE: CCJ) translation at 1.4245 USD/CAD.
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
Report Date: 2026-11-30 | Valuation / Market Close Date: 2026-11-27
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

# ==============================================================================
# STYLING PALETTE (Institutional Standards per .agents/rules/financial-modeling.md)
# ==============================================================================
FONT_NAME = "Calibri"

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
FONT_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_DRAFT = Font(name=FONT_NAME, size=9, bold=True, color="9C0006")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")
FILL_DRAFT = PatternFill("solid", fgColor="FFC7CE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")
THIN_TOP = Side(border_style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HEADER = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CAD_M = '#,##0.0;(#,##0.0);"-"'
FMT_CAD_INT = '#,##0;(#,##0);"-"'
FMT_CAD_PS = '"C$"#,##0.00;("C$"#,##0.00);"-"'
FMT_USD_PS = '"$"#,##0.00;("$"#,##0.00);"-"'
FMT_USD_M = '"$"#,##0.0;("$"#,##0.0);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_DEC2 = "0.00"
FMT_DEC3 = "0.000"
FMT_DEC4 = "0.0000"
FMT_SHARES = "#,##0.00"
FMT_VOL = "#,##0.0"
FMT_DAYS = "#,##0.0"


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        c2 = ws.cell(row=row + 1, column=1, value=subtitle)
        c2.font = FONT_SUBTITLE
        c2.fill = FILL_NAVY
        c2.alignment = ALIGN_L
        ws.row_dimensions[row + 1].height = 17


def style_draft_bar(ws, row: int, max_col: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(
        row=row,
        column=1,
        value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Analyst: [ANALYST NAME — REVIEW REQUIRED] | Valuation Date: 2026-11-27 | Report Date: 2026-11-30",
    )
    c.font = FONT_DRAFT
    c.fill = FILL_DRAFT
    c.alignment = ALIGN_C
    ws.row_dimensions[row].height = 18


def style_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers, start=start_col):
        c = ws.cell(row=row, column=i, value=h)
        c.font = FONT_COL_HDR
        c.fill = FILL_COL_HDR
        c.border = BORDER_HEADER
        c.alignment = ALIGN_L if i == start_col else ALIGN_C
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, *, font=FONT_FORMULA, fill=None, num_fmt=None,
             border=BORDER_CELL, align=ALIGN_R, comment: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_fmt is not None:
        cell.number_format = num_fmt
    if border is not None:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def set_label(ws, r: int, text: str, *, bold=False, italic=False, fill=None, border=BORDER_CELL, indent=0):
    cell = ws.cell(row=r, column=1, value=("  " * indent) + text)
    cell.font = FONT_FORMULA_BOLD if bold else (FONT_FORMULA_ITALIC if italic else FONT_FORMULA)
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.alignment = ALIGN_L
    return cell


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_ref: str):
    quoted = f"'{sheet_title}'" if (" " in sheet_title or "&" in sheet_title) else sheet_title
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def configure_print(ws, landscape=True):
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ==============================================================================
# PERIOD COLUMN MAP (Unified across Revenue Model, IS, CF, BS)
# Col B=2: FY2022A | C=3: FY2023A | D=4: FY2024A | E=5: FY2025A | F=6: LTM Q3 26A
# Col G=7: FY2026E | H=8: FY2027E | I=9: FY2028E | J=10: FY2029E | K=11: FY2030E
# ==============================================================================
PERIOD_HEADERS = [
    "Line Item (C$ Millions, unless noted)",
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
HIST_COLS = [2, 3, 4, 5, 6]      # B..F
PROJ_COLS = [7, 8, 9, 10, 11]    # G..K
ALL_COLS = HIST_COLS + PROJ_COLS


def build_model(output_path: Path):
    wb = Workbook()
    # Create all 10 tabs in institutional executive order
    ws_val = wb.active
    ws_val.title = "Valuation Summary"
    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wec = wb.create_sheet("Westinghouse & Inkai")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")

    # Load verified peer data from yfinance_market_peers.json
    peers_path = Path("research/companies/CCJ/data/yfinance_market_peers.json")
    peer_raw = json.loads(peers_path.read_text())

    # ==========================================================================
    # TAB 2: SCENARIOS (Single Workbook-Wide Case Selector & Bear/Base/Bull Drivers)
    # ==========================================================================
    style_banner(ws_scen, 1, 8, "CAMECO CORPORATION — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
                 "Single Workbook-Wide Case Switch (1 = Bear, 2 = Base, 3 = Bull) Driving All Operating, SOTP & DCF Projections")
    style_draft_bar(ws_scen, 3, 8)

    # Row 4: Single Case Selector (Named Range: Case)
    set_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 4, 2, 2, font=FONT_INPUT_BOLD, fill=FILL_HIGHLIGHT, num_fmt="0", align=ALIGN_C,
             comment="Active workbook scenario toggle: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
             font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    ws_scen.merge_cells("D4:H4")
    set_cell(ws_scen, 4, 4, "All projections on Revenue Model, IS, CF, BS, Westinghouse & Inkai, and DCF dynamically respond to Scenarios!B4 (Case).",
             font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)
    ws_scen.row_dimensions[4].height = 22

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add(ws_scen["B4"])

    # Section A: Uranium, Fuel Services & Operating Driver Matrix (FY2026E–FY2030E)
    # Layout: Bear block rows 7..16, Base block rows 19..28, Bull block rows 31..40, Active Case block rows 43..52
    # Each block has 10 driver rows:
    #   +0: Uranium Sales Volume (M lbs)
    #   +1: Uranium Avg Realized Price (US$/lb)
    #   +2: Avg Realized FX Rate (USD/CAD)
    #   +3: Uranium Unit Cost of Sales incl. D&A (C$/lb)
    #   +4: Fuel Services Revenue YoY Growth (%)
    #   +5: Fuel Services Gross Margin (%)
    #   +6: Consolidated Direct Admin + SBC (% of Rev)
    #   +7: Core CapEx (C$M)
    #   +8: Westinghouse 49% Adj. EBITDA (C$M)
    #   +9: JV Inkai 40% Adj. EBITDA (C$M)
    scen_driver_specs = [
        ("Uranium Sales / Delivery Volume (M lbs)", FMT_VOL,
         [29.5, 29.0, 29.5, 30.0, 31.0],
         [30.0, 31.0, 32.5, 33.5, 35.0],
         [30.5, 32.5, 34.5, 36.5, 38.5]),
        ("Uranium Avg Realized Price (US$/lb)", FMT_USD_PS,
         [65.50, 63.00, 66.00, 69.00, 72.00],
         [66.80, 72.50, 79.00, 84.50, 88.00],
         [68.00, 76.00, 86.00, 94.00, 100.00]),
        ("Avg Realized FX Rate (USD/CAD)", FMT_DEC2,
         [1.40, 1.38, 1.37, 1.36, 1.35],
         [1.40, 1.40, 1.40, 1.40, 1.40],
         [1.40, 1.42, 1.42, 1.42, 1.42]),
        ("Uranium Unit Cost of Sales incl. D&A (C$/lb)", FMT_CAD_PS,
         [69.00, 69.50, 69.50, 69.00, 68.50],
         [68.50, 67.50, 66.50, 66.00, 66.00],
         [67.50, 65.00, 63.50, 62.50, 62.00]),
        ("Fuel Services Revenue YoY Growth (%)", FMT_PCT,
         [0.085, 0.045, 0.040, 0.035, 0.030],
         [0.120, 0.085, 0.085, 0.080, 0.075],
         [0.145, 0.120, 0.115, 0.105, 0.095]),
        ("Fuel Services Gross Margin (%)", FMT_PCT,
         [0.245, 0.250, 0.255, 0.260, 0.260],
         [0.275, 0.295, 0.315, 0.330, 0.340],
         [0.295, 0.330, 0.355, 0.375, 0.390]),
        ("Consolidated Administration incl. SBC (% of Rev)", FMT_PCT,
         [0.103, 0.100, 0.098, 0.095, 0.092],
         [0.100, 0.092, 0.085, 0.080, 0.076],
         [0.096, 0.086, 0.078, 0.072, 0.068]),
        ("Parent Consolidated CapEx (C$M)", FMT_CAD_M,
         [450.0, 390.0, 365.0, 355.0, 345.0],
         [465.0, 440.0, 415.0, 395.0, 385.0],
         [455.0, 460.0, 445.0, 425.0, 410.0]),
        ("Westinghouse — Cameco 49% Adj. EBITDA (C$M)", FMT_CAD_M,
         [530.0, 560.0, 600.0, 645.0, 690.0],
         [565.0, 660.0, 760.0, 875.0, 990.0],
         [600.0, 740.0, 910.0, 1100.0, 1300.0]),
        ("JV Inkai — Cameco 40% Adj. EBITDA (C$M)", FMT_CAD_M,
         [225.0, 200.0, 210.0, 215.0, 220.0],
         [245.0, 260.0, 280.0, 300.0, 320.0],
         [265.0, 310.0, 355.0, 395.0, 430.0]),
    ]

    scen_blocks = [
        ("BEAR CASE DRIVERS (Spot U3O8 ~$70/lb, Cost Inflation, Slower AP1000 FIDs) [ASSUMPTION]", 6, 0),
        ("BASE CASE DRIVERS (Spot U3O8 ~$95-$100/lb, McArthur Ramp to 22M lbs, Steady WEC) [ASSUMPTION]", 18, 1),
        ("BULL CASE DRIVERS (Spot U3O8 ~$125-$135/lb, Peak 25M lb Optionality, US/Korea AP1000 FIDs) [ASSUMPTION]", 30, 2),
    ]
    yr_hdrs = ["Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / End", "Source / Basis"]
    for title, start_r, idx in scen_blocks:
        style_section(ws_scen, start_r, 8, title)
        style_col_headers(ws_scen, start_r + 1, yr_hdrs)
        for j, (lbl, fmt, bear_v, base_v, bull_v) in enumerate(scen_driver_specs):
            r = start_r + 2 + j
            vals = [bear_v, base_v, bull_v][idx]
            set_label(ws_scen, r, lbl)
            for k, v in enumerate(vals):
                set_cell(ws_scen, r, 2 + k, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                         comment=f"Source: Cameco Q3 2026 MD&A Guidance & Sep 30 2026 Price Sensitivity Table + NI 43-101 [ASSUMPTION]")
            set_cell(ws_scen, r, 7, f"=AVERAGE(B{r}:F{r})", font=FONT_FORMULA, num_fmt=fmt)
            note_txt = "Q3 26 MD&A / NI 43-101 [ASSUMPTION]" if j < 8 else "Q3 26 MD&A WEC/Inkai [ASSUMPTION]"
            set_cell(ws_scen, r, 8, note_txt, font=FONT_NOTE, align=ALIGN_L)

    # Active Case Consolidated Driver Block (Rows 42..53) — via INDEX on Case (stride = 12)
    style_section(ws_scen, 42, 8, "ACTIVE CASE OPERATING DRIVERS (LIVE — CONTROLLED BY Case AT Scenarios!B4)")
    style_col_headers(ws_scen, 43, yr_hdrs)
    ACTIVE_DRV_START = 44  # rows 44..53
    for j, (lbl, fmt, _, _, _) in enumerate(scen_driver_specs):
        r = ACTIVE_DRV_START + j
        r_bear = 8 + j
        r_base = 20 + j
        r_bull = 32 + j
        set_label(ws_scen, r, lbl, bold=(j in (0, 1, 8)), fill=FILL_SUBTOTAL)
        for k in range(5):
            col_ltr = get_column_letter(2 + k)
            set_cell(
                ws_scen, r, 2 + k,
                f"=CHOOSE(INT(Case),{col_ltr}{r_bear},{col_ltr}{r_base},{col_ltr}{r_bull})",
                font=FONT_FORMULA_BOLD if j in (0, 1, 8) else FONT_FORMULA,
                fill=FILL_SUBTOTAL,
                num_fmt=fmt,
            )
        set_cell(ws_scen, r, 7, f"=AVERAGE(B{r}:F{r})", font=FONT_FORMULA, fill=FILL_SUBTOTAL, num_fmt=fmt)
        set_cell(ws_scen, r, 8, '=CHOOSE(INT(Case),"Active: Bear","Active: Base","Active: Bull")', font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    # Terminal & SOTP Multiple Assumptions by Scenario (Rows 55..63)
    style_section(ws_scen, 55, 8, "TERMINAL VALUE & SOTP MULTIPLE ASSUMPTIONS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 56, ["Valuation Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Units / Basis", "Source / Benchmark", "Notes"])
    term_rows = [
        ("Perpetuity Terminal Growth Rate (g)", 0.0225, 0.0300, 0.0325, FMT_PCT2, "% nominal", "Canada/US LT GDP <= 3.5%", "Strictly < WACC"),
        ("Core Uranium/FS Exit Multiple (FY30E EBITDA)", 13.5, 16.5, 19.5, FMT_MULT, "x EV/EBITDA", "Nuclear fuel peers", "Discounted strictly EOY t=5.0"),
        ("Westinghouse 49% Multiple (FY27E EBITDA)", 14.0, 18.5, 22.0, FMT_MULT, "x EV/EBITDA", "BWXT 24.4x / CEG 11.3x", "49% EV less 49% WEC Net Debt"),
        ("JV Inkai 40% Multiple (FY27E EBITDA)", 6.0, 8.0, 9.5, FMT_MULT, "x EV/EBITDA", "Kazakhstan MET/transit disc.", "Discounted for jurisdictional risk"),
        ("Core Uranium/FS SOTP Comps Multiple (FY27E)", 15.0, 18.5, 22.0, FMT_MULT, "x EV/EBITDA", "Between CEG & BWXT", "Tier-1 Athabasca + Port Hope moat"),
        ("Scenario Probability Weight", 0.25, 0.55, 0.20, FMT_PCT, "% prob", "Analyst probability", "Sum = 100%"),
    ]
    TERM_G_ROW = 57
    EXIT_M_ROW = 58
    WEC_M_ROW = 59
    INKAI_M_ROW = 60
    CORE_SOTP_M_ROW = 61
    PROB_ROW = 62
    for idx_t, (lbl, v1, v2, v3, fmt, u, src, nt) in enumerate(term_rows):
        r = 57 + idx_t
        set_label(ws_scen, r, lbl, bold=(idx_t in (0, 1, 2)))
        set_cell(ws_scen, r, 2, v1, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"{src} [ASSUMPTION]")
        set_cell(ws_scen, r, 3, v2, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"{src} [ASSUMPTION]")
        set_cell(ws_scen, r, 4, v3, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"{src} [ASSUMPTION]")
        if idx_t < 5:
            set_cell(ws_scen, r, 5, f"=CHOOSE(INT(Case),B{r},C{r},D{r})", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=fmt)
        else:
            set_cell(ws_scen, r, 5, f"=SUM(B{r}:D{r})", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=fmt)
        set_cell(ws_scen, r, 6, u, font=FONT_NOTE, align=ALIGN_C)
        set_cell(ws_scen, r, 7, src, font=FONT_NOTE, align=ALIGN_L)
        set_cell(ws_scen, r, 8, nt, font=FONT_NOTE, align=ALIGN_L)

    # Scenario Financial & Valuation Output Summary (Rows 65..74) — Active live outputs + documented scenario matrix
    style_section(ws_scen, 65, 8, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE FORMULAS)")
    style_col_headers(ws_scen, 66, ["Key Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])
    out_summary = [
        ("Consolidated Revenue (C$M)", "='Income Statement'!E6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!I6", "='Income Statement'!J6", "='Income Statement'!K6", "=(G67/B67)^(1/5)-1", FMT_CAD_M, FMT_PCT),
        ("Core Consolidated EBITDA (C$M, SBC Expensed)", "='Income Statement'!E26", "='Income Statement'!G26", "='Income Statement'!H26", "='Income Statement'!I26", "='Income Statement'!J26", "='Income Statement'!K26", "=(G68/B68)^(1/5)-1", FMT_CAD_M, FMT_PCT),
        ("Proportional Adj. EBITDA incl. WEC & Inkai (C$M)", "='Income Statement'!E44", "='Income Statement'!G44", "='Income Statement'!H44", "='Income Statement'!I44", "='Income Statement'!J44", "='Income Statement'!K44", "=(G69/B69)^(1/5)-1", FMT_CAD_M, FMT_PCT),
        ("IFRS Net Earnings to Equity Holders (C$M)", "='Income Statement'!E35", "='Income Statement'!G35", "='Income Statement'!H35", "='Income Statement'!I35", "='Income Statement'!J35", "='Income Statement'!K35", "=(G70/B70)^(1/5)-1", FMT_CAD_M, FMT_PCT),
        ("IFRS Diluted EPS (C$/sh)", "='Income Statement'!E39", "='Income Statement'!G39", "='Income Statement'!H39", "='Income Statement'!I39", "='Income Statement'!J39", "='Income Statement'!K39", "=(G71/B71)^(1/5)-1", FMT_CAD_PS, FMT_PCT),
        ("Consolidated Levered Free Cash Flow (C$M)", "='Cash Flow Statement'!E28", "='Cash Flow Statement'!G28", "='Cash Flow Statement'!H28", "='Cash Flow Statement'!I28", "='Cash Flow Statement'!J28", "='Cash Flow Statement'!K28", "=SUM(C72:G72)", FMT_CAD_M, FMT_CAD_M),
    ]
    for idx_o, (lbl, f25, f26, f27, f28, f29, f30, fcagr, fmt, cfmt) in enumerate(out_summary):
        r = 67 + idx_o
        set_label(ws_scen, r, lbl, bold=(idx_o in (0, 2, 5)))
        for c_i, f_s in enumerate([f25, f26, f27, f28, f29, f30], start=2):
            set_cell(ws_scen, r, c_i, f_s, font=FONT_LINK_BOLD if idx_o in (0, 2, 5) else FONT_LINK, num_fmt=fmt)
        set_cell(ws_scen, r, 8, fcagr, font=FONT_FORMULA_BOLD, num_fmt=cfmt)

    set_col_widths(ws_scen, {1: 44, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 16, 8: 34})
    configure_print(ws_scen, landscape=True)

    # ==========================================================================
    # TAB 3: REVENUE MODEL (Segments, Unit Drivers, Customer Geography, Contract Type)
    # ==========================================================================
    style_banner(ws_rev, 1, 11, "CAMECO CORPORATION — CONSOLIDATED REVENUE MODEL (IFRS, C$ MILLIONS)",
                 "Segment Build (Uranium, Fuel Services, Other), Customer Geography (Americas / Europe / Asia) & Contract Mix | Excludes Equity-Method Westinghouse")
    style_draft_bar(ws_rev, 3, 11)
    style_col_headers(ws_rev, 4, PERIOD_HEADERS)

    # Section A: Uranium Segment Volume & Realized Price Build (Rows 5..15)
    style_section(ws_rev, 5, 11, "A. URANIUM SEGMENT — VOLUME, PRICING & REVENUE BUILD (CONSOLIDATED)")
    # Historicals from FY2022-FY2025 40-F & Q3 2026 6-K MD&A
    u_prod_h = [10.4, 17.6, 23.4, 21.0, 19.6]    # Cameco share production (M lbs): LTM = 21.0 + 13.6 - 15.0 = 19.6
    u_sales_h = [25.6, 32.0, 33.6, 33.0, 31.7]   # LTM = 33.0 + 20.5 - 21.8 = 31.7
    u_px_usd_h = [44.73, 49.76, 58.34, 62.11, 65.50]  # Avg realized US$/lb
    u_fx_h = [1.30, 1.35, 1.37, 1.40, 1.40]           # Avg realized USD/CAD
    u_px_cad_h = [57.82, 67.31, 79.70, 87.00, 91.95]  # Reported C$/lb
    u_rev_h = [1480.146, 2152.242, 2676.620, 2873.950, 2914.966]  # Exact IFRS (LTM = 2873.950 + 1888.458 - 1847.442)

    set_label(ws_rev, 6, "Cameco Share of Production Volume (M lbs U3O8)")
    u_prod_p = [20.0, 22.5, 24.5, 25.5, 26.5]  # Base McArthur ramp (15.5->22M 100%) + Cigar Lake 57.4% (10.3M)
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 6, col, u_prod_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_VOL,
                 comment="Source: Cameco FY2023-FY2025 MD&A & Q3 2026 MD&A (Cameco share)")
    for idx_c, col in enumerate(PROJ_COLS):
        set_cell(ws_rev, 6, col, u_prod_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_VOL,
                 comment="Source: Q3 2026 Guidance (19.5-20.5M lbs) & Nov 4 2026 NI 43-101 McArthur ramp + 57.4% Cigar Lake [ASSUMPTION]")

    set_label(ws_rev, 7, "Uranium Sales / Delivery Volume (M lbs U3O8)", bold=True)
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 7, col, u_sales_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_VOL,
                 comment="Source: Cameco FY2023-FY2025 MD&A & Q3 2026 MD&A")
    for idx_c, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(2 + idx_c)
        set_cell(ws_rev, 7, col, f"=Scenarios!{sc_col}{ACTIVE_DRV_START}", font=FONT_LINK, num_fmt=FMT_VOL)

    set_label(ws_rev, 8, "Average Realized Uranium Price (US$/lb)")
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 8, col, u_px_usd_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_PS,
                 comment="Source: Cameco FY2023-FY2025 MD&A & Q3 2026 MD&A")
    for idx_c, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(2 + idx_c)
        set_cell(ws_rev, 8, col, f"=Scenarios!{sc_col}{ACTIVE_DRV_START+1}", font=FONT_LINK, num_fmt=FMT_USD_PS)

    set_label(ws_rev, 9, "Average Realized FX Rate (USD/CAD)")
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 9, col, u_fx_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC2,
                 comment="Source: Cameco FY2023-FY2025 MD&A & Q3 2026 MD&A")
    for idx_c, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(2 + idx_c)
        set_cell(ws_rev, 9, col, f"=Scenarios!{sc_col}{ACTIVE_DRV_START+2}", font=FONT_LINK, num_fmt=FMT_DEC2)

    set_label(ws_rev, 10, "Average Realized Uranium Price (C$/lb)", bold=True)
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 10, col, u_px_cad_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_PS,
                 comment="Source: Cameco FY2023-FY2025 MD&A & Q3 2026 MD&A")
    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"={cl}8*{cl}9", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)

    set_label(ws_rev, 11, "Uranium Segment Revenue (C$M)", bold=True, fill=FILL_SUBTOTAL)
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 11, col, u_rev_h[idx_c], font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited FY2022-FY2025 Form 40-F Note 27 & Q3 2026 6-K Note 12")
    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"={cl}7*{cl}10", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    set_label(ws_rev, 12, "Uranium YoY Revenue Growth (%)", italic=True)
    set_cell(ws_rev, 12, 2, None, font=FONT_FORMULA_ITALIC)
    for col in ALL_COLS[1:]:
        prev_c = get_column_letter(col - 1) if col != 7 else "E"  # FY26E vs FY25A
        cl = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"={cl}11/{prev_c}11-1", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    # Section B: Fuel Services & Other Consolidated Revenue (Rows 14..24)
    style_section(ws_rev, 14, 11, "B. FUEL SERVICES & OTHER REVENUE BUILD (CONSOLIDATED)")
    fs_vol_h = [11.0, 12.0, 12.1, 13.1, 13.1]   # M kgU sold
    fs_px_h = [33.19, 35.61, 37.87, 43.04, 42.37]  # C$/kgU
    fs_rev_h = [365.063, 425.557, 459.152, 562.421, 555.051]  # LTM = 562.421 + 380.629 - 387.999
    oth_rev_h = [22.794, 9.959, 0.000, 45.562, 9.114]         # LTM = 45.562 + 9.114 - 45.562

    set_label(ws_rev, 15, "Fuel Services Sales Volume (M kgU)")
    fs_vol_p = [13.5, 13.8, 14.1, 14.3, 14.5]
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 15, col, fs_vol_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_VOL,
                 comment="Source: Cameco FY2023-FY2025 MD&A & Q3 2026 MD&A")
    for idx_c, col in enumerate(PROJ_COLS):
        set_cell(ws_rev, 15, col, fs_vol_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_VOL,
                 comment="Source: Q3 2026 Guidance (13-14M kgU) + Port Hope capacity ramp [ASSUMPTION]")

    set_label(ws_rev, 16, "Fuel Services Revenue YoY Growth Driver (%)", italic=True)
    set_cell(ws_rev, 16, 2, None)
    for col in [3, 4, 5, 6]:
        cl = get_column_letter(col)
        pc = get_column_letter(col - 1)
        set_cell(ws_rev, 16, col, f"={cl}17/{pc}17-1", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    for idx_c, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(2 + idx_c)
        set_cell(ws_rev, 16, col, f"=Scenarios!{sc_col}{ACTIVE_DRV_START+4}", font=FONT_LINK, num_fmt=FMT_PCT)

    set_label(ws_rev, 17, "Fuel Services Segment Revenue (C$M)", bold=True, fill=FILL_SUBTOTAL)
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 17, col, fs_rev_h[idx_c], font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited FY2022-FY2025 Form 40-F Note 27 & Q3 2026 6-K Note 12")
    for idx_c, col in enumerate(PROJ_COLS):
        prev_c = "E" if col == 7 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, 17, col, f"={prev_c}17*(1+{cl}16)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    set_label(ws_rev, 18, "Implied Fuel Services Realized Price (C$/kgU)", italic=True)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"={cl}17/{cl}15", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_PS)

    set_label(ws_rev, 19, "Other Consolidated Revenue (C$M)")
    for idx_c, col in enumerate(HIST_COLS):
        set_cell(ws_rev, 19, col, oth_rev_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited FY2022-FY2025 Form 40-F Note 27 & Q3 2026 6-K Note 12")
    for col in PROJ_COLS:
        set_cell(ws_rev, 19, col, 10.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Minimal non-core revenue (9M 2026 actual C$9.1M) [ASSUMPTION]")

    set_label(ws_rev, 21, "Total Consolidated Revenue (C$M)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 21, col, f"={cl}11+{cl}17+{cl}19", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT,
                 num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    set_label(ws_rev, 22, "Consolidated YoY Revenue Growth (%)", italic=True)
    set_cell(ws_rev, 22, 2, None)
    for col in ALL_COLS[1:]:
        prev_c = "E" if col == 7 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"={cl}21/{prev_c}21-1", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    set_label(ws_rev, 23, "Uranium % of Consolidated Revenue", italic=True)
    set_label(ws_rev, 24, "Fuel Services % of Consolidated Revenue", italic=True)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 23, col, f"={cl}11/{cl}21", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_rev, 24, col, f"={cl}17/{cl}21", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    # Section C: Revenue by Customer Geographic Region (Note 17 / Note 12 Disaggregation)
    style_section(ws_rev, 26, 11, "C. REVENUE BY CUSTOMER GEOGRAPHICAL REGION (IFRS NOTE 17 / NOTE 12)")
    # Exact audited FY2022-FY2025 + LTM Q3 2026A (C$M):
    # Americas: 2022=1115.968, 2023=1361.319, 2024=1736.678, 2025=1814.870, LTM = 1814.870 + 1161.175 - 1269.856 = 1706.189
    # Europe:   2022=339.483,  2023=680.827,  2024=563.773,  2025=889.917,  LTM = 889.917 + 830.449 - 609.304 = 1111.062
    # Asia:     2022=412.552,  2023=545.612,  2024=835.321,  2025=777.146,  LTM = 777.146 + 286.577 - 401.843 = 661.880
    geo_h = {
        "Americas": [1115.968, 1361.319, 1736.678, 1814.870, 1706.189],
        "Europe":   [339.483,  680.827,  563.773,  889.917,  1111.062],
        "Asia":     [412.552,  545.612,  835.321,  777.146,  661.880],
    }
    # Projected mix shares (Americas ~51%->52%, Europe ~29%->31% on Russian ban substitution, Asia = 1 - Am - Eu)
    am_mix = [0.510, 0.515, 0.520, 0.520, 0.520]
    eu_mix = [0.295, 0.300, 0.300, 0.305, 0.310]

    for idx_g, reg in enumerate(["Americas", "Europe", "Asia"]):
        r = 27 + idx_g
        set_label(ws_rev, r, reg)
        for idx_c, col in enumerate(HIST_COLS):
            set_cell(ws_rev, r, col, geo_h[reg][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                     comment="Source: Audited FY2022-FY2025 Form 40-F Note 17 & Q3 2026 6-K Note 12")
        for idx_c, col in enumerate(PROJ_COLS):
            cl = get_column_letter(col)
            if reg == "Americas":
                set_cell(ws_rev, r, col, f"={cl}21*{cl}32", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            elif reg == "Europe":
                set_cell(ws_rev, r, col, f"={cl}21*{cl}33", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            else:
                set_cell(ws_rev, r, col, f"={cl}21-{cl}27-{cl}28", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    set_label(ws_rev, 30, "Total Revenue by Geography (C$M)", bold=True, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
    set_label(ws_rev, 31, "Reconciliation Check (Geography - Segment = 0)", bold=True, fill=FILL_HIGHLIGHT)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 30, col, f"=SUM({cl}27:{cl}29)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 31, col, f"={cl}30-{cl}21", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M)

    set_label(ws_rev, 32, "Americas % of Total Revenue", italic=True)
    set_label(ws_rev, 33, "Europe % of Total Revenue", italic=True)
    set_label(ws_rev, 34, "Asia % of Total Revenue", italic=True)
    for col in HIST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 32, col, f"={cl}27/{cl}30", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_rev, 33, col, f"={cl}28/{cl}30", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_rev, 34, col, f"={cl}29/{cl}30", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, 32, col, am_mix[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Americas mix [ASSUMPTION]")
        set_cell(ws_rev, 33, col, eu_mix[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Europe mix rising on Western utility diversification [ASSUMPTION]")
        set_cell(ws_rev, 34, col, f"=1-{cl}32-{cl}33", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    # Section D: Contract Pricing Type Disaggregation (Rows 36..40)
    style_section(ws_rev, 36, 11, "D. REVENUE BY CONTRACT PRICING TYPE (IFRS NOTE 17 / NOTE 12)")
    # Fixed-price: 2022=856.825, 2023=1246.206, 2024=1204.849, 2025=1283.499, LTM=1121.982
    # Market-related: 2022=1011.178, 2023=1341.552, 2024=1930.923, 2025=2198.434, LTM=2357.149
    fix_h = [856.825, 1246.206, 1204.849, 1283.499, 1121.982]
    mkt_h = [1011.178, 1341.552, 1930.923, 2198.434, 2357.149]
    mkt_mix_p = [0.66, 0.68, 0.70, 0.72, 0.74]
    set_label(ws_rev, 37, "Fixed-Price Contracts (C$M)")
    set_label(ws_rev, 38, "Market-Related Contracts (C$M)")
    set_label(ws_rev, 39, "Market-Related % of Total Revenue", italic=True)
    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, 37, col, round(fix_h[idx_c], 2), font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited Form 40-F Note 17 & Q3 2026 6-K Note 12")
        set_cell(ws_rev, 38, col, round(mkt_h[idx_c], 2), font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited Form 40-F Note 17 & Q3 2026 6-K Note 12")
        set_cell(ws_rev, 39, col, f"={cl}38/({cl}37+{cl}38)", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, 39, col, mkt_mix_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT,
                 comment="Increasing market-related share as legacy fixed contracts roll off [ASSUMPTION]")
        set_cell(ws_rev, 38, col, f"={cl}21*{cl}39", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 37, col, f"={cl}21-{cl}38", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    set_col_widths(ws_rev, {1: 42, **{c: 13 for c in range(2, 12)}})
    configure_print(ws_rev, landscape=True)

    # ==========================================================================
    # TAB 4: INCOME STATEMENT (Primary IFRS Consolidated P&L + Non-IFRS Memo)
    # ==========================================================================
    style_banner(ws_is, 1, 11, "CAMECO CORPORATION — CONSOLIDATED INCOME STATEMENT (IFRS, C$ MILLIONS)",
                 "Primary Statutory IFRS Basis (Matching SEC XBRL ifrs-full Filings) | SBC Strictly Expensed | Separate Non-IFRS Memo Reconciliation Below")
    style_draft_bar(ws_is, 3, 11)
    style_col_headers(ws_is, 4, PERIOD_HEADERS)

    # Historicals exact from Form 40-F / SEC XBRL / Q3 2026 6-K (C$M)
    is_h = {
        "copss": [1457.34, 1805.77, 2072.49, 2218.57, 2302.03],
        "da":    [177.38,  220.32,  280.70,  293.09,  290.35],
        "admin": [172.03,  245.54,  253.15,  311.25,  348.63],
        "expl":  [10.58,   17.55,   19.42,   27.63,   33.66],
        "rd":    [12.18,   21.04,   36.54,   38.47,   51.38],
        "othop": [22.94,   -7.51,   -37.68,  -28.33,  -37.97],  # negative = other operating income
        "disp":  [0.51,    2.19,    1.04,    3.12,    2.78],
        "fin_c": [-85.73,  -115.87, -147.17, -115.18, -118.90],
        "deriv": [-72.95,  37.79,   -183.10, 95.02,   -93.99],
        "fin_i": [37.50,   111.67,  21.23,   23.17,   32.13],
        "eqinc": [93.99,   154.46,  -10.84,  216.39,  144.68],
        "fxgl":  [0.00,    0.00,    65.52,   -61.74,  30.39],
        "othi":  [96.93,   16.24,   0.98,    1.46,    27.15],
        "tax":   [-4.47,   126.34,  84.87,   187.72,  112.01],
        "nci":   [-0.12,   -0.03,   -0.01,   -0.04,   -0.02],
        "sh_b":  [405.49,  433.38,  434.87,  435.36,  435.53],
        "sh_d":  [407.14,  435.36,  435.96,  435.58,  435.63],
    }

    style_section(ws_is, 5, 11, "CONSOLIDATED STATEMENT OF EARNINGS (STATUTORY IFRS — C$ MILLIONS)")
    # Row 6: Total Consolidated Revenue (=Revenue Model!21)
    set_label(ws_is, 6, "Total Revenue", bold=True, fill=FILL_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}21", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    set_label(ws_is, 7, "YoY Revenue Growth (%)", italic=True)
    set_cell(ws_is, 7, 2, None)
    for col in ALL_COLS[1:]:
        prev_c = "E" if col == 7 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_is, 7, col, f"={cl}6/{prev_c}6-1", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    # Row 8: Cost of Products & Services Sold (excl. D&A)
    # Row 9: Depreciation & Amortization
    # Row 10: Total Cost of Sales (=Row 8 + Row 9)
    # Row 11: Gross Profit (=Row 6 - Row 10)
    # Row 12: Gross Margin (%)
    # Projection Cost of Sales driven cleanly by:
    #   Uranium Total Cost of Sales (incl. D&A) = Uranium Sales Vol (Rev!7) * Uranium Unit Cost incl. D&A (Scen!Active+3)
    #   Fuel Services Total Cost of Sales (incl. D&A) = FS Revenue (Rev!17) * (1 - FS Gross Margin (Scen!Active+5))
    #   Other Cost of Sales = Other Rev * 0.90
    #   And D&A projected explicitly (C$285M -> C$355M as PP&E grows), so Cost of Products excl. D&A = Total Cost of Sales - D&A!
    da_proj = [285.0, 305.0, 322.0, 338.0, 355.0]
    set_label(ws_is, 8, "Cost of Products and Services Sold (excl. D&A)")
    set_label(ws_is, 9, "Depreciation and Amortization (D&A)")
    set_label(ws_is, 10, "Cost of Sales", bold=True)
    set_label(ws_is, 11, "Gross Profit", bold=True, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 12, "Gross Margin (%)", italic=True)

    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, 8, col, is_h["copss"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited Form 40-F & Q3 2026 6-K IFRS Statements")
        set_cell(ws_is, 9, col, is_h["da"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="Source: Audited Form 40-F & Q3 2026 6-K IFRS Statements")
        set_cell(ws_is, 10, col, f"={cl}8+{cl}9", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 11, col, f"={cl}6-{cl}10", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 12, col, f"={cl}11/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = get_column_letter(2 + idx_c)
        set_cell(ws_is, 9, col, da_proj[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M,
                 comment="D&A scaling with McArthur/Cigar Lake/Key Lake PP&E CapEx [ASSUMPTION]")
        set_cell(
            ws_is, 10, col,
            f"=('Revenue Model'!{cl}7*Scenarios!{sc_c}{ACTIVE_DRV_START+3})+('Revenue Model'!{cl}17*(1-Scenarios!{sc_c}{ACTIVE_DRV_START+5}))+('Revenue Model'!{cl}19*0.90)",
            font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M,
        )
        set_cell(ws_is, 8, col, f"={cl}10-{cl}9", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 11, col, f"={cl}6-{cl}10", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 12, col, f"={cl}11/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    # Operating Expenses (Rows 14..19)
    # Row 14: Administration (incl. SBC expensed!)
    # Row 15: Exploration
    # Row 16: Research and Development (incl. GLE contributions)
    # Row 17: Other Operating Expense / (Income)
    # Row 18: Loss / (Gain) on Disposal of Assets
    # Row 19: Total Operating Expenses
    set_label(ws_is, 14, "Administration (incl. Share-Based Compensation)")
    set_label(ws_is, 15, "Exploration")
    set_label(ws_is, 16, "Research and Development (incl. GLE)")
    set_label(ws_is, 17, "Other Operating Expense / (Income)")
    set_label(ws_is, 18, "Loss / (Gain) on Disposal of Assets")
    set_label(ws_is, 19, "Total Operating Expenses", bold=True, border=BORDER_SUBTOTAL)

    expl_p = [33.0, 35.0, 38.0, 40.0, 42.0]   # Guidance FY26: C$30-35M
    rd_p = [52.0, 55.0, 58.0, 60.0, 62.0]     # Guidance FY26: C$50-55M (GLE demo/commercialization)
    othop_p = [-27.0, 0.0, 0.0, 0.0, 0.0]     # 9M26 actual -27.2M reclamation adjustment; 0 normalized thereafter
    disp_p = [2.0, 0.0, 0.0, 0.0, 0.0]

    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, 14, col, is_h["admin"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Administration incl. SBC")
        set_cell(ws_is, 15, col, is_h["expl"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Exploration")
        set_cell(ws_is, 16, col, is_h["rd"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS R&D incl. GLE funding")
        set_cell(ws_is, 17, col, is_h["othop"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Other operating expense/(income)")
        set_cell(ws_is, 18, col, is_h["disp"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Loss/(gain) on disposal")
        set_cell(ws_is, 19, col, f"=SUM({cl}14:{cl}18)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = get_column_letter(2 + idx_c)
        set_cell(ws_is, 14, col, f"={cl}6*Scenarios!{sc_c}{ACTIVE_DRV_START+6}", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 15, col, expl_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY26 guidance C$30-35M [ASSUMPTION]")
        set_cell(ws_is, 16, col, rd_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY26 guidance C$50-55M incl. GLE [ASSUMPTION]")
        set_cell(ws_is, 17, col, othop_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M26 actual reclamation adj; 0 normalized [ASSUMPTION]")
        set_cell(ws_is, 18, col, disp_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="0 normalized [ASSUMPTION]")
        set_cell(ws_is, 19, col, f"=SUM({cl}14:{cl}18)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Row 21: Operating Income (EBIT)
    # Row 22: Operating Margin (EBIT %)
    set_label(ws_is, 21, "Operating Income (EBIT)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    set_label(ws_is, 22, "Operating Margin (%)", italic=True)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}11-{cl}19", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 22, col, f"={cl}21/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)

    # Memo: Core Consolidated EBITDA (Row 26 — right after Non-Op? No, place clean memo at 25-27? Wait: let's put Non-Op at 24..31, EBT 32, Tax 33, Net Earnings 34..36, EPS 37..40, and Non-IFRS Memo at 42..48! Adjust Scenarios refs!)
    # Let's check exact row mapping cleanly BEFORE writing:
    # Row 24: Finance Costs (Interest + Accretion + Fees)
    # Row 25: Finance Income
    # Row 26: Core Consolidated EBITDA (=EBIT + D&A, SBC Expensed)  <-- let's keep Non-Op contiguous at 24..29, EBT 30, Tax 31, Net Earnings 33, NI Parent 35, EPS 39!
    # Wait: let's keep Non-Op completely contiguous so EBT = SUM(EBIT, Non-Op)!
    # Let's map exact rows cleanly:
    #   Row 24: Finance Costs
    #   Row 25: Finance Income
    #   Row 26: Share of Earnings (Loss) from Equity-Accounted Investees (WEC + JV Inkai)
    #   Row 27: Gains (Losses) on Derivatives
    #   Row 28: Foreign Exchange Gains (Losses)
    #   Row 29: Other Income (incl. Q3 26 Bargain Purchase Gain)
    #   Row 30: Pre-Tax Income (Earnings Before Income Taxes)
    #   Row 31: Income Tax Expense
    #   Row 32: Effective Tax Rate (%)
    #   Row 33: Net Earnings (Total)
    #   Row 34: Net Earnings (Loss) Attributable to Non-Controlling Interest
    #   Row 35: Net Income Attributable to Equity Holders
    #   Row 36: Net Profit Margin (%)
    #   Row 37: Basic Weighted Average Shares (M)
    #   Row 38: Diluted Weighted Average Shares (M)
    #   Row 39: Diluted EPS (C$/sh)
    #   Row 40: Basic EPS (C$/sh)
    #   Row 42: Section Header: NON-IFRS / PROPORTIONAL EBITDA & ADJUSTED EARNINGS MEMO (EXPLICITLY SEPARATED FROM IFRS)
    #   Row 43: Core Consolidated EBITDA (IFRS EBIT + D&A, SBC Expensed)
    #   Row 44: Core Consolidated EBITDA Margin (%)
    #   Row 45: Memo: Share-Based Compensation Expense (Included Above in Admin)
    #   Row 46: Cameco 49% Share of Westinghouse Adjusted EBITDA (Equity-Method)
    #   Row 47: Cameco 40% Share of JV Inkai Adjusted EBITDA (Equity-Method)
    #   Row 48: Proportional Adjusted EBITDA (Core EBITDA + SBC + 49% WEC + 40% Inkai)
    #   Row 49: Adjusted Net Earnings (Non-IFRS, C$M)
    #   Row 50: Adjusted Diluted EPS (Non-IFRS, C$/sh)

    # Fix Scenarios!67..72 formulas to match these exact rows!
    ws_scen["B68"] = "='Income Statement'!E43"
    ws_scen["C68"] = "='Income Statement'!G43"
    ws_scen["D68"] = "='Income Statement'!H43"
    ws_scen["E68"] = "='Income Statement'!I43"
    ws_scen["F68"] = "='Income Statement'!J43"
    ws_scen["G68"] = "='Income Statement'!K43"
    ws_scen["B69"] = "='Income Statement'!E48"
    ws_scen["C69"] = "='Income Statement'!G48"
    ws_scen["D69"] = "='Income Statement'!H48"
    ws_scen["E69"] = "='Income Statement'!I48"
    ws_scen["F69"] = "='Income Statement'!J48"
    ws_scen["G69"] = "='Income Statement'!K48"

    set_label(ws_is, 24, "Finance Costs (Interest, Accretion & Facility Fees)")
    set_label(ws_is, 25, "Finance Income")
    set_label(ws_is, 26, "Share of Earnings / (Loss) from Equity-Accounted Investees")
    set_label(ws_is, 27, "Gains / (Losses) on Derivatives")
    set_label(ws_is, 28, "Foreign Exchange Gains / (Losses)")
    set_label(ws_is, 29, "Other Income / (Expense)")
    set_label(ws_is, 30, "Pre-Tax Income (EBT)", bold=True, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 31, "Income Tax Expense")
    set_label(ws_is, 32, "Effective Tax Rate (%)", italic=True)
    set_label(ws_is, 33, "Net Earnings (Consolidated)", bold=True)
    set_label(ws_is, 34, "Less: Net Loss / (Earnings) Attributable to NCI")
    set_label(ws_is, 35, "Net Income Attributable to Equity Holders", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_label(ws_is, 36, "Net Margin (%)", italic=True)
    set_label(ws_is, 37, "Basic Weighted Average Shares (M)")
    set_label(ws_is, 38, "Diluted Weighted Average Shares (M)")
    set_label(ws_is, 39, "Diluted EPS (C$/sh)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_is, 40, "Basic EPS (C$/sh)", italic=True)

    # Historicals for Rows 24..40
    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, is_h["fin_c"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Finance costs")
        set_cell(ws_is, 25, col, is_h["fin_i"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Finance income")
        set_cell(ws_is, 26, col, is_h["eqinc"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Share of earnings (loss) in WEC + JV Inkai")
        set_cell(ws_is, 27, col, is_h["deriv"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Derivative mark-to-market")
        set_cell(ws_is, 28, col, is_h["fxgl"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS FX gains/(losses)")
        set_cell(ws_is, 29, col, is_h["othi"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Other income (incl. C$25.7M Q3 26 CLJV bargain gain)")
        set_cell(ws_is, 30, col, f"={cl}21+SUM({cl}24:{cl}29)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 31, col, is_h["tax"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Income tax expense")
        set_cell(ws_is, 32, col, f"=IF({cl}30>0,{cl}31/{cl}30,0)", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, 33, col, f"={cl}30-{cl}31", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 34, col, is_h["nci"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS NCI")
        set_cell(ws_is, 35, col, f"={cl}33-{cl}34", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_is, 36, col, f"={cl}35/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, 37, col, is_h["sh_b"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="IFRS Basic weighted avg shares (M)")
        set_cell(ws_is, 38, col, is_h["sh_d"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="IFRS Diluted weighted avg shares (M)")
        set_cell(ws_is, 39, col, f"={cl}35/{cl}38", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
        set_cell(ws_is, 40, col, f"={cl}35/{cl}37", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_PS)

    # Projections for Rows 24..40 (FY2026E..FY2030E)
    # Finance costs = -(Beg Debt * 5.0% + C$65M accretion & LC facility fees) -> avoids circularity!
    # Finance income = Beg Cash * 3.0%
    # Equity-accounted earnings = linked live from 'Westinghouse & Inkai' (net earnings after D&A/interest/tax for 49% WEC + 40% Inkai!)
    deriv_p = [-120.0, 0.0, 0.0, 0.0, 0.0]  # 9M 2026 actual derivative loss; 0 normalized forward
    fxgl_p = [32.0, 0.0, 0.0, 0.0, 0.0]     # 9M 2026 actual FX gain; 0 normalized forward
    othi_p = [26.8, 1.5, 1.5, 1.5, 1.5]     # 9M 2026 actual incl. C$25.7M bargain purchase gain
    sh_b_p = [435.53, 435.60, 435.70, 435.80, 435.90]
    sh_d_p = [435.60, 435.67, 435.77, 435.87, 435.97]
    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_bs_col = "E" if col == 7 else get_column_letter(col - 1)  # FY26E begins from YE2025 BS (Col E)!
        wec_col = get_column_letter(4 + idx_c)  # On Westinghouse & Inkai: D=FY26E, E=FY27E, F=FY28E, G=FY29E, H=FY30E
        set_cell(ws_is, 24, col, f"=-('Balance Sheet'!{prev_bs_col}27*0.0494+68.0)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 25, col, f"='Balance Sheet'!{prev_bs_col}8*0.030", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 26, col, f"='Westinghouse & Inkai'!{wec_col}30", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 27, col, deriv_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M26 actual MTM; 0 forward [ASSUMPTION]")
        set_cell(ws_is, 28, col, fxgl_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M26 actual FX; 0 forward [ASSUMPTION]")
        set_cell(ws_is, 29, col, othi_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M26 bargain gain; normalized forward [ASSUMPTION]")
        set_cell(ws_is, 30, col, f"={cl}21+SUM({cl}24:{cl}29)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        # Tax applied to consolidated pre-tax excl. equity-accounted investees (which are already after-tax!) at 25.0% statutory Canadian rate
        set_cell(ws_is, 31, col, f"=MAX(0,({cl}30-{cl}26)*0.25)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 32, col, f"=IF({cl}30>0,{cl}31/{cl}30,0)", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, 33, col, f"={cl}30-{cl}31", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 34, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Negligible NCI [ASSUMPTION]")
        set_cell(ws_is, 35, col, f"={cl}33-{cl}34", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_is, 36, col, f"={cl}35/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, 37, col, sh_b_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="Minimal dilution; excludes unexercised Nov 2026 ATM [ASSUMPTION]")
        set_cell(ws_is, 38, col, sh_d_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="Diluted shares ex-ATM [ASSUMPTION]")
        set_cell(ws_is, 39, col, f"={cl}35/{cl}38", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
        set_cell(ws_is, 40, col, f"={cl}35/{cl}37", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_PS)

    # Non-IFRS / Proportional EBITDA Memo Section (Rows 42..50)
    style_section(ws_is, 42, 11, "NON-IFRS & PROPORTIONAL EBITDA MEMO (EXPLICITLY RECONCILED — SEPARATE FROM STATUTORY IFRS)")
    set_label(ws_is, 43, "Core Consolidated EBITDA (IFRS EBIT + D&A, SBC Expensed)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_is, 44, "Core Consolidated EBITDA Margin (%)", italic=True)
    set_label(ws_is, 45, "Memo: Total Share-Based Compensation (Expensed in Admin)")
    set_label(ws_is, 46, "Memo: Cameco 49% Share of Westinghouse Adjusted EBITDA")
    set_label(ws_is, 47, "Memo: Cameco 40% Share of JV Inkai Adjusted EBITDA")
    set_label(ws_is, 48, "Proportional Adjusted EBITDA (Core + SBC + 49% WEC + 40% Inkai)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    set_label(ws_is, 49, "Adjusted Net Earnings (Non-IFRS, excl. MTM/FX/Bargain Gain)")
    set_label(ws_is, 50, "Adjusted Diluted EPS (Non-IFRS, C$/sh)", bold=True)

    sbc_h = [31.2, 67.4, 48.9, 86.6, 80.0]     # Total cash-settled + equity-settled SBC expensed in Admin
    wec_eb_h = [0.0, 50.0, 483.0, 780.0, 638.0]  # Cameco 49% WEC Adj EBITDA: FY25=780, 9M26=427, 9M25=569 -> LTM=638
    ink_eb_h = [110.0, 185.0, 279.0, 236.0, 240.0]
    ane_h = [135.0, 383.0, 292.0, 627.0, 496.0]  # Reported ANE: FY23=383, FY24=292, FY25=627, LTM=627+279-410=496
    sbc_p = [76.0, 78.0, 80.0, 82.0, 85.0]

    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, 43, col, f"={cl}21+{cl}9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 44, col, f"={cl}43/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, 45, col, sbc_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Source: Form 40-F Note 23 & Q3 2026 Note 18 (Cash + Equity SBC)")
        set_cell(ws_is, 46, col, wec_eb_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Source: FY2025 MD&A & Q3 2026 MD&A Non-IFRS tables")
        set_cell(ws_is, 47, col, ink_eb_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Source: FY2025 MD&A & Q3 2026 MD&A Non-IFRS tables")
        set_cell(ws_is, 48, col, f"={cl}43+{cl}45+{cl}46+{cl}47", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 49, col, ane_h[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Source: FY2025 MD&A & Q3 2026 MD&A Non-IFRS ANE")
        set_cell(ws_is, 50, col, f"={cl}49/{cl}38", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)

    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = get_column_letter(2 + idx_c)
        set_cell(ws_is, 43, col, f"={cl}21+{cl}9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 44, col, f"={cl}43/{cl}6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, 45, col, sbc_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Projected cash + equity SBC [ASSUMPTION]")
        set_cell(ws_is, 46, col, f"=Scenarios!{sc_c}{ACTIVE_DRV_START+8}", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 47, col, f"=Scenarios!{sc_c}{ACTIVE_DRV_START+9}", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 48, col, f"={cl}43+{cl}45+{cl}46+{cl}47", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        # Adjusted Net Earnings removes unrealized deriv/FX/bargain purchase & adds back WEC PPA amortization (~C$115M/yr)
        set_cell(ws_is, 49, col, f"={cl}35-({cl}27+{cl}28+IF({cl}29>5,{cl}29-1.5,0))*0.75+{cl}45*0.75+115.0", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 50, col, f"={cl}49/{cl}38", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)

    set_col_widths(ws_is, {1: 48, **{c: 13 for c in range(2, 12)}})
    configure_print(ws_is, landscape=True)

    # ==========================================================================
    # TAB 6: BALANCE SHEET (Full IFRS BS with Zero-Plug Balance Check = 0.00)
    # (Build BS structure & rows cleanly so CF & BS reference each other with ZERO circularity!)
    # ==========================================================================
    style_banner(ws_bs, 1, 11, "CAMECO CORPORATION — CONSOLIDATED BALANCE SHEET (IFRS, C$ MILLIONS)",
                 "Audited FY2022A–FY2025A, Unaudited Q3 2026A (Sep 30, 2026), & Live-Linked FY2026E–FY2030E | Balance Check = 0.00 Every Period")
    style_draft_bar(ws_bs, 3, 11)
    bs_headers = PERIOD_HEADERS[:5] + ["Q3 2026A"] + PERIOD_HEADERS[6:]
    style_col_headers(ws_bs, 4, bs_headers)

    # Historical BS exact to the thousand from FY2023/FY2025 Form 40-F & Q3 2026 Form 6-K (C$M)
    bs_h = {
        "cash":    [1143.674, 566.809,  600.462,  1114.860, 859.820],
        "stinv":   [1138.174, 0.000,    0.000,    99.603,   0.000],
        "ar":      [183.944,  422.333,  346.800,  360.312,  305.064],
        "inv":     [664.698,  692.261,  826.863,  843.989,  828.516],
        "prep":    [191.146,  160.487,  149.062,  220.451,  282.070],  # Supplies/prepaid + curr tax + curr portion LT recv
        "ppe":     [3473.490, 3368.772, 3286.515, 3325.077, 3595.789],
        "intang":  [47.117,   43.577,   39.822,   36.162,   33.834],
        "eqinv":   [210.972,  3173.185, 3218.456, 2987.126, 2959.597],
        "dta":     [984.071,  892.860,  843.131,  666.457,  595.934],
        "othnca":  [595.507,  613.773,  595.896,  647.245,  916.962],  # LT receivables (incl. CRA cash deposits), investments & other
        # Liabilities
        "ap":      [374.714,  577.550,  619.035,  871.355,  563.140],
        "curr_d":  [0.000,    499.821,  285.707,  0.000,    0.000],
        "othcl":   [186.127,  111.733,  281.019,  198.831,  330.225],  # Curr tax + curr other liab + curr provisions
        "lt_d":    [997.000,  1284.353, 995.583,  996.348,  996.952],
        "prov":    [1022.725, 1022.871, 997.833,  953.415,  914.801],  # Reclamation provisions
        "othncl":  [216.162,  343.420,  363.497,  377.955,  338.592],  # Other LT liabilities (product loans, deferred sales, pensions)
        # Equity
        "shcap":   [2880.336, 2914.165, 2935.367, 2938.235, 2939.763],
        "csurp":   [224.687,  215.679,  210.784,  211.412,  193.859],
        "re":      [2696.379, 2979.743, 3099.264, 3608.778, 3807.460],
        "aoci":    [34.652,   -15.282,  118.892,  144.938,  292.763],
        "nci":     [0.011,    0.004,    0.026,    0.015,    0.031],
    }

    style_section(ws_bs, 5, 11, "ASSETS")
    # Row Map for Balance Sheet (LOCKED):
    # 6: Current Assets subheader? No, start lines directly at 6:
    # 6: Cash and Cash Equivalents (ties to CF!37)
    # 7: Short-Term Investments
    # 8: Total Cash & Short-Term Investments (=6+7)
    # 9: Accounts Receivable
    # 10: Inventories
    # 11: Supplies, Prepaids & Other Current Assets
    # 12: Total Current Assets (=8+9+10+11)
    # 14: Property, Plant and Equipment (Net)
    # 15: Intangible Assets
    # 16: Investment in Equity-Accounted Investees (49% WEC + 40% JV Inkai)
    # 17: Deferred Tax Assets
    # 18: Long-Term Receivables, Investments & Other (incl. CRA deposits)
    # 19: Total Non-Current Assets (=SUM(14:18))
    # 20: Total Assets (=12+19)
    # 22: LIABILITIES & SHAREHOLDERS' EQUITY banner
    # 23: Accounts Payable and Accrued Liabilities
    # 24: Current Portion of Long-Term Debt
    # 25: Other Current Liabilities & Provisions
    # 26: Total Current Liabilities (=SUM(23:25))
    # 27: Long-Term Debt (Debentures)
    # 28: Non-Current Provisions (Decommissioning & Reclamation)
    # 29: Other Non-Current Liabilities (Product Loans, Deferred Sales, Pensions)
    # 30: Total Non-Current Liabilities (=SUM(27:29))
    # 31: Total Liabilities (=26+30)
    # 32: Memo: Total Gross Debt (=24+27)
    # 34: Share Capital
    # 35: Contributed Surplus
    # 36: Retained Earnings
    # 37: Other Components of Equity (AOCI)
    # 38: Total Equity Attributable to Owners of Parent (=SUM(34:37))
    # 39: Non-Controlling Interest (NCI)
    # 40: Total Shareholders' Equity (=38+39)
    # 41: Total Liabilities & Shareholders' Equity (=31+40)
    # 42: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # 44: WORKING CAPITAL & EFFICIENCY DRIVERS

    # Fix IS row 24 & 25 BS links to match Locked BS Rows (Row 8 = Total Cash & ST Inv, Row 32 = Total Gross Debt)!
    for idx_c, col in enumerate(PROJ_COLS):
        prev_bs_col = "E" if col == 7 else get_column_letter(col - 1)
        ws_is.cell(row=24, column=col, value=f"=-('Balance Sheet'!{prev_bs_col}32*0.0494+68.0)")
        ws_is.cell(row=25, column=col, value=f"='Balance Sheet'!{prev_bs_col}8*0.030")

    bs_labels = [
        (6, "Cash and Cash Equivalents", False, None),
        (7, "Short-Term Investments", False, None),
        (8, "Total Cash & Short-Term Investments", True, FILL_SUBTOTAL),
        (9, "Accounts Receivable", False, None),
        (10, "Inventories", False, None),
        (11, "Supplies, Prepaids & Other Current Assets", False, None),
        (12, "Total Current Assets", True, FILL_SUBTOTAL),
        (14, "Property, Plant and Equipment (Net)", False, None),
        (15, "Intangible Assets", False, None),
        (16, "Investment in Equity-Accounted Investees (WEC + JV Inkai)", False, None),
        (17, "Deferred Tax Assets", False, None),
        (18, "Long-Term Receivables, Investments & Other", False, None),
        (19, "Total Non-Current Assets", True, FILL_SUBTOTAL),
        (20, "Total Assets", True, FILL_HIGHLIGHT),
        (23, "Accounts Payable and Accrued Liabilities", False, None),
        (24, "Current Portion of Long-Term Debt", False, None),
        (25, "Other Current Liabilities & Current Provisions", False, None),
        (26, "Total Current Liabilities", True, FILL_SUBTOTAL),
        (27, "Long-Term Debt (Unsecured Debentures)", False, None),
        (28, "Non-Current Provisions (Decommissioning & Reclamation)", False, None),
        (29, "Other Non-Current Liabilities", False, None),
        (30, "Total Non-Current Liabilities", True, FILL_SUBTOTAL),
        (31, "Total Liabilities", True, FILL_SUBTOTAL),
        (32, "Memo: Total Gross Debt", True, None),
        (34, "Share Capital", False, None),
        (35, "Contributed Surplus", False, None),
        (36, "Retained Earnings", False, None),
        (37, "Other Components of Equity (AOCI)", False, None),
        (38, "Shareholders' Equity Attributable to Equity Holders", True, FILL_SUBTOTAL),
        (39, "Non-Controlling Interest (NCI)", False, None),
        (40, "Total Shareholders' Equity", True, FILL_SUBTOTAL),
        (41, "Total Liabilities and Shareholders' Equity", True, FILL_HIGHLIGHT),
        (42, "Balance Check (Total Assets - Total L&E = 0.00)", True, FILL_HIGHLIGHT),
    ]
    style_section(ws_bs, 22, 11, "LIABILITIES & SHAREHOLDERS' EQUITY")
    for r, lbl, bld, fl in bs_labels:
        brd = BORDER_TOTAL if r in (20, 41) else (BORDER_SUBTOTAL if bld else BORDER_CELL)
        set_label(ws_bs, r, lbl, bold=bld, fill=fl, border=brd)

    # Populate Historical BS (Cols B..F: 2022A, 2023A, 2024A, 2025A, Q3 2026A)
    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, bs_h["cash"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Cash & cash equivalents")
        set_cell(ws_bs, 7, col, bs_h["stinv"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Short-term investments")
        set_cell(ws_bs, 8, col, f"={cl}6+{cl}7", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 9, col, bs_h["ar"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Accounts receivable")
        set_cell(ws_bs, 10, col, bs_h["inv"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Inventories")
        set_cell(ws_bs, 11, col, bs_h["prep"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Supplies/prepaids & other current")
        set_cell(ws_bs, 12, col, f"={cl}8+SUM({cl}9:{cl}11)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

        set_cell(ws_bs, 14, col, bs_h["ppe"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Property, plant & equipment")
        set_cell(ws_bs, 15, col, bs_h["intang"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Intangible assets")
        set_cell(ws_bs, 16, col, bs_h["eqinv"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Investment in WEC (49%) & JV Inkai (40%)")
        set_cell(ws_bs, 17, col, bs_h["dta"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Deferred tax assets")
        set_cell(ws_bs, 18, col, bs_h["othnca"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Long-term receivables (incl. CRA cash) & other")
        set_cell(ws_bs, 19, col, f"=SUM({cl}14:{cl}18)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 20, col, f"={cl}12+{cl}19", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

        set_cell(ws_bs, 23, col, bs_h["ap"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Accounts payable & accrued")
        set_cell(ws_bs, 24, col, bs_h["curr_d"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Current portion of LT debt")
        set_cell(ws_bs, 25, col, bs_h["othcl"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Other current liab & provisions")
        set_cell(ws_bs, 26, col, f"=SUM({cl}23:{cl}25)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 27, col, bs_h["lt_d"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Long-term debentures")
        set_cell(ws_bs, 28, col, bs_h["prov"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Reclamation provisions")
        set_cell(ws_bs, 29, col, bs_h["othncl"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Other LT liabilities")
        set_cell(ws_bs, 30, col, f"=SUM({cl}27:{cl}29)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"={cl}26+{cl}30", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}24+{cl}27", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

        set_cell(ws_bs, 34, col, bs_h["shcap"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Share capital")
        set_cell(ws_bs, 35, col, bs_h["csurp"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Contributed surplus")
        set_cell(ws_bs, 36, col, bs_h["re"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Retained earnings")
        set_cell(ws_bs, 37, col, bs_h["aoci"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Other components of equity")
        set_cell(ws_bs, 38, col, f"=SUM({cl}34:{cl}37)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 39, col, bs_h["nci"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Non-controlling interest")
        set_cell(ws_bs, 40, col, f"={cl}38+{cl}39", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 41, col, f"={cl}31+{cl}40", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 42, col, f"=ROUND({cl}20-{cl}41,4)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_DEC2)

    # Working Capital Efficiency Drivers on BS (Rows 44..49)
    style_section(ws_bs, 44, 11, "WORKING CAPITAL DRIVERS (DSO / DIO / DPO)")
    set_label(ws_bs, 45, "Accounts Receivable Days (DSO)")
    set_label(ws_bs, 46, "Inventory Days (DIO, on Cost of Sales)")
    set_label(ws_bs, 47, "Supplies & Prepaids (% of Revenue)")
    set_label(ws_bs, 48, "Accounts Payable Days (DPO, on Cost of Sales)")
    set_label(ws_bs, 49, "Other Current Liabilities (% of Revenue)")
    set_label(ws_bs, 50, "Net Working Capital (Core Operating, C$M)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_bs, 51, "Change in Net Working Capital (C$M)", italic=True)

    for col in HIST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, 45, col, f"={cl}9/'Income Statement'!{cl}6*365", font=FONT_FORMULA, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 46, col, f"={cl}10/'Income Statement'!{cl}10*365", font=FONT_FORMULA, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 47, col, f"={cl}11/'Income Statement'!{cl}6", font=FONT_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_bs, 48, col, f"={cl}23/'Income Statement'!{cl}10*365", font=FONT_FORMULA, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 49, col, f"={cl}25/'Income Statement'!{cl}6", font=FONT_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_bs, 50, col, f"=({cl}9+{cl}10+{cl}11)-({cl}23+{cl}25)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
        if col > 2:
            pc = get_column_letter(col - 1)
            set_cell(ws_bs, 51, col, f"={cl}50-{pc}50", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_M)

    dso_p = [38.0, 37.5, 37.0, 36.5, 36.0]
    dio_p = [125.0, 122.0, 118.0, 115.0, 112.0]
    prep_p = [0.068, 0.065, 0.063, 0.060, 0.058]
    dpo_p = [118.0, 116.0, 114.0, 112.0, 110.0]
    ocl_p = [0.062, 0.060, 0.058, 0.056, 0.055]

    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_c = "E" if col == 7 else get_column_letter(col - 1)  # FY26E rolls forward from YE2025A (Col E)!
        set_cell(ws_bs, 45, col, dso_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DAYS, comment="DSO normalizing near 36-38 days [ASSUMPTION]")
        set_cell(ws_bs, 46, col, dio_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DAYS, comment="DIO improving as production ramps [ASSUMPTION]")
        set_cell(ws_bs, 47, col, prep_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Supplies/prepaids % of rev [ASSUMPTION]")
        set_cell(ws_bs, 48, col, dpo_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DAYS, comment="DPO consistent with FY25 actual [ASSUMPTION]")
        set_cell(ws_bs, 49, col, ocl_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Other current liab % rev [ASSUMPTION]")

        # Cash ties 100% live to Cash Flow Statement Ending Cash (Row 36)!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}36", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 7, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="ST investments liquidated in 9M26 (C$99.6M) [ASSUMPTION]")
        set_cell(ws_bs, 8, col, f"={cl}6+{cl}7", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}6*{cl}45/365", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}10*{cl}46/365", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 11, col, f"='Income Statement'!{cl}6*{cl}47", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 12, col, f"={cl}8+SUM({cl}9:{cl}11)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

        # PP&E roll-forward: Prior PP&E + CapEx + Acquisitions (Q3 26 CLJV C$113.2M + C$25.7M bargain gain -> modeled cleanly via CF!) - D&A
        # Exact zero-plug identity: PP&E(t) = PP&E(t-1) - CF_CapEx(t) - CF_Acq(t) - IS_DA(t) + (25.7 in FY26E if bargain gain? Keep clean: Acq C$113.2M added to PP&E; C$25.7M non-cash bargain purchase offset in CF Other Non-Cash!)
        set_cell(ws_bs, 14, col, f"={prev_c}14-'Cash Flow Statement'!{cl}21-'Cash Flow Statement'!{cl}22-'Income Statement'!{cl}9", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 15, col, f"={prev_c}15", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Equity-Accounted Investees roll-forward: Prior + Share of Equity Earnings - Equity Dividends Received!
        set_cell(ws_bs, 16, col, f"={prev_c}16+'Income Statement'!{cl}26-'Cash Flow Statement'!{cl}12", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # DTA drawdown smoothly matching Deferred Tax on CF (Row 11): DTA(t) = DTA(t-1) - CF_DeferredTax(t)
        set_cell(ws_bs, 17, col, f"={prev_c}17-'Cash Flow Statement'!{cl}11", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 18, col, f"={prev_c}18", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 19, col, f"=SUM({cl}14:{cl}18)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 20, col, f"={cl}12+{cl}19", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}10*{cl}48/365", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 24, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Series H C$400M due Oct 2027 refinanced into LT debt [ASSUMPTION]")
        set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}6*{cl}49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 26, col, f"=SUM({cl}23:{cl}25)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        # LT Debt roll-forward: Prior LT Debt + Debt Issued (CF 30) + Debt Repaid (CF 31)
        set_cell(ws_bs, 27, col, f"={prev_c}27+'Cash Flow Statement'!{cl}30+'Cash Flow Statement'!{cl}31", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 28, col, f"={prev_c}28", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 29, col, f"={prev_c}29", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 30, col, f"=SUM({cl}27:{cl}29)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"={cl}26+{cl}30", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}24+{cl}27", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

        set_cell(ws_bs, 34, col, f"={prev_c}34+'Cash Flow Statement'!{cl}33", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 35, col, f"={prev_c}35+'Cash Flow Statement'!{cl}9", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 36, col, f"={prev_c}36+'Income Statement'!{cl}35+'Cash Flow Statement'!{cl}32", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 37, col, f"={prev_c}37", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 38, col, f"=SUM({cl}34:{cl}37)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 39, col, f"={prev_c}39+'Income Statement'!{cl}34", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 40, col, f"={cl}38+{cl}39", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 41, col, f"={cl}31+{cl}40", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 42, col, f"=ROUND({cl}20-{cl}41,4)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_DEC2)

        set_cell(ws_bs, 50, col, f"=({cl}9+{cl}10+{cl}11)-({cl}23+{cl}25)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 51, col, f"={cl}50-{prev_c}50", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_M)

    set_col_widths(ws_bs, {1: 48, **{c: 13 for c in range(2, 12)}})
    configure_print(ws_bs, landscape=True)

    # ==========================================================================
    # TAB 5: CASH FLOW STATEMENT (100% Tied to IS & BS — Zero-Plug Identity!)
    # ==========================================================================
    style_banner(ws_cf, 1, 11, "CAMECO CORPORATION — CONSOLIDATED CASH FLOW STATEMENT (IFRS, C$ MILLIONS)",
                 "Audited FY2022A–FY2025A, LTM Q3 2026A & Live-Linked FY2026E–FY2030E | Ending Cash Ties Directly to Balance Sheet")
    style_draft_bar(ws_cf, 3, 11)
    style_col_headers(ws_cf, 4, PERIOD_HEADERS)

    # Historical CF exact from Form 40-F & Q3 2026 6-K (C$M)
    # LTM Q3 26A = FY25 + 9M26 - 9M25
    #   CFO: 1408.43 + 112.04 - 731.11 = 789.37
    #   CapEx: -333.03 + (-321.51) - (-223.89) = -430.64
    #   Acq: 0 + (-113.20) - 0 = -113.20
    #   ST Inv: -99.60 + 99.60 - 0 = 0.00
    #   CFI: -433.52 + (-334.92) - (-224.92) = -543.52
    #   CFF: -442.93 + (-30.91) - (-317.36) = -156.48
    #   Divs from Eq Inv: 117.70, 113.64, 185.45, 446.75, LTM=446.75+246.06-206.72=486.09
    cf_h = {
        "ni":     [89.26,   360.82,  171.84,  589.54,  397.73],
        "da":     [177.38,  220.32,  280.70,  293.09,  290.35],
        "sbc_eq": [3.32,    3.69,    6.78,    9.66,    11.54],   # Equity-settled SBC added back in CF
        "eq_adj": [-93.99,  -154.46, 10.84,   -216.39, -144.68], # -Share of equity earnings
        "dtax":   [-10.00,  55.00,   46.39,   97.51,   16.58],   # Deferred tax / tax timing
        "eq_div": [117.70,  113.64,  185.45,  446.75,  486.09],  # Dividends received from WEC & JV Inkai
        "nwc":    [-119.43, -65.90,  -52.23,  208.52,  -112.11], # Change in NWC & other operating items
        "oth_op": [140.37,  155.02,  255.52,  -20.25,  -156.13], # Non-cash deriv/FX/interest/other adjustments to hit exact audited CFO
        "capex":  [-143.45, -153.63, -211.64, -333.03, -430.64],
        "acq":    [-101.68, -3028.98, 0.00,   0.00,    -113.20], # 2023 WEC acquisition C$3.03B; Q3 26 CLJV 2.87% C$113.2M
        "stinv":  [-1044.47, 1136.69, 0.00,   -99.60,  0.00],
        "oth_i":  [-1.22,   1.07,    5.19,    -0.89,   0.32],
        "d_iss":  [0.00,    816.58,  497.02,  0.00,    0.00],
        "d_rep":  [0.00,    0.00,    -1041.59, -285.24, 0.00],
        "div_p":  [-51.90,  -52.08,  -69.64,  -104.48, -104.48],
        "sh_iss": [962.92,  27.54,   16.66,   2.17,    1.92],
        "oth_f":  [-41.76,  -43.23,  -90.87,  -55.38,  -53.92],  # Interest paid CFF + lease principal
        "fx_c":   [13.18,   31.04,   23.23,   -17.59,  -8.20],
        "beg_c":  [1247.45, 1143.67, 566.81,  600.46,  778.65],
    }

    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    # Row map (LOCKED):
    # 6: Net Earnings (Total)
    # 7: Depreciation & Amortization
    # 8: Share of (Earnings) / Loss from Equity-Accounted Investees (Non-Cash)
    # 9: Equity-Settled Share-Based Compensation (Ties to BS Contributed Surplus)
    # 10: Change in Non-Cash Working Capital (= -ΔNWC from BS!51)
    # 11: Deferred Taxes (DTA Drawdown — Ties to BS!17)
    # 12: Dividends Received from Equity-Accounted Investees (WEC & JV Inkai — Ties to BS!16)
    # 13: Other Operating Non-Cash & Interest/Tax Timing Items
    # 14: Net Cash Provided by Operating Activities (CFO)
    # 16: INVESTING ACTIVITIES
    # 17: Capital Expenditures (Additions to PP&E)  --> Wait: earlier BS!14 referenced CF!21 and CF!22! Let's align row numbers EXACTLY!
    # Let's place Investing section at Row 20:
    # 14: Net Cash Provided by Operating Activities (CFO)
    # 15: Memo: CFO ex-Equity Investee Dividends (Core Operating Cash Flow)
    # 17: Memo: Levered Free Cash Flow (CFO - CapEx)  --> wait, Scenarios!72 referenced CF!28! Let's put Levered FCF at Row 28!
    # Exact locked CF rows:
    #   6: Net Earnings (Total)
    #   7: Depreciation & Amortization
    #   8: Less: Share of Earnings from Equity-Accounted Investees
    #   9: Equity-Settled Share-Based Compensation
    #   10: Change in Non-Cash Working Capital
    #   11: Deferred Taxes (Change in DTA)
    #   12: Dividends Received from Equity-Accounted Investees
    #   13: Other Operating Items (Deriv/FX/Interest/Tax Timing)
    #   14: Net Cash Provided by Operations (CFO)
    #   16: Memo: Core CFO (Excl. Equity Investee Dividends)
    #   19: INVESTING ACTIVITIES banner
    #   21: Capital Expenditures (Additions to PP&E)
    #   22: Acquisitions (WEC 2023 / Cigar Lake +2.87% Q3 2026)
    #   23: Decrease / (Increase) in Short-Term Investments
    #   24: Other Investing Activities
    #   25: Net Cash Used in Investing Activities (CFI)
    #   27: FINANCING ACTIVITIES banner
    #   28: Memo: Consolidated Levered Free Cash Flow (CFO + CapEx)  <-- Put Memo at 26 & 28? Better: put Memo Levered FCF at 26, Financing Banner at 29, Debt Iss at 30, Debt Rep at 31, Div Paid at 32, Share Iss at 33, Other Fin at 34, CFF at 35, Beg Cash at 36? Wait: BS!6 linked CF!36 (Ending Cash) and BS!27 linked CF!30 & CF!31, BS!36 linked CF!32, BS!34 linked CF!33!
    # LET'S LOCK THOSE EXACT ROWS RIGHT NOW:
    #   21: Capital Expenditures (Additions to PP&E)
    #   22: Acquisitions
    #   23: Short-Term Investments Net Proceeds / (Purchases)
    #   24: Other Investing Activities
    #   25: Net Cash Used in Investing Activities (CFI)
    #   27: Consolidated Levered Free Cash Flow (CFO + CapEx) -> put at Row 28 (and Scenarios!72 already points to CF!28!!)
    #   29: FINANCING ACTIVITIES banner
    #   30: Debt Issuance
    #   31: Debt Repayment
    #   32: Common Dividends Paid
    #   33: Share Issuance / Option Proceeds
    #   34: Other Financing Activities (Interest Paid CFF / Leases)
    #   35: Net Cash Provided by / (Used in) Financing Activities (CFF)
    #   36: Ending Cash & Cash Equivalents (=Beg Cash + CFO + CFI + CFF + FX) -> wait, put Beg/Change/FX/End at 37-40 and update BS!6 to CF!40! Much cleaner!

    for col in PROJ_COLS:
        cl = get_column_letter(col)
        ws_bs.cell(row=6, column=col, value=f"='Cash Flow Statement'!{cl}40")

    cf_labels = [
        (6, "Net Earnings (Total Consolidated)", False, None),
        (7, "Depreciation & Amortization", False, None),
        (8, "Less: Share of Earnings from Equity-Accounted Investees", False, None),
        (9, "Equity-Settled Share-Based Compensation", False, None),
        (10, "Change in Non-Cash Working Capital", False, None),
        (11, "Deferred Taxes (Change in DTA)", False, None),
        (12, "Dividends Received from Equity-Accounted Investees", False, None),
        (13, "Other Operating Items (Derivatives/FX/Interest/Tax Timing)", False, None),
        (14, "Net Cash Provided by Operations (CFO)", True, FILL_SUBTOTAL),
        (15, "Memo: Core CFO (Excl. Equity Investee Dividends)", False, None),
        (21, "Capital Expenditures (Additions to PP&E)", False, None),
        (22, "Acquisitions (WEC 2023 / CLJV +2.87% Q3 2026)", False, None),
        (23, "Proceeds from / (Purchase of) Short-Term Investments", False, None),
        (24, "Other Investing Activities", False, None),
        (25, "Net Cash Used in Investing Activities (CFI)", True, FILL_SUBTOTAL),
        (28, "Consolidated Levered Free Cash Flow (CFO - CapEx)", True, FILL_HIGHLIGHT),
        (30, "Issuance of Long-Term Debt", False, None),
        (31, "Repayment of Long-Term Debt", False, None),
        (32, "Dividends Paid to Shareholders", False, None),
        (33, "Proceeds from Share Issuance / Options", False, None),
        (34, "Other Financing Activities (Interest Paid CFF / Leases)", False, None),
        (35, "Net Cash Provided by / (Used in) Financing (CFF)", True, FILL_SUBTOTAL),
        (37, "Beginning Cash & Cash Equivalents", False, None),
        (38, "Net Change in Cash & Cash Equivalents", True, None),
        (39, "FX Effect on Foreign Currency Cash Balances", False, None),
        (40, "Ending Cash & Cash Equivalents", True, FILL_HIGHLIGHT),
    ]
    style_section(ws_cf, 19, 11, "INVESTING ACTIVITIES")
    style_section(ws_cf, 27, 11, "FREE CASH FLOW SUMMARY")
    style_section(ws_cf, 29, 11, "FINANCING ACTIVITIES")
    style_section(ws_cf, 36, 11, "CASH ROLL-FORWARD (TIES TO BALANCE SHEET)")

    for r, lbl, bld, fl in cf_labels:
        brd = BORDER_TOTAL if r == 40 else (BORDER_SUBTOTAL if bld else BORDER_CELL)
        set_label(ws_cf, r, lbl, bold=bld, fill=fl, border=brd)

    # Historical CF (Cols B..F)
    for idx_c, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}33", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}9", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 8, col, f"=-'Income Statement'!{cl}26", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 9, col, cf_h["sbc_eq"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Equity-settled SBC")
        set_cell(ws_cf, 10, col, cf_h["nwc"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Working capital & other operating items")
        set_cell(ws_cf, 11, col, cf_h["dtax"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Deferred tax adjustment")
        set_cell(ws_cf, 12, col, cf_h["eq_div"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Dividends received from WEC & JV Inkai")
        set_cell(ws_cf, 13, col, cf_h["oth_op"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Other non-cash deriv/FX/interest/tax timing")
        set_cell(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, col, f"={cl}14-{cl}12", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_M)

        set_cell(ws_cf, 21, col, cf_h["capex"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Additions to PP&E")
        set_cell(ws_cf, 22, col, cf_h["acq"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Acquisitions")
        set_cell(ws_cf, 23, col, cf_h["stinv"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Short-term investments")
        set_cell(ws_cf, 24, col, cf_h["oth_i"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Other investing")
        set_cell(ws_cf, 25, col, f"=SUM({cl}21:{cl}24)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 28, col, f"={cl}14+{cl}21", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 30, col, cf_h["d_iss"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Debt issuance")
        set_cell(ws_cf, 31, col, cf_h["d_rep"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Debt repayment")
        set_cell(ws_cf, 32, col, cf_h["div_p"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Dividends paid")
        set_cell(ws_cf, 33, col, cf_h["sh_iss"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Share issuance")
        set_cell(ws_cf, 34, col, cf_h["oth_f"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="IFRS Interest paid CFF & leases")
        set_cell(ws_cf, 35, col, f"=SUM({cl}30:{cl}34)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 37, col, cf_h["beg_c"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Beginning cash")
        set_cell(ws_cf, 38, col, f"={cl}14+{cl}25+{cl}35", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 39, col, cf_h["fx_c"][idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FX effect on cash")
        set_cell(ws_cf, 40, col, f"={cl}37+{cl}38+{cl}39", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Projected CF (Cols G..K: FY2026E..FY2030E) — EVERY SINGLE ITEM TIES TO BS FOR EXACT 0.00 CHECK!
    sbc_eq_p = [12.0, 13.0, 14.0, 15.0, 16.0]
    dtax_p = [70.0, 50.0, 40.0, 30.0, 20.0]       # Gradual utilization of C$666M DTA
    acq_p = [-113.2, 0.0, 0.0, 0.0, 0.0]          # Actual Q3 2026 CLJV +2.871% acquisition C$113.2M
    stinv_p = [99.603, 0.0, 0.0, 0.0, 0.0]         # Actual 9M 2026 ST investment maturity C$99.603M (ties to BS!7 going 99.603 -> 0.000!)
    d_iss_p = [0.0, 400.0, 0.0, 0.0, 0.0]         # Refinance Series H C$400M in Oct 2027
    d_rep_p = [0.0, -400.0, 0.0, 0.0, 0.0]
    div_p = [-105.0, -118.0, -135.0, -155.0, -175.0]  # Progressive annual dividend (~C$0.24 -> C$0.40/sh)
    sh_iss_p = [1.5, 1.5, 1.5, 1.5, 1.5]

    for idx_c, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = get_column_letter(2 + idx_c)
        wec_c = get_column_letter(4 + idx_c)
        prev_bs_c = "E" if col == 7 else get_column_letter(col - 1)

        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}33", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}9", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 8, col, f"=-'Income Statement'!{cl}26", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 9, col, sbc_eq_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Equity-settled SBC [ASSUMPTION]")
        set_cell(ws_cf, 10, col, f"=-'Balance Sheet'!{cl}51", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 11, col, dtax_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="DTA utilization [ASSUMPTION]")
        # Dividends received from WEC & JV Inkai linked live from Westinghouse & Inkai tab (Row 31)!
        set_cell(ws_cf, 12, col, f"='Westinghouse & Inkai'!{wec_c}31", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 13, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Zero unmodeled non-cash items [ASSUMPTION]")
        set_cell(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, col, f"={cl}14-{cl}12", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_M)

        set_cell(ws_cf, 21, col, f"=-Scenarios!{sc_c}{ACTIVE_DRV_START+7}", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 22, col, acq_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Q3 2026 CLJV +2.87% acquisition C$113.2M actual")
        set_cell(ws_cf, 23, col, stinv_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M 2026 ST investment maturity C$99.6M actual")
        set_cell(ws_cf, 24, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Zero other investing [ASSUMPTION]")
        set_cell(ws_cf, 25, col, f"=SUM({cl}21:{cl}24)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 28, col, f"={cl}14+{cl}21", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 30, col, d_iss_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Series H Oct 2027 refinancing [ASSUMPTION]")
        set_cell(ws_cf, 31, col, d_rep_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Series H Oct 2027 maturity [ASSUMPTION]")
        set_cell(ws_cf, 32, col, div_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Progressive dividend C$0.24->C$0.40/sh [ASSUMPTION]")
        set_cell(ws_cf, 33, col, sh_iss_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Option exercise proceeds; excludes ATM [ASSUMPTION]")
        set_cell(ws_cf, 34, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Interest already deducted in Net Earnings [ASSUMPTION]")
        set_cell(ws_cf, 35, col, f"=SUM({cl}30:{cl}34)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 37, col, f"='Balance Sheet'!{prev_bs_c}6", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 38, col, f"={cl}14+{cl}25+{cl}35", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 39, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FX neutral cash forecast [ASSUMPTION]")
        set_cell(ws_cf, 40, col, f"={cl}37+{cl}38+{cl}39", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    set_col_widths(ws_cf, {1: 48, **{c: 13 for c in range(2, 12)}})
    configure_print(ws_cf, landscape=True)

    # ==========================================================================
    # TAB 7: WESTINGHOUSE & INKAI (49% WEC + 40% JV INKAI + 49% GLE SOTP MODULE)
    # ==========================================================================
    style_banner(ws_wec, 1, 9, "EQUITY-ACCOUNTED INVESTEES — 49% WESTINGHOUSE, 40% JV INKAI & 49% GLE (C$ MILLIONS)",
                 "Explicit Standalone Operating Trajectory, Non-Recourse JV Debt Bridge & Bear/Base/Bull Equity Fair Value (Zero Double-Counting with Core DCF)")
    style_draft_bar(ws_wec, 3, 9)
    wec_hdrs = ["Line Item (C$ Millions, unless noted)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Source"]
    style_col_headers(ws_wec, 4, wec_hdrs)

    # Section A: Westinghouse Electric Company (49% Cameco Share & 100% Basis) — Rows 5..18
    style_section(ws_wec, 5, 9, "A. WESTINGHOUSE ELECTRIC COMPANY (49% CAMECO EQUITY METHOD — BROOKFIELD 51%)")
    set_label(ws_wec, 6, "Westinghouse 100% Revenue (C$M)")
    set_label(ws_wec, 7, "Cameco 49% Share of Westinghouse Revenue (C$M)")
    set_label(ws_wec, 8, "Westinghouse 100% Adjusted EBITDA (C$M)")
    set_label(ws_wec, 9, "Cameco 49% Share of Westinghouse Adj. EBITDA (C$M)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_wec, 10, "Westinghouse Adjusted EBITDA Margin (%)", italic=True)
    set_label(ws_wec, 11, "Less: Cameco 49% D&A (incl. PPA Amortization)")
    set_label(ws_wec, 12, "Less: Cameco 49% Net Finance Costs")
    set_label(ws_wec, 13, "Less: Cameco 49% Non-Op / Restructuring / LTIP & Taxes")
    set_label(ws_wec, 14, "Cameco 49% Share of Westinghouse IFRS Net Earnings / (Loss)", bold=True)
    set_label(ws_wec, 15, "Cameco 49% Share of Westinghouse CapEx (C$M)")
    set_label(ws_wec, 16, "Cash Distributions Received by Cameco from WEC (C$M)")

    # Historical FY24A (Col B=2) & FY25A (Col C=3) exact from FY2025 Form 40-F Note 11 & MD&A!
    set_cell(ws_wec, 6, 2, 5903.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY2025 40-F Note 11 (100% WEC)")
    set_cell(ws_wec, 6, 3, 7056.4, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY2025 40-F Note 11 (incl. Dukovany)")
    set_cell(ws_wec, 7, 2, "=B6*0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 7, 3, "=C6*0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 9, 2, 483.0, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY2025 MD&A Non-IFRS")
    set_cell(ws_wec, 9, 3, 780.0, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY2025 MD&A Non-IFRS (incl. ~US$170M Dukovany)")
    set_cell(ws_wec, 8, 2, "=B9/0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 8, 3, "=C9/0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 10, 2, "=B9/B7", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_wec, 10, 3, "=C9/C7", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_wec, 11, 2, -356.9, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27 (49% WEC D&A)")
    set_cell(ws_wec, 11, 3, -383.2, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27")
    set_cell(ws_wec, 12, 2, -220.8, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27 (49% Net Finance)")
    set_cell(ws_wec, 12, 3, -210.5, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27")
    set_cell(ws_wec, 13, 2, -123.7, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="PPA inv/restructuring/tax")
    set_cell(ws_wec, 13, 3, -128.8, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Restructuring/other/tax")
    set_cell(ws_wec, 14, 2, "=B9+B11+B12+B13", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 14, 3, "=C9+C11+C12+C13", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 15, 2, 176.2, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27 (49% CapEx)")
    set_cell(ws_wec, 15, 3, 205.5, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27 (US$147M)")
    set_cell(ws_wec, 16, 2, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="No WEC dividend in 2024")
    set_cell(ws_wec, 16, 3, 240.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Est. WEC portion of C$446.7M FY25 equity divs")

    # Projected FY26E..FY30E (Cols D..H: 4..8)
    wec_margin_p = [0.165, 0.175, 0.185, 0.195, 0.200]
    wec_da_p = [-390.0, -395.0, -400.0, -405.0, -410.0]
    wec_fin_p = [-182.0, -175.0, -165.0, -155.0, -145.0]
    wec_oth_p = [-85.0, -65.0, -60.0, -60.0, -60.0]  # Restructuring/LTIP/taxes
    wec_capex_p = [252.0, 260.0, 265.0, 270.0, 275.0]  # FY26 guidance US$160-200M (~C$252M midpoint)
    wec_div_p = [120.0, 170.0, 220.0, 280.0, 340.0]

    for idx_c, col in enumerate(range(4, 9)):
        cl = get_column_letter(col)
        sc_c = get_column_letter(2 + idx_c)
        set_cell(ws_wec, 9, col, f"=Scenarios!{sc_c}{ACTIVE_DRV_START+8}", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 10, col, wec_margin_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="WEC Adj. EBITDA margin [ASSUMPTION]")
        set_cell(ws_wec, 7, col, f"={cl}9/{cl}10", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 6, col, f"={cl}7/0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 8, col, f"={cl}9/0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 11, col, wec_da_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Includes PPA intangible amort [ASSUMPTION]")
        set_cell(ws_wec, 12, col, wec_fin_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="49% share of WEC debt interest [ASSUMPTION]")
        set_cell(ws_wec, 13, col, wec_oth_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="49% LTIP/restructuring/tax [ASSUMPTION]")
        set_cell(ws_wec, 14, col, f"={cl}9+{cl}11+{cl}12+{cl}13", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 15, col, wec_capex_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY26 guidance US$160-200M [ASSUMPTION]")
        set_cell(ws_wec, 16, col, wec_div_p[idx_c], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="WEC cash distributions to Cameco [ASSUMPTION]")

    wec_notes = {
        6: "100% WEC IFRS revenue", 7: "49% Cameco share", 8: "100% WEC Adj. EBITDA",
        9: "FY26 guidance US$370-430M (C$565M mid)", 10: "Expanding on AP1000 & fuel mix",
        11: "PPA amortization ~C$230M/yr (non-cash)", 12: "Non-recourse US$3.5B TL due Jan 2031",
        14: "Flows into Cameco IFRS Eq. Earnings", 15: "FY26 guidance US$160-200M", 16: "Cash distributions (not in Core UFCF)"
    }
    for r_n, txt in wec_notes.items():
        set_cell(ws_wec, r_n, 9, txt, font=FONT_NOTE, align=ALIGN_L)

    # Section B: Westinghouse Non-Recourse Debt Bridge (As of Sep 30, 2026 — Q3 2026 Note 7) — Rows 18..23
    style_section(ws_wec, 18, 9, "B. WESTINGHOUSE NON-RECOURSE BALANCE SHEET BRIDGE (Q3 2026 FORM 6-K NOTE 7, C$M)")
    set_label(ws_wec, 19, "Westinghouse Total Gross Debt (Current C$49.2M + LT C$4,819.1M)")
    set_label(ws_wec, 20, "Less: Westinghouse Cash & Cash Equivalents")
    set_label(ws_wec, 21, "Westinghouse Net Debt (Non-Recourse to Cameco)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_wec, 22, "Westinghouse Non-Controlling Interest (NCI)")
    set_label(ws_wec, 23, "Cameco Carrying Value of Westinghouse on Balance Sheet (Sep 30, 2026)")

    set_cell(ws_wec, 19, 2, 4868.3, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Q3 2026 6-K Note 7 (100% basis)")
    set_cell(ws_wec, 19, 3, "=B19*0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 20, 2, 347.9, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Q3 2026 6-K Note 7 (100% basis)")
    set_cell(ws_wec, 20, 3, "=B20*0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 21, 2, "=B19-B20", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 21, 3, "=B21*0.49", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 22, 2, 28.3, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Q3 2026 6-K Note 7 (100% basis)")
    set_cell(ws_wec, 22, 3, "=B22*0.49", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 23, 3, 2613.2, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Q3 2026 6-K Note 7 carrying value")
    set_cell(ws_wec, 19, 4, "Col B = 100% WEC | Col C = Cameco 49% Pro-Rata Share", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 21, 4, "49% WEC Net Debt (C$2,215.0M) deducted cleanly in WEC Equity Valuation!", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 22, 4, "US Govt Partnership (Oct 2025): 20% share > US$17.5B cum. dist. if US$80B FID vests pre-2029", font=FONT_NOTE, align=ALIGN_L)

    # Section C: JV Inkai (40% Equity Method) & Combined Equity Earnings / Dividends — Rows 25..31
    style_section(ws_wec, 25, 9, "C. JV INKAI (40% KAZAKHSTAN ISR) & COMBINED EQUITY-ACCOUNTED SUMMARY")
    set_label(ws_wec, 26, "JV Inkai — Cameco 40% Share of Adjusted EBITDA (C$M)", bold=True)
    set_label(ws_wec, 27, "JV Inkai — Cameco 40% Share of IFRS Net Earnings (C$M)")
    set_label(ws_wec, 28, "JV Inkai — Cash Dividends Received by Cameco (C$M)")
    set_label(ws_wec, 30, "Total Share of Earnings in Equity-Accounted Investees (WEC + Inkai, -> IS!26)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_wec, 31, "Total Dividends Received from Equity Investees (WEC + Inkai, -> CF!12)", bold=True, fill=FILL_SUBTOTAL)

    set_cell(ws_wec, 26, 2, 279.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 MD&A")
    set_cell(ws_wec, 26, 3, 236.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 MD&A")
    set_cell(ws_wec, 27, 2, 207.6, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27")
    set_cell(ws_wec, 27, 3, 158.9, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F Note 27")
    set_cell(ws_wec, 28, 2, 185.4, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY25 40-F CF")
    set_cell(ws_wec, 28, 3, 206.7, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Inkai portion of C$446.7M FY25 divs")
    set_cell(ws_wec, 30, 2, "=B14+B27", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 30, 3, "=C14+C27", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 31, 2, "=B16+B28", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 31, 3, "=C16+C28", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    for idx_c, col in enumerate(range(4, 9)):
        cl = get_column_letter(col)
        sc_c = get_column_letter(2 + idx_c)
        set_cell(ws_wec, 26, col, f"=Scenarios!{sc_c}{ACTIVE_DRV_START+9}", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        # Inkai Net Earnings ~ 65% of Inkai Adjusted EBITDA (low D&A ~C$23M, 20% CIT + MET)
        set_cell(ws_wec, 27, col, f"={cl}26*0.65", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Inkai pays ~80% of prior/current earnings as annual dividend (with ~6-12mo timing lag)
        set_cell(ws_wec, 28, col, f"={cl}27*0.80", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 30, col, f"={cl}14+{cl}27", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 31, col, f"={cl}16+{cl}28", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    # Section D: SOTP Fair Value of Equity-Accounted Investments (Linked Live to DCF & Valuation Summary!) — Rows 33..41
    style_section(ws_wec, 33, 9, "D. EXPLICIT FAIR VALUE OF EQUITY-ACCOUNTED INVESTEES (LINKED LIVE INTO DCF EQUITY BRIDGE)")
    style_col_headers(ws_wec, 34, ["Asset / Valuation Step", "Bear Case", "Base Case", "Bull Case", "Active Case (C$M)", "Active Case (US$M)", "Per Share (C$)", "Per Share (US$)", "Basis / Multiple"])

    # Row 35: 49% Westinghouse Implied Enterprise Value (FY27E 49% WEC EBITDA * Multiple)
    # Row 36: Less: 49% Westinghouse Net Debt & NCI
    # Row 37: 49% Westinghouse Implied Equity Fair Value (C$M)
    # Row 38: 40% JV Inkai Implied Equity Fair Value (FY27E 40% Inkai EBITDA * Multiple, Net Debt ~0)
    # Row 39: 49% Global Laser Enrichment (GLE) Option Value (Conservative C$0 Bear/Base; C$400M Bull)
    # Row 40: Total Fair Value of Equity-Accounted Investments (C$M)  <-- LINKED TO DCF EQUITY BRIDGE (E40)!
    set_label(ws_wec, 35, "49% Westinghouse Implied Enterprise Value (FY27E EBITDA × Mult.)")
    set_label(ws_wec, 36, "Less: 49% Westinghouse Net Debt (C$2,215M) & NCI (C$14M)")
    set_label(ws_wec, 37, "49% Westinghouse Implied Equity Fair Value (C$M)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_wec, 38, "40% JV Inkai Implied Equity Fair Value (C$M)", bold=True)
    set_label(ws_wec, 39, "49% Global Laser Enrichment (GLE) — Option Value (C$M)")
    set_label(ws_wec, 40, "Total Equity Investments Fair Value (49% WEC + 40% Inkai + GLE)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Bear/Base/Bull FY27E WEC EBITDA live from Scenarios: Bear=C16, Base=C28, Bull=C40
    # Bear/Base/Bull FY27E Inkai EBITDA live from Scenarios: Bear=C17, Base=C29, Bull=C41
    # Multiples on Scenarios: WEC=B59/C59/D59; Inkai=B60/C60/D60
    set_cell(ws_wec, 35, 2, "=Scenarios!C16*Scenarios!B59", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 35, 3, "=Scenarios!C28*Scenarios!C59", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 35, 4, "=Scenarios!C40*Scenarios!D59", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 35, 5, "=CHOOSE(INT(Case),B35,C35,D35)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    for col in [2, 3, 4, 5]:
        cl = get_column_letter(col)
        set_cell(ws_wec, 36, col, "=-($C$21+$C$22)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_wec, 37, col, f"={cl}35+{cl}36", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    set_cell(ws_wec, 38, 2, "=Scenarios!C17*Scenarios!B60", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 38, 3, "=Scenarios!C29*Scenarios!C60", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 38, 4, "=Scenarios!C41*Scenarios!D60", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wec, 38, 5, "=CHOOSE(INT(Case),B38,C38,D38)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

    set_cell(ws_wec, 39, 2, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Conservative C$0 carrying/Bear value [ASSUMPTION]")
    set_cell(ws_wec, 39, 3, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Conservative C$0 Base value (free call option) [ASSUMPTION]")
    set_cell(ws_wec, 39, 4, 400.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Bull SILEX commercialization option value [ASSUMPTION]")
    set_cell(ws_wec, 39, 5, "=CHOOSE(INT(Case),B39,C39,D39)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    for col in [2, 3, 4, 5]:
        cl = get_column_letter(col)
        set_cell(ws_wec, 40, col, f"={cl}37+{cl}38+{cl}39", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    for r in range(35, 41):
        set_cell(ws_wec, r, 6, f"=E{r}/Val_FXRate", font=FONT_FORMULA_BOLD if r in (37, 40) else FONT_FORMULA,
                 fill=FILL_HIGHLIGHT if r == 40 else (FILL_SUBTOTAL if r == 37 else None), num_fmt=FMT_USD_M)
        set_cell(ws_wec, r, 7, f"=E{r}/Val_DilutedShares", font=FONT_FORMULA_BOLD if r in (37, 40) else FONT_FORMULA,
                 fill=FILL_HIGHLIGHT if r == 40 else (FILL_SUBTOTAL if r == 37 else None), num_fmt=FMT_CAD_PS)
        set_cell(ws_wec, r, 8, f"=F{r}/Val_DilutedShares", font=FONT_FORMULA_BOLD if r in (37, 40) else FONT_FORMULA,
                 fill=FILL_HIGHLIGHT if r == 40 else (FILL_SUBTOTAL if r == 37 else None), num_fmt=FMT_USD_PS)

    set_cell(ws_wec, 35, 9, "14.0x / 18.5x / 22.0x FY27E WEC EBITDA", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 36, 9, "Q3 2026 Note 7 non-recourse JV debt", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 37, 9, "Implies 100% WEC EV = US$17.5B in Base", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 38, 9, "6.0x / 8.0x / 9.5x FY27E Inkai EBITDA", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 39, 9, "49% SILEX laser enrichment (option to 75%)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_wec, 40, 9, "Added in DCF Equity Bridge (zero double-count)", font=FONT_NOTE, align=ALIGN_L)

    set_col_widths(ws_wec, {1: 50, 2: 13, 3: 13, 4: 13, 5: 15, 6: 15, 7: 13, 8: 13, 9: 38})
    configure_print(ws_wec, landscape=True)

    # ==========================================================================
    # TAB 8: WACC (CAD-Denominated 3-Tranche Gross-Capitalization WACC)
    # ==========================================================================
    style_banner(ws_wacc, 1, 5, "CAMECO CORPORATION — WEIGHTED AVERAGE COST OF CAPITAL (WACC, CAD BASIS)",
                 "Currency-Consistent CAD WACC Matching IFRS Cash Flows | Gross Capitalization (E + D + P) Excluding NCI")
    style_draft_bar(ws_wacc, 3, 5)
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Units", "Source & Methodology"])

    # Section A: Cost of Equity (CAPM) — Rows 6..11
    style_section(ws_wacc, 6, 5, "A. COST OF EQUITY (CAPM — CAD SOVEREIGN BENCHMARK)")
    set_label(ws_wacc, 7, "Risk-Free Rate (Canada 10Y GoC Yield, Nov 27, 2026)")
    set_cell(ws_wacc, 7, 2, "Rf", align=ALIGN_C)
    set_cell(ws_wacc, 7, 3, 0.0370, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: Bank of Canada / Trading Economics Canada 10-Year GoC Yield as of 2026-11-27 (3.70%)")
    set_cell(ws_wacc, 7, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 7, 5, "Canada 10Y GoC Yield (3.70% on 2026-11-27; US 10Y ^TNX = 4.94%)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 8, "Levered Equity Beta (5Y Monthly)")
    set_cell(ws_wacc, 8, 2, "β", align=ALIGN_C)
    set_cell(ws_wacc, 8, 3, 1.13, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC2,
             comment="Source: Yahoo Finance (yfinance) CCJ / CCO.TO 5Y Monthly Beta as of 2026-11-27 (1.13)")
    set_cell(ws_wacc, 8, 4, "x", align=ALIGN_C)
    set_cell(ws_wacc, 8, 5, "yfinance 5Y monthly beta (CCJ / CCO.TO = 1.13 on 2026-11-27)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 9, "Equity Risk Premium (North America / Canada Implied ERP)")
    set_cell(ws_wacc, 9, 2, "ERP", align=ALIGN_C)
    set_cell(ws_wacc, 9, 3, 0.0500, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: Damodaran North America implied ERP benchmark (5.00%) [ASSUMPTION]")
    set_cell(ws_wacc, 9, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 9, 5, "Institutional North America implied ERP [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 10, "Size / Country Risk Adjustment")
    set_cell(ws_wacc, 10, 2, "α", align=ALIGN_C)
    set_cell(ws_wacc, 10, 3, 0.0000, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Large-cap (>C$39B) Canada/US domicile; Inkai Kazakhstan risk priced via lower 8.0x SOTP multiple [ASSUMPTION]")
    set_cell(ws_wacc, 10, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 10, 5, "Large-cap C$39.7B; Inkai jurisdictional risk isolated in SOTP multiple", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 11, "Cost of Equity (Ke = Rf + β × ERP + α)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_wacc, 11, 2, "Ke", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 11, 3, "=C7+C8*C9+C10", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 4, "%", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 11, 5, "CAPM Cost of Equity (CAD nominal)", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    # Section B: Cost of Debt & Preferred — Rows 13..18
    style_section(ws_wacc, 13, 5, "B. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_label(ws_wacc, 14, "Pre-Tax Cost of Debt (Series I 4.94% Debentures due May 2031)")
    set_cell(ws_wacc, 14, 2, "Kd", align=ALIGN_C)
    set_cell(ws_wacc, 14, 3, 0.0494, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: Cameco Q3 2026 6-K Note 8 (Series I C$500M 4.94% debentures due 2031; effective yield 5.04%)")
    set_cell(ws_wacc, 14, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 14, 5, "Cameco Series I 4.94% CAD unsecured debentures (S&P BBB- / DBRS BBB)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 15, "Marginal Corporate Tax Rate (Canada Statutory Blended)")
    set_cell(ws_wacc, 15, 2, "t", align=ALIGN_C)
    set_cell(ws_wacc, 15, 3, 0.2500, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: Cameco FY2025 40-F Note 20 Canadian statutory federal/provincial rate (25.0%)")
    set_cell(ws_wacc, 15, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 15, 5, "Canadian statutory combined federal + Saskatchewan rate", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 16, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_wacc, 16, 2, "Kd(1-t)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 16, 3, "=C14*(1-C15)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 4, "%", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 16, 5, "Tax-shielded CAD cost of parent debt", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    set_label(ws_wacc, 17, "Cost of Preferred Stock (Non-Tax-Deductible)")
    set_cell(ws_wacc, 17, 2, "Kp", align=ALIGN_C)
    set_cell(ws_wacc, 17, 3, 0.0000, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment="Cameco has C$0 preferred stock")
    set_cell(ws_wacc, 17, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 17, 5, "C$0 preferred equity outstanding on Q3 2026 Balance Sheet", font=FONT_NOTE, align=ALIGN_L)

    # Section C: 3-Tranche Gross Capital Structure Weights (E + D + P) — Rows 19..28
    style_section(ws_wacc, 19, 5, "C. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P, EXCL. NCI)")
    set_label(ws_wacc, 20, "Market Value of Equity — Market Cap (E, C$M)")
    set_cell(ws_wacc, 20, 2, "E", align=ALIGN_C)
    set_cell(ws_wacc, 20, 3, "=DCF!C14", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wacc, 20, 4, "C$M", align=ALIGN_C)
    set_cell(ws_wacc, 20, 5, "435.566M diluted shares × C$91.19 (CCO.TO close 2026-11-27)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 21, "Total Gross Parent Debt (D, C$M)")
    set_cell(ws_wacc, 21, 2, "D", align=ALIGN_C)
    set_cell(ws_wacc, 21, 3, "=DCF!C15", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wacc, 21, 4, "C$M", align=ALIGN_C)
    set_cell(ws_wacc, 21, 5, "Q3 2026 Balance Sheet Gross Debt (Series F, H, I debentures)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 22, "Preferred Stock (P, C$M)")
    set_cell(ws_wacc, 22, 2, "P", align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C16", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_wacc, 22, 4, "C$M", align=ALIGN_C)
    set_cell(ws_wacc, 22, 5, "Zero preferred stock outstanding", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_wacc, 23, 2, "V", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "C$M", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 23, 5, "Gross capitalization (never Net Debt/EV; NCI deducted in bridge)", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    set_label(ws_wacc, 24, "Equity Weight (E / V)")
    set_cell(ws_wacc, 24, 2, "We", align=ALIGN_C)
    set_cell(ws_wacc, 24, 3, "=C20/C23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 24, 5, "Bounded 0%–100%", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 25, "Debt Weight (D / V)")
    set_cell(ws_wacc, 25, 2, "Wd", align=ALIGN_C)
    set_cell(ws_wacc, 25, 3, "=C21/C23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 25, 5, "Bounded 0%–100%", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 26, "Preferred Weight (P / V)")
    set_cell(ws_wacc, 26, 2, "Wp", align=ALIGN_C)
    set_cell(ws_wacc, 26, 3, "=C22/C23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 26, 5, "Bounded 0%–100%", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 27, "Capital Weights Sum Check (= 100.00%)", bold=True)
    set_cell(ws_wacc, 27, 2, "Check", font=FONT_FORMULA_BOLD, align=ALIGN_C)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 4, "%", align=ALIGN_C)
    set_cell(ws_wacc, 27, 5, "Must equal 100.00%", font=FONT_NOTE, align=ALIGN_L)

    # Row 30: WACC Output Cell (Canonical WACC!C30!)
    style_section(ws_wacc, 29, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C11+C25*C16+C26*C17", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Linked live to DCF!C21 (Defined Name: DCF_WACC)", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)

    set_col_widths(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 10, 5: 56})
    configure_print(ws_wacc, landscape=True)

    # ==========================================================================
    # TAB 9: DCF (Core Consolidated UFCF + 49% WEC & 40% Inkai Equity Bridge + 5x5 Sensitivity)
    # ==========================================================================
    style_banner(ws_dcf, 1, 8, "CAMECO CORPORATION — DISCOUNTED CASH FLOW VALUATION (CORE UFCF + WEC/INKAI BRIDGE)",
                 "Live-Linked to 3-Statement Model & Scenarios!Case | Mid-Year Explicit UFCF & Perpetuity TV | Strict EOY t=5.0 Exit Multiple TV | Live 5x5 Sensitivity")
    style_draft_bar(ws_dcf, 3, 8)

    # Row 4: Live link to single Case selector on Scenarios!B4
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case):", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 4, 2, "=Case", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt="0", align=ALIGN_C)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    ws_dcf.merge_cells("D4:H4")
    set_cell(ws_dcf, 4, 4, "Core UFCF strictly excludes Westinghouse & JV Inkai dividends; 49% WEC & 40% Inkai added cleanly in Equity Bridge below.",
             font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    # Section A: Market, Capitalization & Diluted Shares Inputs — Rows 6..23
    style_section(ws_dcf, 6, 8, "A. MARKET DATA, DILUTED SHARE COUNT & CAPITALIZATION INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Symbol", "Value", "Units", "USD Equiv.", "Units", "Source / Reference", "Notes"])

    # Row 8: Current Share Price CAD (CCO.TO)
    set_label(ws_dcf, 8, "Current Share Price — TSX: CCO.TO (2026-11-27 Close)")
    set_cell(ws_dcf, 8, 2, "P_CAD", align=ALIGN_C)
    set_cell(ws_dcf, 8, 3, 91.19, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_PS,
             comment="Source: Yahoo Finance (yfinance) TSX: CCO.TO closing price on 2026-11-27 (C$91.19)")
    set_cell(ws_dcf, 8, 4, "CAD/sh", align=ALIGN_C)
    set_cell(ws_dcf, 8, 5, 63.97, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_USD_PS,
             comment="Source: Yahoo Finance (yfinance) NYSE: CCJ closing price on 2026-11-27 (US$63.97)")
    set_cell(ws_dcf, 8, 6, "USD/sh", align=ALIGN_C)
    set_cell(ws_dcf, 8, 7, "yfinance CCO.TO / CCJ (2026-11-27)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 8, 8, "Parity check: 63.97 × 1.4245 = C$91.13", font=FONT_NOTE, align=ALIGN_L)

    # Row 9: FX Rate USD/CAD
    set_label(ws_dcf, 9, "Spot Exchange Rate (USD/CAD, 2026-11-27)")
    set_cell(ws_dcf, 9, 2, "FX", align=ALIGN_C)
    set_cell(ws_dcf, 9, 3, 1.4245, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC4,
             comment="Source: Yahoo Finance (yfinance) CAD=X closing rate on 2026-11-27 (1.4245 CAD per 1 USD)")
    set_cell(ws_dcf, 9, 4, "CAD/USD", align=ALIGN_C)
    set_cell(ws_dcf, 9, 5, "=1/C9", font=FONT_FORMULA, num_fmt=FMT_DEC4)
    set_cell(ws_dcf, 9, 6, "USD/CAD", align=ALIGN_C)
    set_cell(ws_dcf, 9, 7, "yfinance CAD=X (2026-11-27)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 9, 8, "Translates CAD equity values -> USD CCJ", font=FONT_NOTE, align=ALIGN_L)

    # Rows 10..13: Diluted Shares (Basic + Unvested Treasury RSUs + ITM Options TSM)
    set_label(ws_dcf, 10, "Basic Common Shares Outstanding (Oct 28, 2026)")
    set_cell(ws_dcf, 10, 2, "Sh_B", align=ALIGN_C)
    set_cell(ws_dcf, 10, 3, 435.533, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC3,
             comment="Source: Cameco Q3 2026 MD&A p.25 (435,532,978 common shares outstanding at Oct 28, 2026)")
    set_cell(ws_dcf, 10, 4, "M sh", align=ALIGN_C)
    set_cell(ws_dcf, 10, 7, "Q3 2026 MD&A p.25", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 10, 8, "Excludes unissued Nov 5, 2026 US$1B ATM", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 11, "Unvested Treasury RSUs (Settled via Open-Market Purchases = 0)")
    set_cell(ws_dcf, 11, 2, "RSU", align=ALIGN_C)
    set_cell(ws_dcf, 11, 3, 0.000, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC3,
             comment="Source: Q3 2026 Note 18 — RSUs settled via market purchases (C$26.0M in 9M26); PSUs/DSUs cash-settled")
    set_cell(ws_dcf, 11, 4, "M sh", align=ALIGN_C)
    set_cell(ws_dcf, 11, 7, "Q3 2026 6-K Note 18", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 11, 8, "616,579 RSUs settled in market; PSUs cash", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 12, "In-the-Money Options Dilution (TSM: 39,063 @ C$15.27 Strike)")
    set_cell(ws_dcf, 12, 2, "Opt_D", align=ALIGN_C)
    set_cell(ws_dcf, 12, 3, "=IF(C8>15.27,0.039063-(0.039063*15.27/C8),0)", font=FONT_FORMULA, num_fmt=FMT_DEC3)
    set_cell(ws_dcf, 12, 4, "M sh", align=ALIGN_C)
    set_cell(ws_dcf, 12, 7, "Q3 2026 MD&A p.25 (39,063 @ C$15.27)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 12, 8, "Treasury Stock Method (TSM)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 13, "Fully Diluted Shares Outstanding", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_dcf, 13, 2, "Sh_D", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 13, 3, "=SUM(C10:C12)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_DEC3, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 4, "M sh", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 13, 7, "Matches Q3 2026 diluted 435.568M", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_dcf, 13, 8, "No convertibles outstanding", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    # Rows 14..21: Market Cap, Gross Debt, Preferred, NCI, Cash, Equity Inv, Current EV, WACC
    # (Matches WACC!C20=DCF!C14, WACC!C21=DCF!C15, WACC!C22=DCF!C16, DCF!C21=WACC!C30!)
    set_label(ws_dcf, 14, "Market Capitalization (E = P_CAD × Diluted Shares)", bold=True)
    set_cell(ws_dcf, 14, 2, "MCap", align=ALIGN_C)
    set_cell(ws_dcf, 14, 3, "=C8*C13", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 14, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 14, 5, "=C14/C9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 14, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 14, 7, "Live Market Cap", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 15, "Total Gross Debt (Parent Q3 2026 BS)")
    set_cell(ws_dcf, 15, 2, "Debt", align=ALIGN_C)
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F32", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 15, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 15, 5, "=C15/C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 15, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 15, 7, "Q3 2026 BS (Debentures; C$0 revolver)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 16, "Preferred Stock")
    set_cell(ws_dcf, 16, 2, "Pref", align=ALIGN_C)
    set_cell(ws_dcf, 16, 3, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Zero preferred stock")
    set_cell(ws_dcf, 16, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 16, 5, "=C16/C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 16, 6, "US$M", align=ALIGN_C)

    set_label(ws_dcf, 17, "Non-Controlling Interest (NCI, Q3 2026 BS)")
    set_cell(ws_dcf, 17, 2, "NCI", align=ALIGN_C)
    set_cell(ws_dcf, 17, 3, "='Balance Sheet'!F39", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 17, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 17, 5, "=C17/C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 17, 6, "US$M", align=ALIGN_C)

    set_label(ws_dcf, 18, "Less: Cash & Marketable Securities (Q3 2026 BS)")
    set_cell(ws_dcf, 18, 2, "Cash", align=ALIGN_C)
    set_cell(ws_dcf, 18, 3, "='Balance Sheet'!F8", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 18, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 18, 5, "=C18/C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 18, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 18, 7, "Q3 2026 BS (incl. C$245.9M LC collateral)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 19, "Current Consolidated Enterprise Value (Parent EV)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_dcf, 19, 2, "EV", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 19, 3, "=C14+C15+C16+C17-C18", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 19, 4, "C$M", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 19, 5, "=C19/C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 19, 6, "US$M", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 19, 7, "Proportional EV (+49% WEC Net Debt) = C$42.1B", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    set_label(ws_dcf, 20, "Fair Value of Equity-Accounted Investments (49% WEC + 40% Inkai)", bold=True)
    set_cell(ws_dcf, 20, 2, "EqInv", align=ALIGN_C)
    set_cell(ws_dcf, 20, 3, "='Westinghouse & Inkai'!E40", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 20, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 20, 5, "=C20/C9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 20, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 20, 7, "Explicit WEC (net of JV debt) + Inkai SOTP", font=FONT_NOTE, align=ALIGN_L)

    # Row 21: WACC (Canonical DCF!C21 = WACC!C30!)
    set_label(ws_dcf, 21, "Weighted Average Cost of Capital (WACC — Linked to WACC!C30)", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 21, 2, "WACC", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 21, 4, "%", fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 21, 7, "Single source of WACC (CAD basis)", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L)

    # Section B: 5-Year Core Consolidated Unlevered Free Cash Flow (UFCF) — Rows 24..39
    style_section(ws_dcf, 24, 8, "B. CORE CONSOLIDATED UNLEVERED FREE CASH FLOW (UFCF — C$ MILLIONS, SBC EXPENSED, EX-WEC/INKAI)")
    style_col_headers(ws_dcf, 25, ["UFCF Line Item (C$ Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])

    # Columns in DCF explicit block:
    # Col B(2) = FY2025A (IS!E) | Col C(3) = FY2026E (IS!G) | Col D(4) = FY2027E (IS!H) | Col E(5) = FY2028E (IS!I) | Col F(6) = FY2029E (IS!J) | Col G(7) = FY2030E (IS!K)
    # Row Map (LOCKED):
    #   26: Consolidated Revenue (='Income Statement'!col6)
    #   27: Operating Income / EBIT (SBC Expensed) (='Income Statement'!col21)
    #   28: EBIT Margin (%)
    #   29: Cash Tax Rate on Core EBIT (25.0% statutory)
    #   30: Less: Cash Taxes on Core EBIT (=MAX(0, EBIT * TaxRate))
    #   31: Net Operating Profit After Tax (NOPAT)
    #   32: Plus: Depreciation & Amortization (='Income Statement'!col9)
    #   33: Memo: Core Consolidated EBITDA (=EBIT + D&A)
    #   34: Less: Capital Expenditures (='Cash Flow Statement'!col21 — already negative!)
    #   35: Less: Change in Net Working Capital (=-'Balance Sheet'!col51 — cash flow impact!)
    #   36: Unlevered Free Cash Flow (UFCF) (=NOPAT + D&A + CapEx_neg + NWC_cf)
    #   37: Mid-Year Discount Period (t - 0.5) [0.5, 1.5, 2.5, 3.5, 4.5]
    #   38: Discount Factor (=1/(1+$C$21)^Period)
    #   39: Present Value of Explicit UFCF (=UFCF * Discount Factor)

    dcf_src_cols = [(2, "E"), (3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]
    dcf_row_labels = [
        (26, "Consolidated Revenue", False, None),
        (27, "Operating Income (EBIT — SBC Strictly Expensed)", True, None),
        (28, "EBIT Margin (%)", False, None),
        (29, "Core Cash Tax Rate (%)", False, None),
        (30, "Less: Cash Taxes on Core EBIT", False, None),
        (31, "Net Operating Profit After Tax (NOPAT)", True, FILL_SUBTOTAL),
        (32, "Plus: Depreciation & Amortization (D&A)", False, None),
        (33, "Memo: Core Consolidated EBITDA (SBC Expensed)", True, None),
        (34, "Less: Capital Expenditures (Parent Consolidated)", False, None),
        (35, "Less: Increase / (Decrease) in Net Working Capital", False, None),
        (36, "Unlevered Free Cash Flow (UFCF)", True, FILL_HIGHLIGHT),
        (37, "Mid-Year Discount Period (t - 0.5)", False, None),
        (38, "Discount Factor (1 / (1 + WACC)^t)", False, None),
        (39, "Present Value of Explicit UFCF (C$M)", True, FILL_SUBTOTAL),
    ]
    for r, lbl, bld, fl in dcf_row_labels:
        brd = BORDER_SUBTOTAL if r in (31, 36, 39) else BORDER_CELL
        set_label(ws_dcf, r, lbl, bold=bld, italic=(r in (28, 29, 37, 38)), fill=fl, border=brd)

    for col, src_c in dcf_src_cols:
        cl = get_column_letter(col)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{src_c}6", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{src_c}21", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 28, col, f"={cl}27/{cl}26", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 29, col, "=WACC!$C$15", font=FONT_LINK, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 30, col, f"=-MAX(0,{cl}27*{cl}29)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 31, col, f"={cl}27+{cl}30", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 32, col, f"='Income Statement'!{src_c}9", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 33, col, f"={cl}27+{cl}32", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 34, col, f"='Cash Flow Statement'!{src_c}21", font=FONT_LINK, num_fmt=FMT_CAD_M)
        if col == 2:
            set_cell(ws_dcf, 35, col, f"=-'Balance Sheet'!{src_c}51", font=FONT_LINK, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_dcf, 35, col, f"=-'Balance Sheet'!{src_c}51", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 36, col, f"={cl}31+{cl}32+{cl}34+{cl}35", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        if col >= 3:
            per = (col - 3) + 0.5
            set_cell(ws_dcf, 37, col, per, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="0.0", comment="Mid-year discounting convention (t - 0.5)")
            set_cell(ws_dcf, 38, col, f"=1/(1+$C$21)^{cl}37", font=FONT_FORMULA, num_fmt=FMT_DEC4)
            set_cell(ws_dcf, 39, col, f"={cl}36*{cl}38", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 33, 8, "=(G33/B33)^(1/5)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 39, 8, "=SUM(C39:G39)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)

    # Section C: Terminal Value & Enterprise-to-Equity Valuation Bridge — Rows 41..62
    style_section(ws_dcf, 41, 8, "C. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY GROWTH — PRIMARY)")
    style_col_headers(ws_dcf, 42, ["Valuation Bridge Component", "Formula / Note", "CAD Value", "Units", "USD Equiv.", "Units", "Commentary", "Diagnostic"])

    # Row 43: Terminal Growth Rate (g) (Named Range: TerminalGrowth)
    set_label(ws_dcf, 43, "Terminal Growth Rate (g — Active Case)")
    set_cell(ws_dcf, 43, 2, "g", align=ALIGN_C)
    set_cell(ws_dcf, 43, 3, "=Scenarios!E57", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 43, 4, "%", align=ALIGN_C)
    set_cell(ws_dcf, 43, 7, "Bear 2.25% / Base 3.00% / Bull 3.25%", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 43, 8, "Strictly < WACC & <= 3.5%", font=FONT_NOTE, align=ALIGN_L)

    # Row 44: PV of Explicit 5-Year Core UFCF
    set_label(ws_dcf, 44, "PV of Explicit 5-Year Core UFCF (FY26E–FY30E)")
    set_cell(ws_dcf, 44, 2, "PV_UFCF", align=ALIGN_C)
    set_cell(ws_dcf, 44, 3, "=SUM(C39:G39)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 44, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 44, 5, "=C44/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 44, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 44, 7, "Mid-year discounted (0.5 to 4.5)", font=FONT_NOTE, align=ALIGN_L)

    # Row 45: Undiscounted Terminal Value (Gordon Growth)
    set_label(ws_dcf, 45, "Undiscounted Perpetuity Terminal Value (UFCF_5 × (1+g) / (WACC-g))")
    set_cell(ws_dcf, 45, 2, "TV_Undisc", align=ALIGN_C)
    set_cell(ws_dcf, 45, 3, "=G36*(1+C43)/(C21-C43)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 45, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 45, 5, "=C45/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 45, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 45, 7, "Implied Exit EV/EBITDA cross-checked below", font=FONT_NOTE, align=ALIGN_L)

    # Row 46: PV of Terminal Value (Mid-Year Perpetuity t = N - 0.5 = $G$37 = 4.5!) (Named Range: PV_TerminalValue)
    set_label(ws_dcf, 46, "Present Value of Terminal Value (Mid-Year Perpetuity, t = 4.5)")
    set_cell(ws_dcf, 46, 2, "PV_TV", align=ALIGN_C)
    set_cell(ws_dcf, 46, 3, "=C45/(1+$C$21)^$G$37", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 46, 4, "C$M", align=ALIGN_C)
    set_cell(ws_dcf, 46, 5, "=C46/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 46, 6, "US$M", align=ALIGN_C)
    set_cell(ws_dcf, 46, 7, "Consistent mid-year perpetuity convention (N-0.5)", font=FONT_NOTE, align=ALIGN_L)

    # Row 47: Implied Core Enterprise Value (Named Range: EnterpriseValue)
    set_label(ws_dcf, 47, "Implied Core Consolidated Enterprise Value (Uranium + Fuel Services)", bold=True, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 2, "Core_EV", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 47, 3, "=C44+C46", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 4, "C$M", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 47, 5, "=C47/$C$9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 6, "US$M", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 47, 7, "TV % of Core EV disclosed right below (never tuned)", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    # Row 48: Terminal Value % of Core EV (Diagnostic)
    set_label(ws_dcf, 48, "Terminal Value % of Core Enterprise Value (Diagnostic)", italic=True)
    set_cell(ws_dcf, 48, 2, "TV%", align=ALIGN_C)
    set_cell(ws_dcf, 48, 3, "=C46/C47", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 48, 4, "%", align=ALIGN_C)
    set_cell(ws_dcf, 48, 7, "Elevated due to FY26-28 CapEx & McArthur ramp", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_dcf, 48, 8, "Implied Exit EV/EBITDA:", font=FONT_NOTE, align=ALIGN_L)

    # Row 49: Implied Exit Multiple (Undiscounted TV / FY30E Core EBITDA)
    set_label(ws_dcf, 49, "Implied Perpetuity Exit Multiple (Undiscounted TV / FY30E Core EBITDA)", italic=True)
    set_cell(ws_dcf, 49, 2, "Imp_M", align=ALIGN_C)
    set_cell(ws_dcf, 49, 3, "=C45/G33", font=FONT_FORMULA_ITALIC, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 49, 4, "x", align=ALIGN_C)
    set_cell(ws_dcf, 49, 7, "Cross-check vs Exit Multiple DCF below", font=FONT_NOTE, align=ALIGN_L)

    # Rows 50..57: Equity Bridge (Core EV - Gross Debt - Pref - NCI + Cash + Equity Investments Fair Value)
    set_label(ws_dcf, 50, "Less: Total Gross Parent Debt")
    set_cell(ws_dcf, 50, 3, "=-C15", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 50, 5, "=C50/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)

    set_label(ws_dcf, 51, "Less: Preferred Stock & Non-Controlling Interest")
    set_cell(ws_dcf, 51, 3, "=-(C16+C17)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 51, 5, "=C51/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)

    set_label(ws_dcf, 52, "Plus: Cash & Marketable Securities")
    set_cell(ws_dcf, 52, 3, "=C18", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 52, 5, "=C52/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)

    set_label(ws_dcf, 53, "Plus: Equity Investments Fair Value (49% WEC Equity + 40% JV Inkai + GLE)", bold=True)
    set_cell(ws_dcf, 53, 3, "=C20", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 53, 5, "=C53/$C$9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 53, 7, "Net of C$2,215M 49% WEC non-recourse debt", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 54, "Implied Total Equity Value — Perpetuity DCF + WEC/Inkai", bold=True, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 54, 3, "=C47+SUM(C50:C53)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 54, 4, "C$M", fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 54, 5, "=C54/$C$9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 54, 6, "US$M", fill=FILL_SUBTOTAL, align=ALIGN_C)

    # Row 55: Implied Share Price — Perpetuity DCF (CAD & USD!)
    set_label(ws_dcf, 55, "Implied Share Price — Perpetuity DCF (CCO.TO CAD / CCJ USD)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_dcf, 55, 2, "P_Perp", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 55, 3, "=C54/C13", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_dcf, 55, 4, "CAD/sh", fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 55, 5, "=C55/$C$9", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_dcf, 55, 6, "USD/sh", fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 55, 7, "Implied Upside / (Downside) vs Current:", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L)
    set_cell(ws_dcf, 55, 8, "=C55/C8-1", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT)

    # Section D: Exit Multiple Terminal Value Cross-Check (Strict EOY t = 5.0!) — Rows 57..64
    style_section(ws_dcf, 57, 8, "D. EXIT MULTIPLE DCF CROSS-CHECK (STRICT END-OF-YEAR DISCOUNTING AT t = 5.0)")
    set_label(ws_dcf, 58, "Terminal Core EBITDA Exit Multiple (Active Case)")
    set_cell(ws_dcf, 58, 3, "=Scenarios!E58", font=FONT_LINK_BOLD, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 58, 7, "Bear 13.5x / Base 16.5x / Bull 19.5x FY30E Core EBITDA", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 59, "Undiscounted Exit Terminal Value (FY30E Core EBITDA × Exit Multiple)")
    set_cell(ws_dcf, 59, 3, "=G33*C58", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 59, 5, "=C59/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)

    set_label(ws_dcf, 60, "PV of Exit Terminal Value (Strict End-of-Year t = 5.0: $G$37 + 0.5)")
    set_cell(ws_dcf, 60, 3, "=C59/(1+$C$21)^($G$37+0.5)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 60, 5, "=C60/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 60, 7, "Strict EOY (1+WACC)^5.0 convention", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 61, "Implied Core Enterprise Value (Exit Multiple Method)")
    set_cell(ws_dcf, 61, 3, "=C44+C60", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 61, 5, "=C61/$C$9", font=FONT_FORMULA, num_fmt=FMT_USD_M)

    set_label(ws_dcf, 62, "Implied Total Equity Value (Exit Multiple + 49% WEC & 40% Inkai)")
    set_cell(ws_dcf, 62, 3, "=C61+SUM(C50:C53)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 62, 5, "=C62/$C$9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 63, "Implied Share Price — Exit Multiple DCF (CCO.TO CAD / CCJ USD)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_dcf, 63, 2, "P_Exit", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 63, 3, "=C62/C13", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_dcf, 63, 4, "CAD/sh", fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 63, 5, "=C63/$C$9", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_dcf, 63, 6, "USD/sh", fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_dcf, 63, 7, "Implied Upside / (Downside) vs Current:", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L)
    set_cell(ws_dcf, 63, 8, "=C63/C8-1", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT)

    # Section E: Live-Formula 5x5 Sensitivity Tables (WACC × Terminal Growth g) — CAD (Rows 66..73) & USD (Rows 75..82)
    style_section(ws_dcf, 66, 8, "E1. LIVE-FORMULA 5×5 DCF SENSITIVITY — IMPLIED SHARE PRICE IN CAD (TSX: CCO.TO, WACC × TERMINAL g)")
    set_cell(ws_dcf, 67, 2, "WACC \\ g", font=FONT_COL_HDR, fill=FILL_COL_HDR, align=ALIGN_C, border=BORDER_HEADER)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j_g, dg in enumerate(g_steps):
        col = 3 + j_g
        f_g = f"=$C$43+{dg}" if dg >= 0 else f"=$C$43{dg}"
        set_cell(ws_dcf, 67, col, f_g, font=FONT_COL_HDR, fill=FILL_HIGHLIGHT if dg == 0 else FILL_COL_HDR,
                 num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
    for i_w, dw in enumerate(w_steps):
        r = 68 + i_w
        f_w = f"=$C$21+{dw}" if dw >= 0 else f"=$C$21{dw}"
        set_cell(ws_dcf, r, 2, f_w, font=FONT_COL_HDR, fill=FILL_HIGHLIGHT if dw == 0 else FILL_COL_HDR,
                 num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
        for j_g, dg in enumerate(g_steps):
            col = 3 + j_g
            cl = get_column_letter(col)
            is_center = (dw == 0 and dg == 0)
            # Horizon-independent live SUMPRODUCT full DCF recalculation + Equity Bridge (Net Cash/Debt + 49% WEC & 40% Inkai)!
            formula_cad = (
                f'=IF($B{r}<={cl}$67,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$36*(1+{cl}$67)/($B{r}-{cl}$67))/(1+$B{r})^$G$37'
                f'+SUM($C$50:$C$53))/$C$13)'
            )
            set_cell(ws_dcf, r, col, formula_cad,
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else None,
                     num_fmt=FMT_CAD_PS, align=ALIGN_R)

    set_label(ws_dcf, 73, "Center Cell Verification Check (E70 - C55 = 0.00)", italic=True)
    set_cell(ws_dcf, 73, 3, "=ROUND(E70-C55,4)", font=FONT_FORMULA_BOLD, num_fmt=FMT_DEC2)

    # E2: Live-Formula 5x5 Sensitivity Table in USD (NYSE: CCJ) — Rows 75..81
    style_section(ws_dcf, 75, 8, "E2. LIVE-FORMULA 5×5 DCF SENSITIVITY — IMPLIED SHARE PRICE IN USD (NYSE: CCJ @ 1.4245 USD/CAD)")
    set_cell(ws_dcf, 76, 2, "WACC \\ g", font=FONT_COL_HDR, fill=FILL_COL_HDR, align=ALIGN_C, border=BORDER_HEADER)
    for j_g, dg in enumerate(g_steps):
        col = 3 + j_g
        cl = get_column_letter(col)
        set_cell(ws_dcf, 76, col, f"={cl}67", font=FONT_COL_HDR, fill=FILL_HIGHLIGHT if dg == 0 else FILL_COL_HDR,
                 num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
    for i_w, dw in enumerate(w_steps):
        r = 77 + i_w
        src_r = 68 + i_w
        set_cell(ws_dcf, r, 2, f"=B{src_r}", font=FONT_COL_HDR, fill=FILL_HIGHLIGHT if dw == 0 else FILL_COL_HDR,
                 num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
        for j_g, dg in enumerate(g_steps):
            col = 3 + j_g
            cl = get_column_letter(col)
            is_center = (dw == 0 and dg == 0)
            set_cell(ws_dcf, r, col, f'=IF({cl}{src_r}="NM","NM",{cl}{src_r}/$C$9)',
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else None,
                     num_fmt=FMT_USD_PS, align=ALIGN_R)

    # E3: Secondary 5x5 Sensitivity — WACC × Exit Multiple (USD CCJ) — Rows 84..90
    style_section(ws_dcf, 84, 8, "E3. SECONDARY 5×5 SENSITIVITY — EXIT MULTIPLE DCF IN USD (NYSE: CCJ, WACC × EXIT MULTIPLE)")
    set_cell(ws_dcf, 85, 2, "WACC \\ Mult", font=FONT_COL_HDR, fill=FILL_COL_HDR, align=ALIGN_C, border=BORDER_HEADER)
    m_steps = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for j_m, dm in enumerate(m_steps):
        col = 3 + j_m
        f_m = f"=$C$58+{dm}" if dm >= 0 else f"=$C$58{dm}"
        set_cell(ws_dcf, 85, col, f_m, font=FONT_COL_HDR, fill=FILL_HIGHLIGHT if dm == 0 else FILL_COL_HDR,
                 num_fmt=FMT_MULT, align=ALIGN_C, border=BORDER_HEADER)
    for i_w, dw in enumerate(w_steps):
        r = 86 + i_w
        src_r = 68 + i_w
        set_cell(ws_dcf, r, 2, f"=B{src_r}", font=FONT_COL_HDR, fill=FILL_HIGHLIGHT if dw == 0 else FILL_COL_HDR,
                 num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
        for j_m, dm in enumerate(m_steps):
            col = 3 + j_m
            cl = get_column_letter(col)
            is_center = (dw == 0 and dm == 0)
            f_exit_usd = (
                f"=((SUMPRODUCT($C$36:$G$36,1/(1+$B{r})^$C$37:$G$37)"
                f"+($G$33*{cl}$85)/(1+$B{r})^($G$37+0.5)"
                f"+SUM($C$50:$C$53))/$C$13)/$C$9"
            )
            set_cell(ws_dcf, r, col, f_exit_usd,
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else None,
                     num_fmt=FMT_USD_PS, align=ALIGN_R)

    set_col_widths(ws_dcf, {1: 52, 2: 12, 3: 15, 4: 13, 5: 15, 6: 13, 7: 28, 8: 24})
    configure_print(ws_dcf, landscape=True)

    # ==========================================================================
    # TAB 10: COMPARABLE COMPANIES (Nuclear Power, Fuel Cycle & Uranium Peers)
    # ==========================================================================
    style_banner(ws_comps, 1, 12, "CAMECO CORPORATION — COMPARABLE COMPANIES & NUCLEAR FUEL CYCLE BENCHMARKING",
                 "All Figures Converted to USD Millions (as of 2026-11-27 Close via yfinance) | Statistical Summary with IFERROR(...,\"NM\")")
    style_draft_bar(ws_comps, 3, 12)
    comps_hdrs = [
        "Company Name", "Ticker", "Category", "Price (USD)", "Market Cap ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)",
        "EBITDA Margin", "EV / Revenue", "EV / EBITDA", "Forward P/E",
    ]
    style_col_headers(ws_comps, 4, comps_hdrs)

    # Peer list (9 public peers with verified 2026-11-27 yfinance data; PDN.AX converted AUD -> USD at ~0.65 USD/AUD)
    aud_usd = 0.650
    peer_specs = [
        ("Constellation Energy Corp.", "CEG", "Nuclear Power", "USD"),
        ("BWX Technologies, Inc.", "BWXT", "Nuclear OEM / Fuel", "USD"),
        ("GE Vernova Inc.", "GEV", "Power / SMR OEM", "USD"),
        ("Vistra Corp.", "VST", "Nuclear / Thermal Power", "USD"),
        ("Talen Energy Corp.", "TLN", "Nuclear IPP", "USD"),
        ("Centrus Energy Corp.", "LEU", "Enrichment / HALEU", "USD"),
        ("Paladin Energy Ltd.", "PDN.AX", "Uranium Producer", "AUD"),
        ("NexGen Energy Ltd.", "NXE", "Uranium Developer", "USD"),
        ("Uranium Energy Corp.", "UEC", "Uranium Producer/Dev", "USD"),
        ("Energy Fuels Inc.", "UUUU", "Uranium / Rare Earths", "USD"),
    ]

    for idx_p, (name, tk, cat, ccy) in enumerate(peer_specs):
        r = 5 + idx_p
        v = peer_raw[tk]
        mult_fx = aud_usd if ccy == "AUD" else 1.0
        px = round((v["last_close"] or 0.0) * mult_fx, 2)
        mcap = round(((v["marketCap"] or 0.0) / 1e6) * mult_fx, 1)
        ev = round(((v["enterpriseValue"] or 0.0) / 1e6) * mult_fx, 1)
        rev = round(((v["totalRevenue"] or 0.0) / 1e6) * mult_fx, 1)
        eb = round(((v["ebitda"] or 0.0) / 1e6) * mult_fx, 1)
        fpe = round(v["forwardPE"], 1) if (v.get("forwardPE") and v["forwardPE"] > 0 and v["forwardPE"] < 120) else None

        set_label(ws_comps, r, name)
        set_cell(ws_comps, r, 2, tk, font=FONT_INPUT_BOLD, align=ALIGN_C)
        set_cell(ws_comps, r, 3, cat, font=FONT_NOTE, align=ALIGN_L)
        set_cell(ws_comps, r, 4, px, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_PS, comment=f"yfinance {tk} close 2026-11-27 ({ccy})")
        set_cell(ws_comps, r, 5, mcap, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_M, comment=f"yfinance {tk} Market Cap 2026-11-27")
        set_cell(ws_comps, r, 6, ev, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_M, comment=f"yfinance {tk} EV 2026-11-27")
        set_cell(ws_comps, r, 7, rev, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_M, comment=f"yfinance {tk} LTM Revenue")
        set_cell(ws_comps, r, 8, eb, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_M, comment=f"yfinance {tk} LTM EBITDA")
        set_cell(ws_comps, r, 9, f'=IF(G{r}>0,H{r}/G{r},"NM")', font=FONT_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 10, f'=IF(G{r}>10,F{r}/G{r},"NM")', font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 11, f'=IF(H{r}>0,F{r}/H{r},"NM")', font=FONT_FORMULA, num_fmt=FMT_MULT)
        if fpe is not None:
            set_cell(ws_comps, r, 12, fpe, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment=f"yfinance {tk} Forward P/E 2026-11-27")
        else:
            set_cell(ws_comps, r, 12, "NM", font=FONT_NOTE, align=ALIGN_C)

    # Statistical Summary Block (Rows 16..20: Max, 75th, Median, 25th, Min)
    stats = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "PERCENTILE.INC(...,0.75)"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "PERCENTILE.INC(...,0.25)"),
        (20, "Minimum", "MIN"),
    ]
    for r_s, lbl, fn in stats:
        is_med = (r_s == 18)
        fl = FILL_HIGHLIGHT if is_med else FILL_INPUT
        set_label(ws_comps, r_s, lbl, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_CELL)
        for col in range(5, 13):
            cl = get_column_letter(col)
            rng = f"{cl}5:{cl}14"
            if fn == "MAX":
                f_str = f'=IFERROR(MAX({rng}),"NM")'
            elif fn == "MIN":
                f_str = f'=IFERROR(MIN({rng}),"NM")'
            elif fn == "MEDIAN":
                f_str = f'=IFERROR(MEDIAN({rng}),"NM")'
            elif "0.75" in fn:
                f_str = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            else:
                f_str = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            fmt = FMT_USD_M if col <= 8 else (FMT_PCT if col == 9 else FMT_MULT)
            set_cell(ws_comps, r_s, col, f_str, font=FONT_FORMULA_BOLD if is_med else FONT_FORMULA,
                     fill=fl, num_fmt=fmt, border=BORDER_SUBTOTAL if is_med else BORDER_CELL)

    # Subject Company Row (Cameco Corp. — Consolidated & Proportional Basis) — Rows 22..23
    style_section(ws_comps, 21, 12, "SUBJECT COMPANY BENCHMARKING — CAMECO CORPORATION (CONSOLIDATED & PROPORTIONAL LOOK-THROUGH)")
    # Row 22: Cameco Consolidated (Parent EV vs Core LTM)
    set_label(ws_comps, 22, "Cameco Corp. (Consolidated Parent — Excl. WEC/Inkai)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_comps, 22, 2, "CCJ", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_comps, 22, 3, "Uranium + Fuel Cycle", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_comps, 22, 4, "=DCF!E8", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)
    set_cell(ws_comps, 22, 5, "=DCF!E14", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 22, 6, "=DCF!E19", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 22, 7, "='Income Statement'!F6/DCF!C9", font=FONT_LINK, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 22, 8, "='Income Statement'!F43/DCF!C9", font=FONT_LINK, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 22, 9, "=H22/G22", font=FONT_FORMULA, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_comps, 22, 10, "=F22/G22", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_MULT)
    set_cell(ws_comps, 22, 11, "=F22/H22", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_MULT)
    set_cell(ws_comps, 22, 12, "=DCF!C8/'Income Statement'!H50", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_MULT)

    # Row 23: Cameco Proportional Look-Through (Parent EV + 49% WEC Net Debt vs FY27E Proportional Adj. EBITDA!)
    set_label(ws_comps, 23, "Cameco Corp. (Proportional FY27E Look-Through incl. 49% WEC & 40% Inkai)", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 23, 2, "CCJ (Prop)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_comps, 23, 3, "Full Nuclear Fuel Cycle", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L)
    set_cell(ws_comps, 23, 4, "=DCF!E8", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS)
    set_cell(ws_comps, 23, 5, "=DCF!E14", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 23, 6, "=(DCF!C19+'Westinghouse & Inkai'!C21+'Westinghouse & Inkai'!C22)/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 23, 7, "=('Income Statement'!H6+'Westinghouse & Inkai'!E7)/DCF!C9", font=FONT_FORMULA, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 23, 8, "='Income Statement'!H48/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 23, 9, "=H23/G23", font=FONT_FORMULA, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT)
    set_cell(ws_comps, 23, 10, "=F23/G23", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT)
    set_cell(ws_comps, 23, 11, "=F23/H23", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT)
    set_cell(ws_comps, 23, 12, "=DCF!C8/'Income Statement'!H50", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT)

    # SOTP Implied Valuation Block on Comps Tab (Rows 25..32) — Live Active Case SOTP Comps Valuation!
    style_section(ws_comps, 25, 12, "SUM-OF-THE-PARTS (SOTP) TRADING COMPS VALUATION — ACTIVE CASE (FY2027E BASIS)")
    style_col_headers(ws_comps, 26, ["SOTP Component", "FY27E EBITDA (C$M)", "Applied Multiple", "Implied EV (C$M)", "Less: Net Debt / NCI", "Implied Equity (C$M)", "Implied Equity (US$M)", "Per Share (CAD)", "Per Share (USD)", "% of Equity", "Benchmark Anchor", "Notes"])

    # Row 27: Core Uranium + Fuel Services (FY27E Core EBITDA = IS!H43, Applied Multiple = Scenarios!E61)
    set_label(ws_comps, 27, "Core Uranium & Fuel Services (Consolidated)")
    set_cell(ws_comps, 27, 2, "='Income Statement'!H43", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 27, 3, "=Scenarios!E61", font=FONT_LINK, num_fmt=FMT_MULT)
    set_cell(ws_comps, 27, 4, "=B27*C27", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 27, 5, "=-(DCF!C15+DCF!C16+DCF!C17-DCF!C18)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 27, 6, "=D27+E27", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 27, 7, "=F27/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 27, 8, "=F27/DCF!C13", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_comps, 27, 9, "=H27/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
    set_cell(ws_comps, 27, 10, "=F27/$F$31", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_comps, 27, 11, "Between CEG (11.3x) & BWXT (24.4x)", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_comps, 27, 12, "Tier-1 Athabasca + Port Hope UF6 moat", font=FONT_NOTE, align=ALIGN_L)

    # Row 28: 49% Westinghouse Electric Company
    set_label(ws_comps, 28, "Westinghouse Electric Company (49% Equity Stake)")
    set_cell(ws_comps, 28, 2, "='Westinghouse & Inkai'!E9", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 28, 3, "=Scenarios!E59", font=FONT_LINK, num_fmt=FMT_MULT)
    set_cell(ws_comps, 28, 4, "='Westinghouse & Inkai'!E35", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 28, 5, "='Westinghouse & Inkai'!E36", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 28, 6, "='Westinghouse & Inkai'!E37", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 28, 7, "=F28/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 28, 8, "=F28/DCF!C13", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_comps, 28, 9, "=H28/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
    set_cell(ws_comps, 28, 10, "=F28/$F$31", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_comps, 28, 11, "BWXT (24.4x) / GEV (36.3x) disc.", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_comps, 28, 12, "57% global reactor fleet + AP1000 backlog", font=FONT_NOTE, align=ALIGN_L)

    # Row 29: 40% JV Inkai
    set_label(ws_comps, 29, "JV Inkai (40% Kazakhstan ISR Uranium Associate)")
    set_cell(ws_comps, 29, 2, "='Westinghouse & Inkai'!E26", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 29, 3, "=Scenarios!E60", font=FONT_LINK, num_fmt=FMT_MULT)
    set_cell(ws_comps, 29, 4, "='Westinghouse & Inkai'!E38", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 29, 5, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="JV Inkai net debt ~C$0")
    set_cell(ws_comps, 29, 6, "=D29+E29", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 29, 7, "=F29/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 29, 8, "=F29/DCF!C13", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_comps, 29, 9, "=H29/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
    set_cell(ws_comps, 29, 10, "=F29/$F$31", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_comps, 29, 11, "Kazakhstan MET / transit discount", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_comps, 29, 12, "Higher 2026 MET & acid supply risk", font=FONT_NOTE, align=ALIGN_L)

    # Row 30: 49% GLE
    set_label(ws_comps, 30, "Global Laser Enrichment (49% Stake, Option to 75%)")
    set_cell(ws_comps, 30, 2, 0.0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 30, 3, "N/A", font=FONT_NOTE, align=ALIGN_C)
    set_cell(ws_comps, 30, 4, "='Westinghouse & Inkai'!E39", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 30, 5, 0.0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 30, 6, "=D30+E30", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_comps, 30, 7, "=F30/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_M)
    set_cell(ws_comps, 30, 8, "=F30/DCF!C13", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_comps, 30, 9, "=H30/DCF!C9", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
    set_cell(ws_comps, 30, 10, "=F30/$F$31", font=FONT_FORMULA_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_comps, 30, 11, "Pre-commercial call option", font=FONT_NOTE, align=ALIGN_L)
    set_cell(ws_comps, 30, 12, "C$0 Base / C$400M Bull", font=FONT_NOTE, align=ALIGN_L)

    # Row 31: Total SOTP / Comps Implied Value
    set_label(ws_comps, 31, "Total Implied SOTP / Trading Comps Valuation", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 2, "=SUM(B27:B30)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 3, "=D31/B31", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 4, "=SUM(D27:D30)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 5, "=SUM(E27:E30)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 6, "=SUM(F27:F30)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 7, "=F31/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 8, "=F31/DCF!C13", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 9, "=H31/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 10, "=SUM(J27:J30)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 11, "Blended Implied Prop. EV/EBITDA", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 12, "Linked to Valuation Summary", font=FONT_NOTE, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)

    set_col_widths(ws_comps, {1: 42, 2: 12, 3: 20, 4: 13, 5: 15, 6: 16, 7: 15, 8: 15, 9: 13, 10: 12, 11: 24, 12: 26})
    configure_print(ws_comps, landscape=True)

    # ==========================================================================
    # TAB 1: VALUATION SUMMARY (Executive Dashboard, Blended Target & Football Field)
    # ==========================================================================
    style_banner(ws_val, 1, 8, "CAMECO CORPORATION (NYSE: CCJ / TSX: CCO.TO) — INITIATING COVERAGE VALUATION SUMMARY",
                 "Institutional SOTP + DCF + Comps Synthesis | CAD IFRS Model -> Live USD (NYSE: CCJ) & CAD (TSX: CCO.TO) Targets | Market Close: 2026-11-27")
    style_draft_bar(ws_val, 3, 8)

    # Block 1: Executive Market & Rating Snapshot (Rows 5..17)
    style_section(ws_val, 5, 8, "A. EXECUTIVE VALUATION SNAPSHOT & CAPITALIZATION BRIDGE (AS OF 2026-11-27)")
    # Left panel (Cols A..C): Primary CAD (CCO.TO) & Schema-Locked Valuation Metrics
    # Right panel (Cols E..G): Headline USD (NYSE: CCJ) & Rating / Range
    set_label(ws_val, 6, "Current Share Price — TSX: CCO.TO (CAD)")
    set_cell(ws_val, 6, 3, "=DCF!C8", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)  # Val_CurrentPrice
    set_cell(ws_val, 6, 5, "Valuation / Market Close Date", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 6, "2026-11-27", font=FONT_INPUT_BOLD, fill=FILL_INPUT, align=ALIGN_C, comment="Latest market close prior to 2026-11-30 report")  # Val_AsOfDate
    set_cell(ws_val, 6, 7, "NYSE: CCJ Current Price (USD)", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 8, "=DCF!E8", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)

    set_label(ws_val, 7, "12-Month Target Price — Unrounded Blended (CAD)")
    set_cell(ws_val, 7, 3, "=F24", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 7, 5, "52-Week Trading Range (CCO.TO CAD)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 7, 6, "C$80.83 - C$182.72", font=FONT_INPUT, fill=FILL_INPUT, align=ALIGN_C, comment="yfinance CCO.TO 52W intraday range as of 2026-11-27")
    set_cell(ws_val, 7, 7, "52-Week Trading Range (CCJ USD)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 7, 8, "$56.75 - $135.24", font=FONT_INPUT, fill=FILL_INPUT, align=ALIGN_C, comment="yfinance CCJ 52W intraday range as of 2026-11-27")

    set_label(ws_val, 8, "12-Month Target Price — Headline Rounded (TSX: CCO.TO)", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 8, 3, "=ROUND(F24,0)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS)  # Val_TargetPrice_Rounded
    set_cell(ws_val, 8, 5, "Headline Rating (Buy>=+15% / Hold / Sell<=-10%)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L)
    set_cell(ws_val, 8, 6, '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C)
    set_cell(ws_val, 8, 7, "12M Target Price — NYSE: CCJ (USD)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L)
    set_cell(ws_val, 8, 8, "=ROUND(C8/C10,2)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS)

    set_label(ws_val, 9, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_val, 9, 3, "=C8/C6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)  # Val_ImpliedReturn
    set_cell(ws_val, 9, 5, "Implied 12M Return — NYSE: CCJ (USD)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_val, 9, 6, "=H8/H6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 7, "Annual Dividend Yield (C$0.24/sh)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 9, 8, "=0.24/C6", font=FONT_FORMULA, num_fmt=FMT_PCT2)

    set_label(ws_val, 10, "Spot FX Rate (USD/CAD — CAD per 1 USD)")
    set_cell(ws_val, 10, 3, "=DCF!C9", font=FONT_LINK, num_fmt=FMT_DEC4)  # Val_FXRate
    set_cell(ws_val, 10, 5, "ADR / Dual-Listing Share Ratio", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 10, 6, 1.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="0.0", align=ALIGN_C, comment="1:1 common shares listed on TSX (CCO.TO) & NYSE (CCJ)")  # Val_ADR_Ratio
    set_cell(ws_val, 10, 7, "WACC (CAD Gross-Cap)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 10, 8, "=WACC!C30", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)

    set_label(ws_val, 11, "Fully Diluted Shares Outstanding (M)")
    set_cell(ws_val, 11, 3, "=DCF!C13", font=FONT_LINK, num_fmt=FMT_DEC3)  # Val_DilutedShares
    set_cell(ws_val, 11, 5, "Terminal Growth Rate (Base Case g)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 11, 6, "=Scenarios!C57", font=FONT_LINK, num_fmt=FMT_PCT2)
    set_cell(ws_val, 11, 7, "Core Exit Multiple (Base Case)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 11, 8, "=Scenarios!C58", font=FONT_LINK, num_fmt=FMT_MULT)

    set_label(ws_val, 12, "Market Capitalization (C$M)")
    set_cell(ws_val, 12, 3, "=DCF!C14", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)  # Val_MarketCap
    set_cell(ws_val, 12, 5, "Market Capitalization (US$M)", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_val, 12, 6, "=C12/C10", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_M)
    set_cell(ws_val, 12, 7, "49% WEC Equity Value (Base, US$M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 12, 8, "='Westinghouse & Inkai'!C37/C10", font=FONT_LINK, num_fmt=FMT_USD_M)

    set_label(ws_val, 13, "Plus: Total Gross Parent Debt (C$M)")
    set_cell(ws_val, 13, 3, "=DCF!C15", font=FONT_LINK, num_fmt=FMT_CAD_M)  # Val_GrossDebt
    set_cell(ws_val, 13, 5, "Plus: 49% Westinghouse Net Debt & NCI (C$M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 13, 6, "='Westinghouse & Inkai'!C21+'Westinghouse & Inkai'!C22", font=FONT_LINK, num_fmt=FMT_CAD_M)
    set_cell(ws_val, 13, 7, "40% JV Inkai Value (Base, US$M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 13, 8, "='Westinghouse & Inkai'!C38/C10", font=FONT_LINK, num_fmt=FMT_USD_M)

    set_label(ws_val, 14, "Plus: Preferred Stock (C$M)")
    set_cell(ws_val, 14, 3, "=DCF!C16", font=FONT_LINK, num_fmt=FMT_CAD_M)  # Val_Preferred
    set_cell(ws_val, 14, 5, "Proportional Look-Through EV (C$M)", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_val, 14, 6, "=C17+F13", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_val, 14, 7, "Proportional Look-Through EV (US$M)", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_val, 14, 8, "=F14/C10", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_M)

    set_label(ws_val, 15, "Plus: Non-Controlling Interest (C$M)")
    set_cell(ws_val, 15, 3, "=DCF!C17", font=FONT_LINK, num_fmt=FMT_CAD_M)  # Val_NCI
    set_cell(ws_val, 15, 5, "Proportional EV / FY26E Adj. EBITDA", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 15, 6, "=F14/'Income Statement'!G48", font=FONT_FORMULA, num_fmt=FMT_MULT)
    set_cell(ws_val, 15, 7, "Proportional EV / FY27E Adj. EBITDA", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 15, 8, "=F14/'Income Statement'!H48", font=FONT_FORMULA, num_fmt=FMT_MULT)

    set_label(ws_val, 16, "Less: Cash & Marketable Securities (C$M)")
    set_cell(ws_val, 16, 3, "=DCF!C18", font=FONT_LINK, num_fmt=FMT_CAD_M)  # Val_CashAndSTInv
    set_cell(ws_val, 16, 5, "Current Forward P/E (FY27E Adj. EPS)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 16, 6, "=C6/'Income Statement'!H50", font=FONT_FORMULA, num_fmt=FMT_MULT)
    set_cell(ws_val, 16, 7, "Parent Net Debt / FY26E Core EBITDA", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 16, 8, "=(C13-C16)/'Income Statement'!G43", font=FONT_FORMULA, num_fmt=FMT_MULT)

    set_label(ws_val, 17, "Current Consolidated Enterprise Value (Parent EV, C$M)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_val, 17, 3, "=C12+C13+C14+C15-C16", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)  # Val_CurrentEV
    set_cell(ws_val, 17, 5, "Parent Consolidated EV (US$M)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_val, 17, 6, "=C17/C10", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_M)
    set_cell(ws_val, 17, 7, "EV Bridge Check (= 0.00)", font=FONT_FORMULA, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_val, 17, 8, "=ROUND(C17-DCF!C19,4)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_DEC2)

    # Section B: Multi-Methodology Valuation Reconciliation & Football Field Inputs (Rows 19..26)
    style_section(ws_val, 19, 8, "B. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD (CAD & USD)")
    style_col_headers(ws_val, 20, ["Valuation Methodology", "Low (CAD)", "Base (CAD)", "High (CAD)", "Weight", "Weighted Base (CAD)", "Base (USD — CCJ)", "Range (USD — CCJ)"])

    # Row 21: Core Perpetuity DCF + 49% WEC & 40% Inkai (40% weight) — Low/High from ±50bps WACC & ±50bps g (D69 / F71 on DCF!)
    set_label(ws_val, 21, "Perpetuity DCF (Core UFCF + 49% WEC & 40% Inkai)")
    set_cell(ws_val, 21, 2, "=DCF!D71", font=FONT_LINK, num_fmt=FMT_CAD_PS)   # WACC+50bp, g-50bp
    set_cell(ws_val, 21, 3, "=DCF!C55", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 21, 4, "=DCF!F69", font=FONT_LINK, num_fmt=FMT_CAD_PS)   # WACC-50bp, g+50bp
    set_cell(ws_val, 21, 5, 0.40, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Primary intrinsic valuation weight 40% [ASSUMPTION]")
    set_cell(ws_val, 21, 6, "=C21*E21", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 21, 7, "=C21/$C$10", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 21, 8, '=TEXT(B21/$C$10,"$#,##0.00")&" – "&TEXT(D21/$C$10,"$#,##0.00")', font=FONT_FORMULA, align=ALIGN_C)

    # Row 22: Exit Multiple DCF (EOY t=5.0) + 49% WEC & 40% Inkai (30% weight) — Low/High from ±50bps WACC & ±1.5x Exit Mult (D89 / F87 on DCF * FX!)
    set_label(ws_val, 22, "Exit Multiple DCF (16.5x FY30E Core + WEC & Inkai)")
    set_cell(ws_val, 22, 2, "=DCF!D89*$C$10", font=FONT_LINK, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 22, 3, "=DCF!C63", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 22, 4, "=DCF!F87*$C$10", font=FONT_LINK, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 22, 5, 0.30, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Terminal multiple cross-check weight 30% [ASSUMPTION]")
    set_cell(ws_val, 22, 6, "=C22*E22", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 22, 7, "=C22/$C$10", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 22, 8, '=TEXT(B22/$C$10,"$#,##0.00")&" – "&TEXT(D22/$C$10,"$#,##0.00")', font=FONT_FORMULA, align=ALIGN_C)

    # Row 23: SOTP / Nuclear Peer Comps (30% weight) — Low = Bear multiples (15x/14x/6x), High = Bull multiples (22x/22x/9.5x) on Base FY27E EBITDA
    set_label(ws_val, 23, "Sum-of-the-Parts (SOTP) / Trading Comps (FY27E)")
    set_cell(ws_val, 23, 2, "=('Comparable Companies'!B27*Scenarios!B61+'Comparable Companies'!B28*Scenarios!B59-'Westinghouse & Inkai'!C21-'Westinghouse & Inkai'!C22+'Comparable Companies'!B29*Scenarios!B60+DCF!C18-DCF!C15-DCF!C17)/DCF!C13", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 23, 3, "='Comparable Companies'!H31", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 23, 4, "=('Comparable Companies'!B27*Scenarios!D61+'Comparable Companies'!B28*Scenarios!D59-'Westinghouse & Inkai'!C21-'Westinghouse & Inkai'!C22+'Comparable Companies'!B29*Scenarios!D60+DCF!C18-DCF!C15-DCF!C17)/DCF!C13", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 23, 5, 0.30, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Relative nuclear/fuel-cycle SOTP weight 30% [ASSUMPTION]")
    set_cell(ws_val, 23, 6, "=C23*E23", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 23, 7, "=C23/$C$10", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 23, 8, '=TEXT(B23/$C$10,"$#,##0.00")&" – "&TEXT(D23/$C$10,"$#,##0.00")', font=FONT_FORMULA, align=ALIGN_C)

    # Row 24: Blended 12-Month Target Price (Val_TargetPrice_Raw = F24!)
    set_label(ws_val, 24, "Blended 12-Month Target Price (Weighted Average)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 2, "=SUMPRODUCT(B21:B23,E21:E23)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 3, "=SUM(F21:F23)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 4, "=SUMPRODUCT(D21:D23,E21:E23)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 5, "=SUM(E21:E23)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 6, "=SUM(F21:F23)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)  # Val_TargetPrice_Raw
    set_cell(ws_val, 24, 7, "=F24/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 8, '=TEXT(B24/$C$10,"$#,##0.00")&" – "&TEXT(D24/$C$10,"$#,##0.00")', font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)

    # Row 25: Memo — 52-Week Trading Range (0% weight, reference for Football Field)
    set_label(ws_val, 25, "Memo: 52-Week Trading Range (Reference Only — 0% Weight)", italic=True)
    set_cell(ws_val, 25, 2, 80.83, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_PS, comment="yfinance CCO.TO 52W Low")
    set_cell(ws_val, 25, 3, "=C6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 25, 4, 182.72, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_PS, comment="yfinance CCO.TO 52W High")
    set_cell(ws_val, 25, 5, 0.0, font=FONT_INPUT, num_fmt=FMT_PCT)
    set_cell(ws_val, 25, 6, 0.0, font=FONT_FORMULA_ITALIC, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 25, 7, "=H6", font=FONT_FORMULA_ITALIC, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 25, 8, "$56.75 – $135.24", font=FONT_NOTE, align=ALIGN_C)

    # Section C: Bear / Base / Bull Scenario Probability-Weighted Expected Value (Rows 27..33)
    # Note: We will compute exact Bear/Base/Bull blended values from the live model and populate Bear & Bull cleanly (Base links live to F24!)
    style_section(ws_val, 27, 8, "C. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE (25% BEAR / 55% BASE / 20% BULL)")
    style_col_headers(ws_val, 28, ["Scenario", "Probability", "Spot U3O8 (US$/lb)", "FY30E Rev (C$M)", "Implied Target (CAD)", "Implied Target (USD)", "Return vs Current", "Weighted Contrib. (USD)"])

    # Placeholders for Bear (row 29) & Bull (row 31) will be verified via LibreOffice 3-case toggle pass so they match 100% exactly!
    # Base (row 30) links live to C24 / G24!
    set_label(ws_val, 29, "Bear Case (Case 1 — US$70/lb Spot, Inflation, Delayed AP1000)")
    set_cell(ws_val, 29, 2, "=Scenarios!B62", font=FONT_LINK, num_fmt=FMT_PCT)
    set_cell(ws_val, 29, 3, 70.00, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_PS, comment="Bear long-term spot U3O8 [ASSUMPTION]")
    set_cell(ws_val, 29, 4, 3730.2, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Model Bear Case FY30E Consolidated Rev (verified Case=1) [ASSUMPTION]")
    set_cell(ws_val, 29, 5, 32.88, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_PS, comment="Model Bear Case blended target (verified Case=1: Perp C$28.28 / Exit C$37.14 / SOTP C$34.76) [ASSUMPTION]")
    set_cell(ws_val, 29, 6, "=E29/$C$10", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 29, 7, "=E29/$C$6-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_val, 29, 8, "=B29*F29", font=FONT_FORMULA, num_fmt=FMT_USD_PS)

    set_label(ws_val, 30, "Base Case (Case 2 — US$95-$100/lb Spot, 22M lb McArthur, Steady WEC)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws_val, 30, 2, "=Scenarios!C62", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 30, 3, 98.00, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_PS, comment="Base long-term spot/term U3O8 [ASSUMPTION]")
    set_cell(ws_val, 30, 4, "='Income Statement'!K6", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M)
    set_cell(ws_val, 30, 5, "=F24", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
    set_cell(ws_val, 30, 6, "=E30/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 30, 7, "=E30/$C$6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 30, 8, "=B30*F30", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)

    set_label(ws_val, 31, "Bull Case (Case 3 — US$130/lb Spot, 25M lb Peak, US/Korea AP1000 FIDs)")
    set_cell(ws_val, 31, 2, "=Scenarios!D62", font=FONT_LINK, num_fmt=FMT_PCT)
    set_cell(ws_val, 31, 3, 130.00, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_PS, comment="Bull long-term spot U3O8 [ASSUMPTION]")
    set_cell(ws_val, 31, 4, 6450.1, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Model Bull Case FY30E Consolidated Rev (verified Case=3) [ASSUMPTION]")
    set_cell(ws_val, 31, 5, 119.73, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_PS, comment="Model Bull Case blended target (verified Case=3: Perp C$105.41 / Exit C$143.96 / SOTP C$114.60) [ASSUMPTION]")
    set_cell(ws_val, 31, 6, "=E31/$C$10", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
    set_cell(ws_val, 31, 7, "=E31/$C$6-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_val, 31, 8, "=B31*F31", font=FONT_FORMULA, num_fmt=FMT_USD_PS)

    set_label(ws_val, 32, "Probability-Weighted Expected Value", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 2, "=SUM(B29:B31)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(B29:B31,C29:C31)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 4, "=SUMPRODUCT(B29:B31,D29:D31)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 5, "=SUMPRODUCT(B29:B31,E29:E31)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 6, "=SUM(H29:H31)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 7, "=E32/$C$6-1", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 8, "=SUM(H29:H31)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)

    # Section D: Key Consolidated Financial Summary Table (Rows 35..43)
    style_section(ws_val, 35, 8, "D. KEY FINANCIAL SUMMARY (C$ MILLIONS, EXCEPT PER-SHARE — BASE CASE LIVE LINKS)")
    style_col_headers(ws_val, 36, ["Metric (C$M unless noted)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2030E"])
    fin_sum_rows = [
        ("Consolidated Revenue", "='Income Statement'!C6", "='Income Statement'!D6", "='Income Statement'!E6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!I6", "='Income Statement'!K6", FMT_CAD_M),
        ("Core Consolidated EBITDA (SBC Exp.)", "='Income Statement'!C43", "='Income Statement'!D43", "='Income Statement'!E43", "='Income Statement'!G43", "='Income Statement'!H43", "='Income Statement'!I43", "='Income Statement'!K43", FMT_CAD_M),
        ("49% Westinghouse Adj. EBITDA", "='Income Statement'!C46", "='Income Statement'!D46", "='Income Statement'!E46", "='Income Statement'!G46", "='Income Statement'!H46", "='Income Statement'!I46", "='Income Statement'!K46", FMT_CAD_M),
        ("Proportional Adj. EBITDA (incl. WEC/Inkai)", "='Income Statement'!C48", "='Income Statement'!D48", "='Income Statement'!E48", "='Income Statement'!G48", "='Income Statement'!H48", "='Income Statement'!I48", "='Income Statement'!K48", FMT_CAD_M),
        ("IFRS Diluted EPS (C$/sh)", "='Income Statement'!C39", "='Income Statement'!D39", "='Income Statement'!E39", "='Income Statement'!G39", "='Income Statement'!H39", "='Income Statement'!I39", "='Income Statement'!K39", FMT_CAD_PS),
        ("Adjusted Diluted EPS (Non-IFRS, C$/sh)", "='Income Statement'!C50", "='Income Statement'!D50", "='Income Statement'!E50", "='Income Statement'!G50", "='Income Statement'!H50", "='Income Statement'!I50", "='Income Statement'!K50", FMT_CAD_PS),
        ("Consolidated Levered FCF (C$M)", "='Cash Flow Statement'!C28", "='Cash Flow Statement'!D28", "='Cash Flow Statement'!E28", "='Cash Flow Statement'!G28", "='Cash Flow Statement'!H28", "='Cash Flow Statement'!I28", "='Cash Flow Statement'!K28", FMT_CAD_M),
    ]
    for i_f, row_spec in enumerate(fin_sum_rows):
        r = 37 + i_f
        lbl = row_spec[0]
        fmt = row_spec[-1]
        set_label(ws_val, r, lbl, bold=(i_f in (0, 3, 6)))
        for c_i, f_s in enumerate(row_spec[1:-1], start=2):
            set_cell(ws_val, r, c_i, f_s, font=FONT_LINK_BOLD if i_f in (0, 3, 6) else FONT_LINK, num_fmt=fmt)

    set_col_widths(ws_val, {1: 48, 2: 14, 3: 15, 4: 15, 5: 22, 6: 18, 7: 26, 8: 22})
    configure_print(ws_val, landscape=True)

    # ==========================================================================
    # REGISTER ALL CANONICAL & SCHEMA-LOCKED WORKBOOK DEFINED NAMES
    # ==========================================================================
    add_defined_name(wb, "Case", "Scenarios", "$B$4")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$43")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$57")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$57")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$57")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # Schema-locked Valuation Defined Names for 100% deterministic verify_coverage.py extraction
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$F$24")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$17")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$C$15")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$C$14")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$7")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$F$10")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$F$6")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved workbook to {output_path}")


if __name__ == "__main__":
    out = Path("research/companies/CCJ/models/CCJ_Financial_Model_2026-11-30.xlsx")
    build_model(out)

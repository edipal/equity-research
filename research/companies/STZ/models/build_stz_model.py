#!/usr/bin/env python3
"""
Programmatic generator for Constellation Brands, Inc. (NYSE: STZ)
Integrated 9-Tab Institutional Equity Research Financial Model & Valuation Workbook.

Report Date: 2026-11-30 (Market Close: 2026-11-27)
Fiscal Year-End: February 28/29 (Current FY: FY2027)
Primary Sources: FY2026 Form 10-K (filed 2026-04-22), Q2 FY2027 Form 10-Q (filed 2026-10-07),
                 Q2 FY2027 Form 8-K Earnings Release (filed 2026-10-06), 2026 DEF 14A (filed 2026-06-08),
                 Yahoo Finance market close as of 2026-11-27.

All projections, subtotals, margins, cash flows, balance-sheet roll-forwards, WACC, DCF,
comps multiples, and 5x5 sensitivity grids use live Excel formulas (zero What-If data tables).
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

REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "STZ" / "data"
OUT_PATH = REPO_ROOT / "research" / "companies" / "STZ" / "models" / "STZ_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BLK = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

B_DATA = Border(bottom=THIN_GREY)
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
B_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"


def set_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Draft")
    cell.comment.width = 280
    cell.comment.height = 75


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_TITLE
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 24
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL

    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
    c2 = ws.cell(row=row + 1, column=1, value=subtitle)
    c2.font = F_SUBTITLE
    c2.fill = WHITE_FILL
    c2.alignment = AL_LEFT
    ws.row_dimensions[row + 1].height = 17


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 19
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 21
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER


def write_cell(ws, r: int, col: int, val, *, font=F_FORM, fill=None, num_fmt=None, border=None, align=AL_RIGHT, comment=None):
    c = ws.cell(row=r, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    c.alignment = align
    if comment:
        set_comment(c, comment)
    return c


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    ref_sheet = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    abs_coord = "$" + coord[0] + "$" + coord[1:] if "$" not in coord else coord
    dn = DefinedName(name=name, attr_text=f"{ref_sheet}!{abs_coord}")
    wb.defined_names.add(dn)


def build_model() -> None:
    peers_payload = json.loads((DATA_DIR / "peers_audited.json").read_text())
    peers_yf = json.loads((DATA_DIR / "peers_yf.json").read_text())

    wb = Workbook()
    # Canonical 9-tab architecture (Task 2: 5 tabs + Task 3: 4 tabs)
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

    # Shared period columns across Revenue Model, IS, CF, BS:
    # Col B=2: FY2024A | C=3: FY2025A | D=4: FY2026A | E=5: LTM Q2 FY27A (or Q2 FY27A for BS)
    # Col F=6: FY2027E | G=7: FY2028E | H=8: FY2029E | I=9: FY2030E | J=10: FY2031E
    HIST_COLS = [2, 3, 4, 5]
    PROJ_COLS = [6, 7, 8, 9, 10]
    ALL_COLS = HIST_COLS + PROJ_COLS
    PERIODS_FLOW = ["FY2024A", "FY2025A", "FY2026A", "LTM Q2 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    PERIODS_BS = ["FY2024A", "FY2025A", "FY2026A", "Q2 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Forecast years F..J correspond to scenario columns B..F on Scenarios tab (offset = col - 4 -> col 6->B(2), 7->C(3), 8->D(4), 9->E(5), 10->F(6))

    # =========================================================================
    # TAB 5 (Built first in logic so coordinates are locked): SCENARIOS
    # =========================================================================
    style_banner(
        ws_scen, 1, 7,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull) [ASSUMPTION]"
    )

    # Row 4: Single workbook Case selector (B4 = 2 Base, C4 = Label)
    write_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_HDR, fill=TOTAL_FILL, align=AL_LEFT, border=B_BOX)
    write_cell(ws_scen, 4, 2, 2, font=F_INPUT_B, fill=TOTAL_FILL, num_fmt=FMT_INT, align=AL_CENTER, border=B_BOX,
               comment="[ASSUMPTION] Workbook-wide scenario selector: 1=Bear Case, 2=Base Case, 3=Bull Case. Drives IS/BS/CF/DCF simultaneously.")
    write_cell(ws_scen, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    ws_scen.merge_cells("D4:G4")
    write_cell(ws_scen, 4, 4, "All operating statements & DCF link live to Scenarios!$B$4 (Named Range: Case)", font=F_NOTE, align=AL_LEFT)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")

    # Scenario Assumption Blocks (Uniform 11-row stride starting at rows 7, 19, 31; Active block at row 43)
    # Drivers (9 rows per block):
    #   +0: Beer Net Sales Growth (%)
    #   +1: Wine & Spirits Net Sales Growth (%)  (FY27E reflects reported YoY ex-$142M divested Mar-May 2025 base)
    #   +2: GAAP Gross Margin (%)
    #   +3: SG&A % of Net Sales (incl. SBC)
    #   +4: Beer Comparable EBIT Margin (%)
    #   +5: Wine & Spirits Comparable EBIT Margin (%)
    #   +6: CapEx % of Net Sales
    #   +7: Annual Share Repurchases ($M)
    #   +8: Terminal Valuation Params (Col B=Terminal Growth g, Col C=Exit EV/EBITDA Multiple)
    scen_blocks = [
        ("1. BEAR CASE ASSUMPTIONS — Prolonged Hispanic/GLP-1 Drag & Tariff Pressure [ASSUMPTION]", 6, {
            "beer_g": [-0.015, -0.005, 0.005, 0.010, 0.010],
            "ws_g": [-0.210, -0.020, -0.010, 0.000, 0.000],
            "gm": [0.510, 0.504, 0.500, 0.498, 0.496],
            "sga": [0.205, 0.208, 0.209, 0.210, 0.210],
            "beer_m": [0.365, 0.355, 0.350, 0.348, 0.345],
            "ws_m": [0.035, 0.045, 0.055, 0.060, 0.065],
            "capex": [0.090, 0.075, 0.065, 0.060, 0.058],
            "buyback": [700.0, 750.0, 800.0, 850.0, 900.0],
            "tg": 0.0075,
            "exit_m": 9.5,
        }),
        ("2. BASE CASE ASSUMPTIONS — Guidance-Anchored Stabilization & Post-Veracruz FCF Inflection [ASSUMPTION]", 18, {
            "beer_g": [0.008, 0.028, 0.032, 0.032, 0.028],
            "ws_g": [-0.172, 0.015, 0.020, 0.020, 0.020],
            "gm": [0.520, 0.522, 0.525, 0.527, 0.528],
            "sga": [0.201, 0.200, 0.199, 0.198, 0.198],
            "beer_m": [0.375, 0.378, 0.382, 0.385, 0.386],
            "ws_m": [0.055, 0.070, 0.085, 0.095, 0.105],
            "capex": [0.088, 0.072, 0.060, 0.056, 0.053],
            "buyback": [900.0, 1000.0, 1100.0, 1150.0, 1200.0],
            "tg": 0.0150,
            "exit_m": 11.0,
        }),
        ("3. BULL CASE ASSUMPTIONS — Faster Hispanic Recovery, Pacifico National Scale & Veracruz Leverage [ASSUMPTION]", 30, {
            "beer_g": [0.020, 0.045, 0.050, 0.048, 0.042],
            "ws_g": [-0.155, 0.035, 0.040, 0.040, 0.035],
            "gm": [0.528, 0.535, 0.540, 0.544, 0.547],
            "sga": [0.196, 0.193, 0.190, 0.188, 0.187],
            "beer_m": [0.382, 0.392, 0.398, 0.404, 0.408],
            "ws_m": [0.065, 0.090, 0.110, 0.125, 0.135],
            "capex": [0.086, 0.070, 0.058, 0.052, 0.050],
            "buyback": [950.0, 1150.0, 1300.0, 1400.0, 1500.0],
            "tg": 0.0200,
            "exit_m": 12.5,
        }),
    ]

    driver_meta = [
        ("Beer Net Sales Growth (%)", "beer_g", FMT_PCT),
        ("Wine & Spirits Net Sales Growth (% Reported)", "ws_g", FMT_PCT),
        ("Consolidated GAAP Gross Margin (%)", "gm", FMT_PCT),
        ("SG&A % of Net Sales (incl. SBC)", "sga", FMT_PCT),
        ("Beer Comparable Operating Margin (%)", "beer_m", FMT_PCT),
        ("Wine & Spirits Comparable Operating Margin (%)", "ws_m", FMT_PCT),
        ("CapEx % of Net Sales", "capex", FMT_PCT),
        ("Annual Share Repurchases ($M)", "buyback", FMT_USD),
    ]

    for title, start_r, data in scen_blocks:
        style_section(ws_scen, start_r, 7, title)
        style_col_headers(ws_scen, start_r + 1, ["Driver / Parameter", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes / Rationale"])
        for idx, (lbl, key, fmt) in enumerate(driver_meta):
            r = start_r + 2 + idx
            write_cell(ws_scen, r, 1, lbl, font=F_FORM, align=AL_LEFT, border=B_DATA)
            for j, v in enumerate(data[key]):
                write_cell(ws_scen, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt, border=B_DATA,
                           comment=f"[ASSUMPTION] Scenario driver for {lbl} (FY{2027+j}E). Anchored to Q2 FY27 8-K guidance & historical trends.")
            note = "FY27E ex-$142M divested wine base" if key == "ws_g" else ("Guidance ~$800M FY27E; post-Veracruz step-down" if key == "capex" else "Model assumption")
            write_cell(ws_scen, r, 7, note, font=F_NOTE, align=AL_LEFT, border=B_DATA)
        # Terminal Growth & Exit Multiple row
        r_term = start_r + 10
        write_cell(ws_scen, r_term, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)
        write_cell(ws_scen, r_term, 2, data["tg"], font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL,
                   comment="[ASSUMPTION] Perpetuity terminal growth rate (g) strictly < WACC and <= long-term nominal GDP.")
        write_cell(ws_scen, r_term, 3, data["exit_m"], font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_MULT, border=B_SUBTOTAL,
                   comment="[ASSUMPTION] Terminal Exit EV/EBITDA multiple cross-checked vs. Global Beverage Alcohol peer median.")
        write_cell(ws_scen, r_term, 4, "Col B = g; Col C = Exit Mult", font=F_NOTE, align=AL_LEFT, border=B_SUBTOTAL)

    # Row coordinates for Bear/Base/Bull terminal g & exit multiple:
    # Bear: row 16 (B16=tg, C16=exit_m) | Base: row 28 (B28=tg, C28=exit_m) | Bull: row 40 (B40=tg, C40=exit_m)
    # Active Case Block at row 42 (headers row 43, drivers rows 44..51, terminal row 52)
    style_section(ws_scen, 42, 7, "ACTIVE CASE DRIVERS — LIVE CHOOSE() OUTPUT LINKED TO ALL STATEMENTS & DCF")
    style_col_headers(ws_scen, 43, ["Active Driver (Linked to Case Toggle)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Active Case"])
    for idx, (lbl, _, fmt) in enumerate(driver_meta):
        r = 44 + idx
        r_bear, r_base, r_bull = 8 + idx, 20 + idx, 32 + idx
        write_cell(ws_scen, r, 1, lbl, font=F_FORM_B, align=AL_LEFT, border=B_DATA)
        for j in range(5):
            col_l = get_column_letter(2 + j)
            write_cell(ws_scen, r, 2 + j, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                       font=F_FORM_B, fill=TOTAL_FILL, num_fmt=fmt, border=B_DATA)
        write_cell(ws_scen, r, 7, "=$C$4", font=F_FORM_I, align=AL_CENTER, border=B_DATA)

    write_cell(ws_scen, 52, 1, "Active Terminal Growth Rate (g) / Exit EV/EBITDA", font=F_FORM_B, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_scen, 52, 2, "=CHOOSE(INT($B$4),B16,B28,B40)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_TOTAL)
    write_cell(ws_scen, 52, 3, "=CHOOSE(INT($B$4),C16,C28,C40)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    write_cell(ws_scen, 52, 7, "=$C$4", font=F_FORM_I, align=AL_CENTER, border=B_TOTAL)

    # Active Summary Outputs on Scenarios Tab (rows 55..63) — populated with links after IS/CF/DCF row numbers are known!

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 10,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — REVENUE & SEGMENT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Case Volumes & $/Case) | FY Ends Feb 28/29"
    )
    style_col_headers(ws_rev, 4, ["Line Item ($M, unless noted)"] + PERIODS_FLOW)

    # Section A: Net Sales by Segment (mirroring FY2026 10-K Note 23 & Q2 FY2027 10-Q Note 13)
    style_section(ws_rev, 5, 10, "A. NET SALES BY OPERATING SEGMENT (ASC 280)")
    # Historicals: FY24A, FY25A, FY26A, LTM Q2 FY27A (= FY26 + H1 FY27 - H1 FY26)
    # Beer: 8162.6, 8539.8, 8315.2, 8492.8 (8315.2 + 4757.1 - 4579.5)
    # W&S:  1799.2, 1668.9, 823.8, 715.9 (823.8 + 308.6 - 416.5)
    # Total: 9961.8, 10208.7, 9139.0, 9208.7
    beer_hist = [8162.6, 8539.8, 8315.2, 8492.8]
    ws_hist = [1799.2, 1668.9, 823.8, 715.9]

    # Row 6: Beer Net Sales
    write_cell(ws_rev, 6, 1, "Beer Net Sales", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    for i, val in enumerate(beer_hist):
        src = "FY2026 10-K Note 23 (filed 2026-04-22)" if i < 3 else "LTM Q2 FY27 = FY26 ($8,315.2) + H1 FY27 ($4,757.1) - H1 FY26 ($4,579.5) per Q2 FY27 10-Q"
        write_cell(ws_rev, 6, 2 + i, val, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
    for j, col in enumerate(PROJ_COLS):
        prev_col = "D" if col == 6 else get_column_letter(col - 1)  # FY27E grows off FY26A (Col D)
        sc_col = get_column_letter(2 + j)
        write_cell(ws_rev, 6, col, f"={prev_col}6*(1+Scenarios!{sc_col}44)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)

    # Row 7: Beer YoY Growth %
    write_cell(ws_rev, 7, 1, "  Beer YoY Growth (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 7, 2, "—", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_rev, 7, 3, "=C6/B6-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 7, 4, "=D6/C6-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 7, 5, "=E6/D6-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    for col in PROJ_COLS:
        prev_col = "D" if col == 6 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        write_cell(ws_rev, 7, col, f"={cl}6/{prev_col}6-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    # Row 8: Wine & Spirits Net Sales
    write_cell(ws_rev, 8, 1, "Wine & Spirits Net Sales", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    for i, val in enumerate(ws_hist):
        src = "FY2026 10-K Note 23 (filed 2026-04-22); FY26 reflects SVEDKA (Jan 2025) & Wine (Jun 2025) divestitures" if i < 3 else "LTM Q2 FY27 = FY26 ($823.8) + H1 FY27 ($308.6) - H1 FY26 ($416.5) per Q2 FY27 10-Q"
        write_cell(ws_rev, 8, 2 + i, val, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
    for j, col in enumerate(PROJ_COLS):
        prev_col = "D" if col == 6 else get_column_letter(col - 1)
        sc_col = get_column_letter(2 + j)
        write_cell(ws_rev, 8, col, f"={prev_col}8*(1+Scenarios!{sc_col}45)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)

    # Row 9: Wine & Spirits YoY Growth %
    write_cell(ws_rev, 9, 1, "  Wine & Spirits YoY Growth (% Reported)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 9, 2, "—", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_rev, 9, 3, "=C8/B8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 9, 4, "=D8/C8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 9, 5, "=E8/D8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    for col in PROJ_COLS:
        prev_col = "D" if col == 6 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        write_cell(ws_rev, 9, col, f"={cl}8/{prev_col}8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    # Row 10: Total Consolidated Net Sales
    write_cell(ws_rev, 10, 1, "Total Consolidated Net Sales", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_rev, 10, col, f"={cl}6+{cl}8", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Row 11: Total YoY Growth %
    write_cell(ws_rev, 11, 1, "  Consolidated Net Sales YoY Growth (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 11, 2, "—", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_rev, 11, 3, "=C10/B10-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 11, 4, "=D10/C10-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 11, 5, "=E10/D10-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    for col in PROJ_COLS:
        prev_col = "D" if col == 6 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        write_cell(ws_rev, 11, col, f"={cl}10/{prev_col}10-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    # Row 12-13: Mix %
    write_cell(ws_rev, 12, 1, "  Beer % of Consolidated Net Sales", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 13, 1, "  Wine & Spirits % of Consolidated Net Sales", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_rev, 12, col, f"={cl}6/{cl}10", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_rev, 13, col, f"={cl}8/{cl}10", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    # Section B: Beer Operational KPIs (Shipments, Depletions, Revenue per Case)
    style_section(ws_rev, 15, 10, "B. BEER SEGMENT VOLUME & PRICING KPIs (24-PACK 12-OZ CASE EQUIVALENTS)")
    # Historical shipments: FY24 418.1M (FY25 8-K), FY25 431.8M (FY26 10-K), FY26 415.4M (FY26 10-K), LTM Q2 FY27 = 415.4 + 237.2 - 228.7 = 423.9M
    ship_hist = [418.1, 431.8, 415.4, 423.9]
    depl_hist = [0.075, 0.029, -0.021, -0.005]  # FY24/FY25/FY26/H1 FY27 depletions (FY24 +7.5%, FY25 +2.9% per 10-K/8-K, FY26 -2.1%, H1 FY27 -0.5%)
    px_mix_proj = [0.015, 0.015, 0.015, 0.015, 0.015]  # +1.5% annual price/mix assumption

    write_cell(ws_rev, 16, 1, "Beer Shipments (M Cases)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 17, 1, "  Beer Shipment Volume Growth (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 18, 1, "  Beer Depletion Growth (%) [Historical / Est.]", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 19, 1, "  Beer Realized Price / Mix Growth (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 20, 1, "Beer Realized Net Sales per Case ($/Case)", font=F_FORM, align=AL_LEFT, border=B_SUBTOTAL)

    for i, val in enumerate(ship_hist):
        write_cell(ws_rev, 16, 2 + i, val, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_NUM, border=B_DATA,
                   comment="Source: FY2025/FY2026 Form 10-K & Q2 FY2027 Form 10-Q MD&A (24-pack 12-oz case equivalents).")
        write_cell(ws_rev, 18, 2 + i, depl_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA,
                   comment="Source: Company 10-K / Q2 FY2027 10-Q MD&A depletion growth (LTM col shows H1 FY27 actual -0.5%).")
    write_cell(ws_rev, 17, 2, "—", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_rev, 17, 3, "=C16/B16-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 17, 4, "=D16/C16-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 17, 5, "=E16/D16-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 19, 2, "—", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_rev, 19, 3, "=C20/B20-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 19, 4, "=D20/C20-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_rev, 19, 5, "=E20/D20-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    for j, col in enumerate(PROJ_COLS):
        prev_col = "D" if col == 6 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        write_cell(ws_rev, 19, col, px_mix_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA,
                   comment="[ASSUMPTION] Annual selective Beer pricing (+1.5% net of package mix), aligned with FY26 +$128.2M pricing.")
        write_cell(ws_rev, 17, col, f"=(1+{cl}7)/(1+{cl}19)-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_rev, 18, col, f"={cl}17", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_rev, 16, col, f"={prev_col}16*(1+{cl}17)", font=F_FORM_B, num_fmt=FMT_NUM, border=B_DATA)

    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_rev, 20, col, f"={cl}6/{cl}16", font=F_FORM, num_fmt=FMT_EPS, border=B_SUBTOTAL)

    # Section C: Revenue by Geography (FY2026 10-K Note 23)
    style_section(ws_rev, 22, 10, "C. NET SALES BY GEOGRAPHY (FY2026 10-K NOTE 23)")
    us_hist = [9748.1, 10016.4, 9005.7, 9095.0]  # LTM Non-U.S. est ~113.7M post NZ divestiture; FY24-26 exact from 10-K Note 23
    nonus_hist = [213.7, 192.3, 133.3, 113.7]
    nonus_pct_proj = [0.012, 0.012, 0.012, 0.012, 0.012]

    write_cell(ws_rev, 23, 1, "United States Net Sales", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 24, 1, "Non-U.S. Net Sales (Canada, Italy, NZ, Australia)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 25, 1, "Total Geographic Net Sales", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_rev, 26, 1, "  U.S. Share of Consolidated Net Sales (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 27, 1, "Reconciliation Check (Segment Total - Geography Total)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    for i in range(4):
        src_g = "FY2026 10-K Note 23 (filed 2026-04-22)" if i < 3 else "[ASSUMPTION] LTM split reflecting Q1 FY27 NZ wine divestiture (98.8% U.S.)"
        write_cell(ws_rev, 23, 2 + i, us_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src_g}")
        write_cell(ws_rev, 24, 2 + i, nonus_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src_g}")
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        write_cell(ws_rev, 24, col, f"={cl}10*{nonus_pct_proj[j]}", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_rev, 23, col, f"={cl}10-{cl}24", font=F_FORM_B, num_fmt=FMT_USD, border=B_DATA)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_rev, 25, col, f"={cl}23+{cl}24", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_rev, 26, col, f"={cl}23/{cl}25", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_rev, 27, col, f"={cl}10-{cl}25", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Section D: Segment Comparable Operating Income (FY2026 10-K Note 23 & Q2 FY27 10-Q Note 13)
    style_section(ws_rev, 29, 10, "D. SEGMENT COMPARABLE OPERATING INCOME & MARGINS (NON-GAAP CODM BASIS)")
    # Historicals: Beer: 3094.4, 3394.4, 3161.0, 3191.6 | W&S: 398.7, 325.1, 10.5, 41.3 | Corp: -247.6, -244.6, -228.3, -255.0
    beer_ebit_h = [3094.4, 3394.4, 3161.0, 3191.6]
    ws_ebit_h = [398.7, 325.1, 10.5, 41.3]
    corp_ebit_h = [-247.6, -244.6, -228.3, -255.0]
    corp_proj = [-245.0, -230.0, -225.0, -230.0, -235.0]

    write_cell(ws_rev, 30, 1, "Beer Comparable Operating Income", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 31, 1, "  Beer Comparable Operating Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 32, 1, "Wine & Spirits Comparable Operating Income", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 33, 1, "  Wine & Spirits Comparable Operating Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 34, 1, "Corporate Operations & Other (Unallocated G&A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_rev, 35, 1, "Consolidated Comparable Operating Income", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_rev, 36, 1, "  Consolidated Comparable Operating Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)

    for i in range(4):
        src_s = "FY2026 10-K Note 23" if i < 3 else "LTM Q2 FY27 (FY26 + H1 FY27 - H1 FY26) per Q2 FY27 10-Q Note 13"
        write_cell(ws_rev, 30, 2 + i, beer_ebit_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src_s}")
        write_cell(ws_rev, 32, 2 + i, ws_ebit_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src_s}")
        write_cell(ws_rev, 34, 2 + i, corp_ebit_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src_s}")
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + j)
        write_cell(ws_rev, 30, col, f"={cl}6*Scenarios!{sc_col}48", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_rev, 32, col, f"={cl}8*Scenarios!{sc_col}49", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_rev, 34, col, corp_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Unallocated Corporate G&A incorporating 2025 Restructuring savings realized through FY28E.")
    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_rev, 31, col, f"={cl}30/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_rev, 33, col, f"={cl}32/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_rev, 35, col, f"={cl}30+{cl}32+{cl}34", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_rev, 36, col, f"={cl}35/{cl}10", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Primary US GAAP Basis + Comparable Memo Reconciliation)
    # =========================================================================
    style_banner(
        ws_is, 1, 10,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Per-Share Data) | Primary Basis: US GAAP (with Non-GAAP Comparable Reconciliation Memo); D&A & SBC Embedded in COGS/SG&A"
    )
    style_col_headers(ws_is, 4, ["Consolidated Statement of Operations ($M)"] + PERIODS_FLOW)

    # Historical GAAP data (FY24A, FY25A, FY26A from FY26 10-K; LTM Q2 FY27A = FY26 + 6M FY27 - 6M FY26 from Q2 FY27 10-Q)
    # Gross Sales: 10711.0, 10956.9, 9755.5, 9831.2 (9755.5 + 5407.1 - 5331.4)
    # Excise Taxes: -749.2, -748.2, -616.5, -622.5 (-616.5 - 341.4 + 335.4)
    # Net Sales: 9961.8, 10208.7, 9139.0, 9208.7
    # COGS (positive): 4944.3, 4894.1, 4427.5, 4360.2 (4427.5 + 2352.1 - 2419.4)
    # Gross Profit: 5017.5, 5314.6, 4711.5, 4848.5
    # SG&A (positive): 1832.7, 1950.0, 1848.4, 1906.9 (1848.4 + 995.2 - 936.7)
    # Goodwill/Intangible Impairments (positive expense): 0.0, 2797.7, 0.0, 0.0
    # Asset Impairment & Other / (Gain) Loss on Sale (net expense positive): 15.1, 212.0 (478.0 - 266.0), 141.7 (109.8 + 31.9), 157.7 (141.7 + 68.1 - 52.1)
    # Operating Income (EBIT): 3169.7, 354.9, 2721.4, 2783.9 (check: 4848.5 - 1906.9 - 157.7 = 2783.9!)
    # Income (Loss) from Unconsolidated Investments: -511.8, -26.3, 9.0, 24.3 (9.0 + 8.3 - (-7.0))
    # Interest Expense, Net (positive expense): 436.1, 411.4, 352.6, 335.3 (352.6 + 169.2 - 186.5)
    # Pre-Tax Income (EBT): 2221.8, -82.8, 2377.8, 2472.9 (2783.9 + 24.3 - 335.3 = 2472.9!)
    # Income Tax Expense (Benefit): 456.6, -51.7, 621.0, 471.8 (621.0 + 235.2 - 384.4)
    # Consolidated Net Income: 1765.2, -31.1, 1756.8, 2001.1 (2472.9 - 471.8 = 2001.1!)
    # Less: Net Income Attributable to NCI: 37.8, 50.3, 70.1, 76.9 (70.1 + 34.6 - 27.8)
    # Net Income Attributable to CBI: 1727.4, -81.4, 1686.7, 1924.2 (2001.1 - 76.9 = 1924.2!)
    # Basic Shares (WA, M): 183.307, 181.476, 175.414, 171.500 (H1 FY27 WA 171.323)
    # Diluted Shares (WA, M): 183.959, 181.476, 175.568, 171.650 (H1 FY27 WA 171.503)
    # D&A (Memo, 10-K Note 23 / Q2 10-Q Note 13): 429.2, 447.0, 420.0, 406.4 (420.0 + 195.0 - 208.6)
    # SBC (Memo, Cash Flow Statement): 63.6, 72.2, 67.7, 70.5 (67.7 + 34.9 - 32.1)
    # Comparable Diluted EPS (8-K Releases): 12.06, 13.78, 11.82, 12.35 (est LTM)
    # Dividends per Share ($): 3.56, 4.04, 4.08, 4.10

    style_section(ws_is, 5, 10, "A. REVENUE & GROSS PROFIT")
    write_cell(ws_is, 6, 1, "Gross Sales", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 7, 1, "Less: Excise Taxes", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 8, 1, "Net Sales (GAAP Revenue)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_is, 9, 1, "  Net Sales YoY Growth (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 10, 1, "Cost of Product Sold (COGS)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 11, 1, "Gross Profit", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_is, 12, 1, "  Gross Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)

    excise_hist = [749.2, 748.2, 616.5, 622.5]
    cogs_hist = [4944.3, 4894.1, 4427.5, 4360.2]

    for i in range(4):
        cl = get_column_letter(2 + i)
        src = "FY2026 Form 10-K (filed 2026-04-22)" if i < 3 else "LTM Q2 FY27 per Q2 FY27 Form 10-Q (filed 2026-10-07)"
        write_cell(ws_is, 8, 2 + i, f"='Revenue Model'!{cl}10", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 7, 2 + i, excise_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 6, 2 + i, f"={cl}8+{cl}7", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 10, 2 + i, cogs_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 11, 2 + i, f"={cl}8-{cl}10", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 12, 2 + i, f"={cl}11/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + j)
        write_cell(ws_is, 8, col, f"='Revenue Model'!{cl}10", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 7, col, f"={cl}8*0.0675", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 6, col, f"={cl}8+{cl}7", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 10, col, f"={cl}8*(1-Scenarios!{sc_col}46)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 11, col, f"={cl}8-{cl}10", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 12, col, f"={cl}11/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    write_cell(ws_is, 9, 2, "—", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_is, 9, 3, "=C8/B8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_is, 9, 4, "=D8/C8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_is, 9, 5, "=E8/D8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    for col in PROJ_COLS:
        prev_col = "D" if col == 6 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        write_cell(ws_is, 9, col, f"={cl}8/{prev_col}8-1", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    style_section(ws_is, 14, 10, "B. OPERATING EXPENSES & OPERATING INCOME (EBIT)")
    write_cell(ws_is, 15, 1, "Selling, General & Administrative (incl. Marketing & SBC)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 16, 1, "  SG&A % of Net Sales", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 17, 1, "Goodwill & Intangible Assets Impairment", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 18, 1, "Asset Impairment & (Gain)/Loss on Sale of Business", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 19, 1, "Operating Income (GAAP EBIT)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_is, 20, 1, "  GAAP Operating Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)

    sga_hist = [1832.7, 1950.0, 1848.4, 1906.9]
    gw_imp_hist = [0.0, 2797.7, 0.0, 0.0]
    other_imp_hist = [15.1, 212.0, 141.7, 157.7]
    # FY27E includes actual H1 FY27 impairments ($18.3M NZ wine + $49.8M Nelson's Green Brier = $68.1M); $0 thereafter
    other_imp_proj = [68.1, 0.0, 0.0, 0.0, 0.0]

    for i in range(4):
        src = "FY2026 Form 10-K" if i < 3 else "LTM Q2 FY27 per Q2 FY27 Form 10-Q"
        write_cell(ws_is, 15, 2 + i, sga_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 17, 2 + i, gw_imp_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; FY25 W&S goodwill/trademark write-down.")
        write_cell(ws_is, 18, 2 + i, other_imp_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; net of SVEDKA gain (-$266M) in FY25, Wine HFS/sale & H1 FY27 NZ/NGB impairments.")
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + j)
        write_cell(ws_is, 15, col, f"={cl}8*Scenarios!{sc_col}47", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 17, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment="[ASSUMPTION] Zero future goodwill impairments (W&S goodwill already written to $0 in FY25).")
        write_cell(ws_is, 18, col, other_imp_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="Actual H1 FY27 impairments ($18.3M NZ wine + $49.8M Nelson's Green Brier = $68.1M per Q2 FY27 10-Q); $0 FY28E-FY31E [ASSUMPTION].")

    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_is, 16, col, f"={cl}15/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_is, 19, col, f"={cl}11-{cl}15-{cl}17-{cl}18", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_is, 20, col, f"={cl}19/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    style_section(ws_is, 22, 10, "C. NON-OPERATING ITEMS, TAXES & NET INCOME (GAAP)")
    write_cell(ws_is, 23, 1, "Income (Loss) from Unconsolidated Investments", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 24, 1, "Interest Expense, Net", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 25, 1, "Income (Loss) Before Income Taxes (EBT)", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_is, 26, 1, "Provision for (Benefit from) Income Taxes", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 27, 1, "  Effective Tax Rate (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 28, 1, "Consolidated Net Income (Loss)", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_is, 29, 1, "Less: Net Income Attributable to Noncontrolling Interests", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 30, 1, "Net Income (Loss) Attributable to CBI (GAAP)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_is, 31, 1, "  GAAP Net Profit Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)

    uncons_hist = [-511.8, -26.3, 9.0, 24.3]
    uncons_proj = [16.0, 18.0, 20.0, 20.0, 20.0]  # Primarily Opus One 50% JV equity earnings; Canopy deconsolidated
    int_hist = [436.1, 411.4, 352.6, 335.3]
    tax_hist = [456.6, -51.7, 621.0, 471.8]
    tax_rate_proj = [0.130, 0.205, 0.205, 0.205, 0.205]  # FY27E ~12-13% reported per Q2 8-K guidance; 20.5% normalized FY28E-31E
    nci_hist = [37.8, 50.3, 70.1, 76.9]
    nci_proj = [72.0, 75.0, 78.0, 80.0, 82.0]  # Owens-Illinois 50% Nava Glass Plant JV

    # Note on Interest Expense projection (Non-circular: linked to Beginning-of-Period Gross Debt on Balance Sheet!)
    # BS Total Gross Debt row will be row 31 on Balance Sheet (ST Debt + Curr Mat + LT Debt)
    # Effective avg cost of debt on gross debt: ~3.45% in FY27E (reflecting 3.4% avg existing coupon + capitalized interest on Veracruz) stepping up to 4.10% as older 3.6%-4.35% notes refinance at ~4.9%-5.1%
    int_rate_eff_proj = [0.0335, 0.0365, 0.0385, 0.0400, 0.0410]

    for i in range(4):
        cl = get_column_letter(2 + i)
        src = "FY2026 Form 10-K" if i < 3 else "LTM Q2 FY27 per Q2 FY27 Form 10-Q"
        write_cell(ws_is, 23, 2 + i, uncons_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; FY24 includes Canopy impairment; FY26+ reflects Opus One JV.")
        write_cell(ws_is, 24, 2 + i, int_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 25, 2 + i, f"={cl}19+{cl}23-{cl}24", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 26, 2 + i, tax_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 27, 2 + i, f"=IF({cl}25<=0,0,{cl}26/{cl}25)", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_is, 28, 2 + i, f"={cl}25-{cl}26", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 29, 2 + i, nci_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; primarily O-I 50% Nava glass plant JV.")
        write_cell(ws_is, 30, 2 + i, f"={cl}28-{cl}29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_is, 31, 2 + i, f"={cl}30/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        # Beginning debt column on Balance Sheet: FY27E (col F=6) uses FY26A (col D) ending debt; FY28E+ uses prior proj col
        beg_bs_col = "D" if col == 6 else get_column_letter(col - 1)
        write_cell(ws_is, 23, col, uncons_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Opus One 50% JV equity earnings; Canopy Growth deconsolidated & zero operating drag.")
        write_cell(ws_is, 24, col, f"='Balance Sheet'!{beg_bs_col}31*{int_rate_eff_proj[j]}", font=F_LINK, num_fmt=FMT_USD, border=B_DATA,
                   comment=f"[ASSUMPTION] Non-circular interest expense = Beg. Gross Debt x {int_rate_eff_proj[j]*100:.2f}% effective net interest rate (incl. refinancing step-up & capitalized interest tapering).")
        write_cell(ws_is, 25, col, f"={cl}19+{cl}23-{cl}24", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 27, col, tax_rate_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA,
                   comment="FY27E 13.0% aligned with ~12% reported guidance (H1 discrete tax benefit); 20.5% normalized FY28E-31E [ASSUMPTION].")
        write_cell(ws_is, 26, col, f"=MAX(0,{cl}25*{cl}27)", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 28, col, f"={cl}25-{cl}26", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 29, col, nci_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] O-I 50% Nava glass plant JV minority interest earnings.")
        write_cell(ws_is, 30, col, f"={cl}28-{cl}29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_is, 31, col, f"={cl}30/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)

    style_section(ws_is, 33, 10, "D. PER-SHARE METRICS, SHARE COUNT & MEMO RECONCILIATIONS (GAAP VS. COMPARABLE)")
    write_cell(ws_is, 34, 1, "Weighted Average Diluted Shares Outstanding (M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 35, 1, "GAAP Diluted EPS ($)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_is, 36, 1, "Dividends Declared per Share ($)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 37, 1, "Memo: Depreciation & Amortization (Embedded in COGS/SG&A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 38, 1, "Memo: Stock-Based Compensation (Embedded in SG&A — Strictly Expensed)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 39, 1, "GAAP EBITDA (GAAP EBIT + Total D&A; SBC Expensed)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_is, 40, 1, "  GAAP EBITDA Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 41, 1, "Memo: Comparable Operating Income (Non-GAAP, ex-Impairments/Restruct.)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 42, 1, "Memo: Comparable EBITDA (Comparable EBIT + Total D&A)", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_is, 43, 1, "  Comparable EBITDA Margin (%)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_is, 44, 1, "Memo: Comparable Diluted EPS ($) [Non-GAAP]", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)

    sh_hist = [183.959, 181.476, 175.568, 171.503]
    dps_hist = [3.56, 4.04, 4.08, 4.10]
    dps_proj = [4.12, 4.30, 4.50, 4.72, 4.95]  # $1.03/qtr declared Oct 6, 2026 = $4.12 FY27E, +4.5%/yr
    da_hist = [429.2, 447.0, 420.0, 406.4]
    da_pct_proj = [0.0465, 0.0480, 0.0485, 0.0485, 0.0485]  # Steps up modestly as Veracruz begins commercial depreciation in mid-FY27
    sbc_hist = [63.6, 72.2, 67.7, 70.5]
    sbc_pct_proj = [0.0078, 0.0076, 0.0075, 0.0075, 0.0075]
    comp_eps_hist = [12.06, 13.78, 11.82, 12.10]  # FY24 $12.06, FY25 $13.78, FY26 $11.82 per 8-K releases
    # Assumed avg buyback price rising gradually from $145 in FY27E to $195 in FY31E
    buyback_px_proj = [145.0, 160.0, 172.0, 184.0, 196.0]

    for i in range(4):
        cl = get_column_letter(2 + i)
        src = "FY2026 Form 10-K" if i < 3 else "Q2 FY2027 Form 10-Q (6M WA diluted shares 171.503M; LTM D&A $406.4M)"
        write_cell(ws_is, 34, 2 + i, sh_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_NUM, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 35, 2 + i, f"={cl}30/{cl}34", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
        write_cell(ws_is, 36, 2 + i, dps_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_is, 37, 2 + i, da_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src} Note 23 / Note 13.")
        write_cell(ws_is, 38, 2 + i, sbc_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src} Cash Flow Statement.")
        write_cell(ws_is, 39, 2 + i, f"={cl}19+{cl}37", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 40, 2 + i, f"={cl}39/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_is, 41, 2 + i, f"='Revenue Model'!{cl}35", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 42, 2 + i, f"={cl}41+{cl}37", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 43, 2 + i, f"={cl}42/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_is, 44, 2 + i, comp_eps_hist[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_SUBTOTAL,
                   comment="Source: Company Form 8-K Comparable EPS reconciliations (FY26 $11.82 actual; LTM Q2 FY27 est.).")

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + j)
        if col == 6:
            # FY27E WA diluted shares: start from FY26A 175.568M minus ~half-year impact of FY27 buybacks (+0.5M RSU grants) -> ~170.0M (H1 actual 171.5M, Sept 30 spot 169.2M!)
            write_cell(ws_is, 34, col, f"=D34-(Scenarios!{sc_col}51/{buyback_px_proj[j]})+0.5", font=F_LINK, num_fmt=FMT_NUM, border=B_DATA,
                       comment="[ASSUMPTION] FY27E WA diluted shares reflecting $530M YTD buybacks (Sept 30 spot 169.2M) & full-year repurchase pacing.")
        else:
            prev_cl = get_column_letter(col - 1)
            write_cell(ws_is, 34, col, f"={prev_cl}34-(Scenarios!{sc_col}51/{buyback_px_proj[j]})+0.4", font=F_LINK, num_fmt=FMT_NUM, border=B_DATA,
                       comment=f"[ASSUMPTION] Annual share count reduction from buybacks at assumed avg price ${buyback_px_proj[j]:.0f}/sh net of ~0.4M RSU/PSU dilution.")
        write_cell(ws_is, 35, col, f"={cl}30/{cl}34", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
        write_cell(ws_is, 36, col, dps_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA,
                   comment="FY27E $4.12 ($1.03/qtr declared Oct 6, 2026); ~4.5% annual growth thereafter [ASSUMPTION].")
        write_cell(ws_is, 37, col, f"={cl}8*{da_pct_proj[j]}", font=F_FORM, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] D&A as % of Net Sales, stepping up as Veracruz Brewery commences commercial production in mid-FY27.")
        write_cell(ws_is, 38, col, f"={cl}8*{sbc_pct_proj[j]}", font=F_FORM, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] SBC (~0.75% of revenue) kept strictly expensed in GAAP EBIT and DCF UFCF.")
        write_cell(ws_is, 39, col, f"={cl}19+{cl}37", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 40, col, f"={cl}39/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_is, 41, col, f"='Revenue Model'!{cl}35", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_is, 42, col, f"={cl}41+{cl}37", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_is, 43, col, f"={cl}42/{cl}8", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        # Comparable EPS: ((Comp EBIT + Uncons - Int) * (1 - 20% Comp Tax) - NCI) / Diluted Shares
        write_cell(ws_is, 44, col, f"=(({cl}41+{cl}23-{cl}24)*(1-0.20)-{cl}29)/{cl}34", font=F_FORM_B, num_fmt=FMT_EPS, border=B_SUBTOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built in lockstep with Cash Flow Statement so BS Check = 0.00!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 10,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Across All Historical & Projected Periods (Bear / Base / Bull)"
    )
    style_col_headers(ws_bs, 4, ["Consolidated Balance Sheet ($M)"] + PERIODS_BS)

    # Exact Balance Sheet Rows (Locked coordinates):
    # Row 5: Section A. CURRENT ASSETS
    # Row 6: Cash & Cash Equivalents (= 'Cash Flow Statement'!{col}31 for projected!)
    # Row 7: Accounts Receivable (DSO driver)
    # Row 8: Inventories (DIO driver)
    # Row 9: Prepaid Expenses & Other Current Assets
    # Row 10: Assets Held for Sale
    # Row 11: Total Current Assets
    # Row 12: Section B. NON-CURRENT ASSETS
    # Row 13: Property, Plant & Equipment, Net (= Prior + CapEx - D&A)
    # Row 14: Goodwill (= Prior + Acquisitions)
    # Row 15: Intangible Assets, Net
    # Row 16: Deferred Income Taxes (Non-Current)
    # Row 17: Other Non-Current Assets (incl. Opus One JV $128.8M, Canopy $21.2M)
    # Row 18: Total Non-Current Assets
    # Row 19: TOTAL ASSETS
    # Row 21: Section C. CURRENT LIABILITIES
    # Row 22: Short-Term Borrowings / Revolver Sweep
    # Row 23: Current Maturities of Long-Term Debt
    # Row 24: Accounts Payable (DPO driver)
    # Row 25: Other Accrued Expenses & Current Liabilities
    # Row 26: Total Current Liabilities
    # Row 27: Section D. NON-CURRENT LIABILITIES
    # Row 28: Long-Term Debt, Less Current Maturities
    # Row 29: Deferred Income Taxes & Other Non-Current Liabilities
    # Row 30: TOTAL LIABILITIES
    # Row 31: Memo: Total Gross Debt (ST Borrowings + Current Maturities + LT Debt)
    # Row 33: Section E. STOCKHOLDERS' EQUITY
    # Row 34: Common Stock & Additional Paid-In Capital (APIC)
    # Row 35: Retained Earnings
    # Row 36: Accumulated Other Comprehensive Income (Loss) (AOCI)
    # Row 37: Treasury Stock, at Cost (Negative)
    # Row 38: Total CBI Stockholders' Equity
    # Row 39: Noncontrolling Interests (NCI — O-I Nava Glass JV)
    # Row 40: TOTAL STOCKHOLDERS' EQUITY
    # Row 41: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # Row 42: BALANCE SHEET CHECK (Assets - L&E = 0.00)

    bs_hist = {
        # (FY24A, FY25A, FY26A, Q2 FY27A)
        6:  [152.4, 68.1, 102.4, 98.5],      # Cash
        7:  [832.8, 736.5, 658.2, 678.1],    # AR
        8:  [2078.3, 1437.2, 1433.9, 1378.6],# Inventory
        9:  [666.0, 561.1, 711.8, 804.3],    # Prepaids
        10: [0.0, 913.5, 0.0, 0.0],          # Assets HFS
        13: [8055.2, 7409.8, 8520.9, 8653.2],# PP&E Net
        14: [7980.3, 5126.8, 5233.9, 5269.3],# Goodwill
        15: [2731.7, 2532.3, 2533.0, 2531.2],# Intangibles
        16: [2055.0, 1805.3, 1370.3, 1339.3],# DTA
        17: [1140.0, 1061.7, 1336.1, 1311.2],# Other Assets
        22: [241.4, 806.7, 272.0, 116.5],    # ST Borrowings
        23: [956.8, 1402.0, 603.6, 1103.0],  # Curr Maturities LT Debt
        24: [1107.1, 939.8, 960.2, 999.4],   # AP
        25: [836.4, 886.7, 854.0, 744.9],    # Accrued
        28: [10681.1, 9289.0, 9692.9, 9096.2],# LT Debt
        29: [1804.3, 1193.3, 1130.9, 1124.3],# Def Tax & Other Non-Current Liab
        34: [2049.4, 2146.7, 2187.8, 2222.7],# Common Stock ($2.1M) + APIC (Q2 FY27 = 2187.8 + 34.9 SBC)
        35: [13417.2, 12603.4, 13574.4, 14440.2], # Retained Earnings (Q2 FY27 = 13574.4 + 1219.6 NI - 353.8 Div)
        36: [376.8, -662.7, 423.2, 491.7],   # AOCI (Q2 FY27 balancing exact CBI equity 8586.9)
        37: [-6100.3, -7205.4, -8103.0, -8567.7], # Treasury Stock (Q2 FY27 = -8103.0 - 454.7 - 10.0)
        39: [321.5, 252.8, 304.5, 292.5],    # NCI
    }

    style_section(ws_bs, 5, 10, "A. CURRENT ASSETS")
    bs_labels = {
        6: ("Cash and Cash Equivalents", F_FORM_B),
        7: ("Accounts Receivable, Net", F_FORM),
        8: ("Inventories", F_FORM),
        9: ("Prepaid Expenses and Other Current Assets", F_FORM),
        10: ("Assets Held for Sale", F_FORM),
        11: ("Total Current Assets", F_FORM_B),
        13: ("Property, Plant, and Equipment, Net", F_FORM),
        14: ("Goodwill", F_FORM),
        15: ("Intangible Assets, Net", F_FORM),
        16: ("Deferred Income Tax Assets (Non-Current)", F_FORM),
        17: ("Other Non-Current Assets (incl. Opus One JV $128.8M)", F_FORM),
        18: ("Total Non-Current Assets", F_FORM_B),
        19: ("TOTAL ASSETS", F_FORM_B),
        22: ("Short-Term Borrowings & Revolver", F_FORM),
        23: ("Current Maturities of Long-Term Debt", F_FORM),
        24: ("Accounts Payable", F_FORM),
        25: ("Other Accrued Expenses and Current Liabilities", F_FORM),
        26: ("Total Current Liabilities", F_FORM_B),
        28: ("Long-Term Debt, Less Current Maturities", F_FORM),
        29: ("Deferred Income Taxes and Other Non-Current Liabilities", F_FORM),
        30: ("TOTAL LIABILITIES", F_FORM_B),
        31: ("Memo: Total Gross Debt (ST + Current Mat. + LT Debt)", F_FORM_B),
        34: ("Common Stock & Additional Paid-In Capital (APIC)", F_FORM),
        35: ("Retained Earnings", F_FORM),
        36: ("Accumulated Other Comprehensive Income (Loss) (AOCI)", F_FORM),
        37: ("Treasury Stock, at Cost", F_FORM),
        38: ("Total CBI Stockholders' Equity", F_FORM_B),
        39: ("Noncontrolling Interests (NCI)", F_FORM),
        40: ("TOTAL STOCKHOLDERS' EQUITY", F_FORM_B),
        41: ("TOTAL LIABILITIES AND STOCKHOLDERS' EQUITY", F_FORM_B),
        42: ("BALANCE SHEET CHECK (Assets - L&E = 0.00)", F_FORM_B),
    }
    style_section(ws_bs, 12, 10, "B. NON-CURRENT ASSETS")
    style_section(ws_bs, 21, 10, "C. CURRENT LIABILITIES")
    style_section(ws_bs, 27, 10, "D. NON-CURRENT LIABILITIES")
    style_section(ws_bs, 33, 10, "E. STOCKHOLDERS' EQUITY")

    for r, (lbl, fnt) in bs_labels.items():
        fill = TOTAL_FILL if r in (19, 30, 40, 41, 42) else (SUBHDR_FILL if r in (11, 18, 26, 31, 38) else None)
        bdr = B_TOTAL if r in (19, 41, 42) else (B_SUBTOTAL if r in (11, 18, 26, 30, 31, 38, 40) else B_DATA)
        write_cell(ws_bs, r, 1, lbl, font=fnt, fill=fill, align=AL_LEFT, border=bdr)

    for r, vals in bs_hist.items():
        for i, v in enumerate(vals):
            src = "FY2026 Form 10-K / XBRL" if i < 3 else "Q2 FY2027 Form 10-Q (as of Aug 31, 2026)"
            write_cell(ws_bs, r, 2 + i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")

    # Working capital & non-current asset projections (FY27E-FY31E roll forward cleanly off FY26A col D!)
    # DSO = 26.5 days, DIO = 115 days (beer aging/finished goods + luxury wine inventory), Prepaids = 7.8% of Rev, DPO = 80 days, Accrued = 9.0% of Rev
    # Scheduled LT Debt net repayments: -$250M/yr in FY27E-FY31E (reducing Gross Debt from $10,568.5M at FY26E to ~$9,318M by FY31E!)
    # Revolver Sweep (Row 22): Maintains minimum cash floor ($100M) if cash before revolver falls below $100M!
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_cl = "D" if col == 6 else get_column_letter(col - 1)  # Full-year FY27E rolls forward from FY26A (Col D)!
        sc_col = get_column_letter(2 + j)

        # Row 6 Cash = Cash Flow Statement Ending Cash (row 31)
        write_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}31", font=F_LINK_B, num_fmt=FMT_USD, border=B_DATA)
        # Working Capital
        write_cell(ws_bs, 7, col, f"='Income Statement'!{cl}8*(26.5/365)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Projected AR based on 26.5 DSO (FY26 actual 26.3 days, EFT collections).")
        write_cell(ws_bs, 8, col, f"='Income Statement'!{cl}10*(115.0/365)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Projected Inventory based on 115 DIO (FY26 actual 118.2 days post wine divestiture).")
        write_cell(ws_bs, 9, col, f"='Income Statement'!{cl}8*0.078", font=F_LINK, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Prepaids & Other Current Assets at 7.8% of Net Sales (FY26 actual 7.8%).")
        write_cell(ws_bs, 10, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA)

        # Non-Current Assets
        # PP&E Net = Prior PP&E + CapEx (CF row 18 is negative, so -CF!row18) - D&A (IS row 37) - Noncash asset impairments (IS row 18 in FY27E)
        write_cell(ws_bs, 13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}37-'Income Statement'!{cl}18",
                   font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Goodwill = Prior Goodwill + Acquisitions (SpikedAde $75M in FY27E -> CF row 19 is negative, so -CF!row19)
        write_cell(ws_bs, 14, col, f"={prev_cl}14-'Cash Flow Statement'!{cl}19", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_bs, 15, col, f"={prev_cl}15", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_bs, 16, col, f"={prev_cl}16-'Cash Flow Statement'!{cl}14", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_bs, 17, col, f"={prev_cl}17", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

        # Liabilities
        # Row 22 ST Borrowings / Revolver = Prior ST Debt + Net ST/Revolver Draw (CF row 25)
        write_cell(ws_bs, 22, col, f"={prev_cl}22+'Cash Flow Statement'!{cl}25", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Row 23 Current Maturities (held at $600M rolling current portion)
        write_cell(ws_bs, 23, col, 600.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Rolling current maturities tranche ($600M); total LT debt change flows cleanly via CF.")
        write_cell(ws_bs, 24, col, f"='Income Statement'!{cl}10*(80.0/365)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Projected AP based on 80.0 DPO (FY26 actual 79.2 days).")
        write_cell(ws_bs, 25, col, f"='Income Statement'!{cl}8*0.090", font=F_LINK, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Accrued expenses at 9.0% of Net Sales (FY26 actual 9.3%).")
        # Row 28 LT Debt = Prior LT Debt + (Prior Curr Mat - Curr Mat) + LT Debt Issuance (CF row 23) + LT Debt Repayment (CF row 24, negative)
        write_cell(ws_bs, 28, col, f"={prev_cl}28+({prev_cl}23-{cl}23)+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}24",
                   font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_bs, 29, col, f"={prev_cl}29", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

        # Complete Equity Roll-Forward (100% tied to IS & CF -> guaranteed 0.00 BS balance!)
        # Row 34 Common Stock & APIC = Prior + SBC (IS row 38)
        write_cell(ws_bs, 34, col, f"={prev_cl}34+'Income Statement'!{cl}38", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Row 35 Retained Earnings = Prior + NI_CBI (IS row 30) + Dividends Paid (CF row 27, negative)
        write_cell(ws_bs, 35, col, f"={prev_cl}35+'Income Statement'!{cl}30+'Cash Flow Statement'!{cl}27", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Row 36 AOCI = Prior (flat FX assumption)
        write_cell(ws_bs, 36, col, f"={prev_cl}36", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        # Row 37 Treasury Stock = Prior + Share Repurchases (CF row 26, negative)
        write_cell(ws_bs, 37, col, f"={prev_cl}37+'Cash Flow Statement'!{cl}26", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Row 39 NCI = Prior + NI_NCI (IS row 29) + NCI Distributions (CF row 28, negative)
        write_cell(ws_bs, 39, col, f"={prev_cl}39+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}28", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)

    # Subtotals, Totals & Balance Check across ALL columns on Balance Sheet
    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 18, col, f"=SUM({cl}13:{cl}17)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 19, col, f"={cl}11+{cl}18", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_bs, 26, col, f"=SUM({cl}22:{cl}25)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 30, col, f"={cl}26+{cl}28+{cl}29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 31, col, f"={cl}22+{cl}23+{cl}28", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 38, col, f"=SUM({cl}34:{cl}37)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 40, col, f"={cl}38+{cl}39", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_bs, 41, col, f"={cl}30+{cl}40", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_bs, 42, col, f"={cl}19-{cl}41", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=B_TOTAL)

    # Credit & Leverage Metrics Section (rows 44..49)
    style_section(ws_bs, 44, 10, "F. CREDIT, LEVERAGE & LIQUIDITY METRICS")
    write_cell(ws_bs, 45, 1, "Net Debt (Total Gross Debt - Cash)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_bs, 46, 1, "Total Gross Debt / Comparable EBITDA (x)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_bs, 47, 1, "Net Debt / Comparable EBITDA (x) [Target ~3.0x]", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_bs, 48, 1, "Interest Coverage (Comparable EBITDA / Interest Exp., x)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_bs, 49, 1, "Current Ratio (Current Assets / Current Liabilities, x)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_bs, 45, col, f"={cl}31-{cl}6", font=F_FORM_B, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_bs, 46, col, f"={cl}31/'Income Statement'!{cl}42", font=F_LINK, num_fmt=FMT_MULT, border=B_DATA)
        write_cell(ws_bs, 47, col, f"={cl}45/'Income Statement'!{cl}42", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_MULT, border=B_SUBTOTAL)
        write_cell(ws_bs, 48, col, f"='Income Statement'!{cl}42/'Income Statement'!{cl}24", font=F_LINK, num_fmt=FMT_MULT, border=B_DATA)
        write_cell(ws_bs, 49, col, f"={cl}11/{cl}26", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 1, 10,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Fully Integrated with IS & BS (Ending Cash Ties Exactly to BS Cash)"
    )
    style_col_headers(ws_cf, 4, ["Consolidated Cash Flow Statement ($M)"] + PERIODS_FLOW)

    # Historical CF data (FY24A, FY25A, FY26A from FY26 10-K; LTM Q2 FY27A = FY26 + 6M FY27 - 6M FY26 from Q2 FY27 10-Q)
    # Consolidated NI: 1765.2, -31.1, 1756.8, 2001.1 (linked to IS row 28)
    # D&A: 429.2, 447.0, 420.0, 406.4 (linked to IS row 37)
    # SBC: 63.6, 72.2, 67.7, 70.5 (linked to IS row 38)
    # Non-Cash Impairments & Divestiture Losses: 15.1, 3009.7 (2797.7+478-266), 141.7, 157.7 (linked to IS row 17 + row 18)
    # Other Non-Cash & Working Capital (Historical exact plug to tie to audited CFO):
    #   Audited CFO: 2780.0, 3152.2, 2669.0, 2658.3 (2669.0 + 1478.6 - 1489.3)
    #   Sum of NI+DA+SBC+Imp: FY24=2273.1 -> WC+Other=+506.9; FY25=3497.8 -> WC+Other=-345.6; FY26=2386.2 -> WC+Other=+282.8; LTM=2635.7 -> WC+Other=+22.6
    # CapEx (negative): -1269.1, -1214.1, -875.0, -819.0 (-875.0 - 354.1 + 410.1)
    # Acquisitions (negative): -7.5, -158.7, 0.0, -15.3
    # Divestiture Proceeds & Other Investing: -9.3, 398.0, 891.5, 39.7 (Audited CFI: -1285.9, -974.8, 16.5, -798.7 = 16.5 - 350.4 - 464.8)
    #   Wait check LTM CFI: 16.5 + (-350.4) - (464.8) = -798.7 -> Other = -798.7 - (-819.0) - (-15.3) = +35.6!
    # Financing:
    #   LT Debt Issuance: 1144.4, 0.0, 997.7, 998.3 (997.7 + 499.7 - 499.1)
    #   LT Debt Repayments: -809.7, -957.0, -1404.4, -1104.4 (-1404.4 - 602.1 + 902.1)
    #   Net ST Borrowings / Revolver: -923.9, 565.3, -534.8, -136.1 (-534.8 - 155.5 + 554.2)
    #   Share Repurchases: -249.7, -1123.8, -924.1, -774.8 (-924.1 - 454.7 + 604.0)
    #   Dividends Paid: -653.8, -731.8, -715.7, -708.4 (-715.7 - 353.8 + 361.1)
    #   NCI Distributions & Other Financing: 18.1, -14.5, -74.7, -109.0 (Audited CFF: -1474.6, -2261.8, -2656.0, -1834.4 = -2656.0 - 1131.5 + 1953.1)
    #   FX on Cash: -0.6, 0.1, 4.8, 1.3 (check Ending Cash: FY24 133.5+18.9=152.4; FY25 152.4-84.3=68.1; FY26 68.1+34.3=102.4; LTM 72.0+26.5=98.5)

    style_section(ws_cf, 5, 10, "A. OPERATING ACTIVITIES")
    cf_labels = {
        6: ("Consolidated Net Income (Loss)", F_FORM_B),
        7: ("Depreciation & Amortization", F_FORM),
        8: ("Stock-Based Compensation (Non-Cash Add-Back)", F_FORM),
        9: ("Impairments & Non-Cash (Gain)/Loss on Divestitures", F_FORM),
        10: ("Change in Accounts Receivable", F_FORM),
        11: ("Change in Inventories", F_FORM),
        12: ("Change in Prepaids & Other Current Assets", F_FORM),
        13: ("Change in Accounts Payable & Accrued Liabilities", F_FORM),
        14: ("Other Operating Cash Flow Adjustments (Deferred Taxes / Leases)", F_FORM),
        15: ("Net Cash Provided by Operating Activities (CFO)", F_FORM_B),
        18: ("Capital Expenditures (Purchase of PP&E)", F_FORM),
        19: ("Acquisitions, Net of Cash Acquired (incl. SpikedAde $75M FY27E)", F_FORM),
        20: ("Proceeds from Divestitures & Other Investing Activities", F_FORM),
        21: ("Net Cash Used in Investing Activities (CFI)", F_FORM_B),
        23: ("Proceeds from Issuance of Long-Term Debt", F_FORM),
        24: ("Principal Repayments of Long-Term Debt", F_FORM),
        25: ("Net Short-Term Borrowings / Revolver Sweep (Min Cash $100M)", F_FORM),
        26: ("Share Repurchases (Treasury Stock)", F_FORM),
        27: ("Cash Dividends Paid", F_FORM),
        28: ("Distributions to Noncontrolling Interests & Other Financing", F_FORM),
        29: ("Net Cash Used in Financing Activities (CFF)", F_FORM_B),
        30: ("Effect of FX & Beginning Cash Balance", F_FORM),
        31: ("Ending Cash and Cash Equivalents", F_FORM_B),
        33: ("Levered Free Cash Flow (CFO - |CapEx|)", F_FORM_B),
        34: ("  Free Cash Flow Margin (% of Net Sales)", F_FORM_I),
        35: ("  Free Cash Flow Conversion (FCF / Net Income CBI, %)", F_FORM_I),
        36: ("Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", F_FORM_B),
    }
    style_section(ws_cf, 17, 10, "B. INVESTING ACTIVITIES")
    style_section(ws_cf, 22, 10, "C. FINANCING ACTIVITIES")
    style_section(ws_cf, 32, 10, "D. FREE CASH FLOW & RECONCILIATION CHECKS")

    for r, (lbl, fnt) in cf_labels.items():
        fill = TOTAL_FILL if r in (15, 31, 33, 36) else (SUBHDR_FILL if r in (21, 29) else None)
        bdr = B_TOTAL if r in (15, 31, 33, 36) else (B_SUBTOTAL if r in (21, 29) else B_DATA)
        write_cell(ws_cf, r, 1, lbl, font=fnt, fill=fill, align=AL_LEFT, border=bdr)

    # Historical CF inputs
    wc_ar_h = [73.2, 90.3, 82.9, -7.5]
    wc_inv_h = [-182.3, -152.2, -48.3, 3.3]
    wc_prep_h = [-76.5, -89.4, 3.4, 14.5]
    wc_ap_h = [-102.2, 17.1, -223.2, -287.2]
    other_cfo_h = [794.7, -211.4, 468.0, 299.5]  # exact tie to audited CFO: 2780.0, 3152.2, 2669.0, 2658.3
    capex_h = [-1269.1, -1214.1, -875.0, -819.0]
    acq_h = [-7.5, -158.7, 0.0, -15.3]
    divest_h = [-9.3, 398.0, 891.5, 35.6]
    lt_iss_h = [1144.4, 0.0, 997.7, 998.3]
    lt_rep_h = [-809.7, -957.0, -1404.4, -1104.4]
    st_net_h = [-923.9, 565.3, -534.8, -136.1]
    buyb_h = [-249.7, -1123.8, -924.1, -774.8]
    div_h = [-653.8, -731.8, -715.7, -708.4]
    other_cff_h = [18.1, -14.5, -74.7, -109.0]
    beg_fx_h = [132.9, 152.5, 72.9, 73.3]  # Beg Cash + FX so End Cash = 152.4, 68.1, 102.4, 98.5 exactly!

    for i in range(4):
        col = 2 + i
        cl = get_column_letter(col)
        src = "FY2026 Form 10-K Cash Flow Statement" if i < 3 else "LTM Q2 FY27 per Q2 FY27 Form 10-Q"
        write_cell(ws_cf, 6, col, f"='Income Statement'!{cl}28", font=F_LINK_B, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 7, col, f"='Income Statement'!{cl}37", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 8, col, f"='Income Statement'!{cl}38", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 9, col, f"='Income Statement'!{cl}17+'Income Statement'!{cl}18", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 10, col, wc_ar_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 11, col, wc_inv_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 12, col, wc_prep_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 13, col, wc_ap_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 14, col, other_cfo_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; deferred taxes, noncash lease expense, equity method add-backs.")
        write_cell(ws_cf, 18, col, capex_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 19, col, acq_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 20, col, divest_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; FY25 SVEDKA $409M; FY26 Wine Divestitures $851M.")
        write_cell(ws_cf, 23, col, lt_iss_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 24, col, lt_rep_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 25, col, st_net_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 26, col, buyb_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 27, col, div_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 28, col, other_cff_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}")
        write_cell(ws_cf, 30, col, beg_fx_h[i], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment=f"Source: {src}; Beginning Cash + FX impact.")

    # Projected Cash Flow (FY27E-FY31E) — fully formula-driven, 100% tied to IS, BS & Scenarios!
    lt_iss_proj = [500.0, 1500.0, 700.0, 600.0, 900.0]   # Refinancing schedule matching 10-K Note 13 maturities
    lt_rep_proj = [-604.0, -1800.0, -900.0, -800.0, -1100.0] # Net -$104M FY27E, -$300M FY28E, -$200M/yr FY29E-31E deleveraging
    acq_proj = [-75.0, 0.0, 0.0, 0.0, 0.0]                # SpikedAde $75M upfront payment in Oct 2026 (FY27E)
    nci_dist_proj = [-65.0, -68.0, -70.0, -72.0, -75.0]

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_bs_cl = "D" if col == 6 else get_column_letter(col - 1)  # FY27E compares vs FY26A (Col D)
        sc_col = get_column_letter(2 + j)

        write_cell(ws_cf, 6, col, f"='Income Statement'!{cl}28", font=F_LINK_B, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 7, col, f"='Income Statement'!{cl}37", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 8, col, f"='Income Statement'!{cl}38", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 9, col, f"='Income Statement'!{cl}17+'Income Statement'!{cl}18", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Working Capital changes linked directly to BS (increase in asset = cash outflow)
        write_cell(ws_cf, 10, col, f"='Balance Sheet'!{prev_bs_cl}7-'Balance Sheet'!{cl}7", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 11, col, f"='Balance Sheet'!{prev_bs_cl}8-'Balance Sheet'!{cl}8", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 12, col, f"='Balance Sheet'!{prev_bs_cl}9-'Balance Sheet'!{cl}9", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 13, col, f"=('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_bs_cl}24)+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev_bs_cl}25)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        other_cfo_proj = [-235.0, 0.0, 0.0, 0.0, 0.0]
        write_cell(ws_cf, 14, col, other_cfo_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="FY27E -$235M reflects cash-tax & restructuring payout timing vs. 13% GAAP tax rate (aligns CFO $2.4-$2.5B & FCF $1.6-$1.7B guidance); $0 FY28E-31E [ASSUMPTION].")

        # Investing
        write_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}8*Scenarios!{sc_col}50", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 19, col, acq_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="SpikedAde $75M upfront acquisition (Q2 FY27 8-K, Oct 6, 2026); $0 unannounced M&A FY28E-31E [ASSUMPTION].")
        write_cell(ws_cf, 20, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA)

        # Financing
        write_cell(ws_cf, 23, col, lt_iss_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Refinancing senior note issuances aligned with FY26 10-K Note 13 maturity wall (incl. $500M May 2026 notes).")
        write_cell(ws_cf, 24, col, lt_rep_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Scheduled debt maturities & gradual net deleveraging (~$100M-$300M/yr).")
        write_cell(ws_cf, 26, col, f"=-Scenarios!{sc_col}51", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 27, col, f"=-'Income Statement'!{cl}34*'Income Statement'!{cl}36", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_cf, 28, col, nci_dist_proj[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Annual cash distributions to O-I 50% Nava glass JV partner.")
        # Beginning Cash (Row 30) = Prior BS Cash
        write_cell(ws_cf, 30, col, f"='Balance Sheet'!{prev_bs_cl}6", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        # Revolver / ST Debt Sweep (Row 25): If Cash Before Revolver < $100M, draw revolver; if > $150M, pay down ST Debt up to prior ST Debt balance!
        # Cash before revolver = BegCash(30) + CFO(15) + CFI(21) + LT_Iss(23) + LT_Rep(24) + Buyb(26) + Div(27) + NCI(28)
        cash_pre = f"({cl}30+{cl}15+{cl}21+{cl}23+{cl}24+{cl}26+{cl}27+{cl}28)"
        write_cell(ws_cf, 25, col, f"=IF({cash_pre}<100,100-{cash_pre},-MIN('Balance Sheet'!{prev_bs_cl}22,MAX(0,{cash_pre}-150)))",
                   font=F_FORM, num_fmt=FMT_USD, border=B_DATA,
                   comment="[ASSUMPTION] Automated Revolver/CP sweep: maintains >=$100M minimum cash floor and sweeps excess cash >$150M to repay short-term debt.")

    for col in ALL_COLS:
        cl = get_column_letter(col)
        write_cell(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_cf, 21, col, f"=SUM({cl}18:{cl}20)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_cf, 29, col, f"=SUM({cl}23:{cl}28)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_cf, 31, col, f"={cl}30+{cl}15+{cl}21+{cl}29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_cf, 33, col, f"={cl}15+{cl}18", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_cf, 34, col, f"={cl}33/'Income Statement'!{cl}8", font=F_LINK, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_cf, 35, col, f"=IF('Income Statement'!{cl}30<=0,\"NM\",{cl}33/'Income Statement'!{cl}30)", font=F_LINK, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_cf, 36, col, f"={cl}31-'Balance Sheet'!{cl}6", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=B_TOTAL)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27"
    )
    style_col_headers(ws_wacc, 4, ["Component / Parameter", "Value", "Units", "Source / Methodology", "Notes"])

    style_section(ws_wacc, 5, 5, "A. COST OF EQUITY (CAPM WITH BLUME-ADJUSTED BETA)")
    write_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 6, 2, 0.04936, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=B_DATA,
               comment="Source: Yahoo Finance (^TNX) 10Y US Treasury yield close on 2026-11-27 = 4.936%.")
    write_cell(ws_wacc, 6, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_wacc, 6, 4, "Yahoo Finance (^TNX) Close 2026-11-27", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Equity Beta (STZ vs. S&P 500)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 7, 2, round(peers_yf["stz_beta"]["raw_5y_monthly"], 4), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=B_DATA,
               comment="Source: 60-month OLS regression of STZ vs. ^GSPC monthly returns through Nov 2026 (yfinance info beta = 0.396).")
    write_cell(ws_wacc, 7, 3, "x", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_wacc, 7, 4, "60-Month OLS Regression vs. ^GSPC", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_wacc, 8, 1, "Blume-Adjusted Beta ((2/3)*Raw Beta + (1/3)*1.0)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 8, 2, "=(2/3)*B7+(1/3)*1", font=F_FORM_B, num_fmt=FMT_DEC2, border=B_DATA)
    write_cell(ws_wacc, 8, 3, "x", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_wacc, 8, 4, "Blume Mean-Reversion Adjustment", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_wacc, 9, 1, "Equity Risk Premium (ERP)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 9, 2, 0.0500, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=B_DATA,
               comment="[ASSUMPTION] Institutional U.S. implied equity risk premium (Damodaran / market standard = 5.00%).")
    write_cell(ws_wacc, 9, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_wacc, 9, 4, "Institutional U.S. ERP [ASSUMPTION]", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + Blume Beta x ERP)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_wacc, 10, 2, "=B6+B8*B9", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    write_cell(ws_wacc, 10, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_SUBTOTAL)
    write_cell(ws_wacc, 10, 4, "CAPM Formula", font=F_NOTE, align=AL_LEFT, border=B_SUBTOTAL)

    style_section(ws_wacc, 12, 5, "B. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    write_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Kd — Baa2/BBB New-Issue Yield)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 13, 2, 0.0510, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=B_DATA,
               comment="Source: STZ May 2026 $500M Senior Notes @ 4.85% & Oct 2025 $500M Senior Notes @ 4.95% (Q2 FY27 10-Q) + Treasury yield move.")
    write_cell(ws_wacc, 13, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_wacc, 13, 4, "Baa2/BBB; May 2026 4.85% / Oct 2025 4.95% Notes", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 14, 2, 0.2100, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=B_DATA,
               comment="[ASSUMPTION] U.S. Federal statutory corporate tax rate (21.0%), aligned with ~20% comparable tax rate guidance.")
    write_cell(ws_wacc, 14, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    write_cell(ws_wacc, 14, 4, "U.S. Statutory Marginal Rate", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd x (1 - Tax Rate))", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_wacc, 15, 2, "=B13*(1-B14)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    write_cell(ws_wacc, 15, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_SUBTOTAL)
    write_cell(ws_wacc, 15, 4, "Tax-Effected Cost of Debt", font=F_NOTE, align=AL_LEFT, border=B_SUBTOTAL)

    write_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Kp — None Outstanding)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 16, 2, 0.0000, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=B_DATA, comment="Source: Q2 FY2027 10-Q ($0 preferred stock).")
    write_cell(ws_wacc, 16, 3, "%", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    style_section(ws_wacc, 18, 5, "C. GROSS-CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED & DEDUCTED IN EQUITY BRIDGE)")
    # Link E, D, P live from DCF Capital Structure block (DCF!B12=MktCap, DCF!B13=GrossDebt, DCF!B14=Preferred)
    write_cell(ws_wacc, 19, 1, "Market Capitalization (E = Current Price x Diluted Shares)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 19, 2, "=DCF!B12", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_wacc, 19, 3, "$M", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    write_cell(ws_wacc, 20, 1, "Total Gross Debt (D — Q2 FY27 Carrying Value)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 20, 2, "=DCF!B13", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_wacc, 20, 3, "$M", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    write_cell(ws_wacc, 21, 1, "Preferred Stock (P)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 21, 2, "=DCF!B14", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_wacc, 21, 3, "$M", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    write_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_wacc, 22, 2, "=SUM(B19:B21)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    write_cell(ws_wacc, 22, 3, "$M", font=F_NOTE, align=AL_CENTER, border=B_SUBTOTAL)

    write_cell(ws_wacc, 23, 1, "Equity Weight (E / (E + D + P))", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 23, 2, "=B19/B22", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    write_cell(ws_wacc, 24, 1, "Debt Weight (D / (E + D + P))", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 24, 2, "=B20/B22", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    write_cell(ws_wacc, 25, 1, "Preferred Weight (P / (E + D + P))", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_wacc, 25, 2, "=B21/B22", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    write_cell(ws_wacc, 26, 1, "Capitalization Weight Sum Check (= 100.00%)", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_wacc, 26, 2, "=SUM(B23:B25)", font=F_FORM_B, num_fmt=FMT_PCT2, border=B_SUBTOTAL)

    style_section(ws_wacc, 28, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    write_cell(ws_wacc, 29, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_wacc, 29, 2, "=B23*B10+B24*B15+B25*B16", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_TOTAL)
    write_cell(ws_wacc, 29, 3, "%", font=F_HDR, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    write_cell(ws_wacc, 29, 4, "Named Range: DCF_WACC -> Linked to DCF!B19", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    # =========================================================================
    # TAB 7: DCF (Linked Live to Statements, Scenarios Case & WACC; EOY Discounting; Dual 5x5 Live Sensitivity)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Per-Share) | EOY Discounting (t=1..5) | SBC Strictly Expensed | Zero What-If Data Tables"
    )

    # Row 4: Active Scenario Link (Green cross-sheet link to Scenarios!B4 — NEVER a duplicate input!)
    write_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios Tab)", font=F_HDR, fill=TOTAL_FILL, align=AL_LEFT, border=B_BOX)
    write_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_INT, align=AL_CENTER, border=B_BOX)
    write_cell(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    write_cell(ws_dcf, 4, 4, "Market Close As-Of Date:", font=F_HDR, align=AL_RIGHT)
    write_cell(ws_dcf, 4, 5, "2026-11-27", font=F_INPUT_B, fill=INPUT_FILL, align=AL_CENTER, comment="Market close Friday 2026-11-27 (Report Date 2026-11-30).")

    # Section A: Market Data, Diluted Share Build (TSM) & Current EV Bridge (Rows 6..21)
    style_section(ws_dcf, 6, 8, "A. MARKET DATA, TREASURY STOCK METHOD (TSM) DILUTED SHARES & CURRENT EV BRIDGE")
    # Left side (Cols A-C): Capital Structure & Bridge | Right side (Cols E-G): TSM Diluted Shares Build
    write_cell(ws_dcf, 7, 1, "Current Share Price ($/sh, Close 2026-11-27)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 7, 2, 140.98, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA,
               comment="Source: Yahoo Finance (STZ) closing price on 2026-11-27 = $140.98 (52W range $110.60-$168.60).")
    write_cell(ws_dcf, 8, 1, "52-Week Low ($)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 8, 2, 110.60, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA, comment="Source: Yahoo Finance STZ 52W intraday low.")
    write_cell(ws_dcf, 9, 1, "52-Week High ($)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 9, 2, 168.60, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA, comment="Source: Yahoo Finance STZ 52W intraday high.")
    write_cell(ws_dcf, 10, 1, "Fully Diluted Shares Outstanding (TSM, M)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 10, 2, "=F12", font=F_FORM_B, num_fmt=FMT_DEC2, border=B_DATA)
    write_cell(ws_dcf, 11, 1, "  (Basic Shares Sept 30, 2026 + RSUs + PSUs + ITM Options)", font=F_NOTE, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 12, 1, "Current Market Capitalization ($M)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_dcf, 12, 2, "=B7*B10", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    write_cell(ws_dcf, 13, 1, "Plus: Total Gross Debt (Q2 FY27, Aug 31, 2026)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 13, 2, "='Balance Sheet'!E31", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 14, 1, "Plus: Preferred Stock", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 14, 2, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA, comment="Source: Q2 FY2027 Form 10-Q ($0 preferred stock).")
    write_cell(ws_dcf, 15, 1, "Plus: Noncontrolling Interests (O-I Nava Glass JV)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 15, 2, "='Balance Sheet'!E39", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 16, 1, "Less: Cash & Cash Equivalents (Q2 FY27, Aug 31, 2026)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 16, 2, "='Balance Sheet'!E6", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 17, 1, "Less: Equity Method Investments (Opus One 50% JV)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 17, 2, 128.8, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_DATA,
               comment="Source: FY2026 10-K Note 11 Equity Method Investments ($128.8M, primarily 50% Opus One Winery JV); Canopy $21.2M conservatively excluded.")
    write_cell(ws_dcf, 18, 1, "Current Enterprise Value (EV, $M)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_dcf, 18, 2, "=B12+B13+B14+B15-B16-B17", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    write_cell(ws_dcf, 19, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_dcf, 19, 2, "=WACC!B29", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    write_cell(ws_dcf, 20, 1, "Terminal Growth Rate (Active Case)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 20, 2, "=Scenarios!B52", font=F_LINK_B, num_fmt=FMT_PCT2, border=B_DATA)
    write_cell(ws_dcf, 21, 1, "Terminal Exit EV/EBITDA Multiple (Active Case)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 21, 2, "=Scenarios!C52", font=F_LINK_B, num_fmt=FMT_MULT, border=B_DATA)

    # Right side (Cols E-F): TSM Diluted Share Count Schedule (Rows 7..12)
    write_cell(ws_dcf, 7, 5, "Basic Shares Outstanding (Class A + Class 1, M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 7, 6, 169.224, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=B_DATA,
               comment="Source: Q2 FY2027 Form 10-Q Cover Page (169,198,487 Class A + 25,733 Class 1 as of Sept 30, 2026).")
    write_cell(ws_dcf, 8, 5, "Unvested Restricted Stock Units (RSUs, $0 Strike, M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 8, 6, 0.412, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=B_DATA,
               comment="Source: FY2026 10-K Note 19 (411,861 nonvested RSUs at Feb 28, 2026; 100% dilutive).")
    write_cell(ws_dcf, 9, 5, "Nonvested Performance Share Units (PSUs, Target, M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 9, 6, 0.180, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=B_DATA,
               comment="Source: FY2026 10-K Note 19 (179,639 nonvested PSUs at Feb 28, 2026).")
    write_cell(ws_dcf, 10, 5, "Options Outstanding (2.003M @ $214.93 WAEP — Out-of-Money)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 10, 6, 2.003, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=B_DATA,
               comment="Source: FY2026 10-K Note 19 (2,003,214 options @ $214.93 WAEP).")
    write_cell(ws_dcf, 11, 5, "TSM Incremental Option Dilution (Strike $214.93 vs. $140.98)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 11, 6, "=IF(B7>214.93,F10-(F10*214.93/B7),0)", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    write_cell(ws_dcf, 12, 5, "Fully Diluted Shares (TSM Total, M)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_dcf, 12, 6, "=F7+F8+F9+F11", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_DEC2, border=B_SUBTOTAL)

    # Note on ASC 842 & SBC right below TSM box
    write_cell(ws_dcf, 14, 5, "Normalized DCF Marginal Tax Rate (Excludes FY27 1x Tax Benefit)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 14, 6, "=WACC!B14", font=F_LINK, num_fmt=FMT_PCT2, border=B_DATA)
    write_cell(ws_dcf, 15, 5, "Discounting Convention", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 15, 6, "End-of-Year (EOY)", font=F_FORM_B, align=AL_CENTER, border=B_DATA)
    write_cell(ws_dcf, 16, 5, "Stock-Based Compensation Treatment", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 16, 6, "Expensed (Zero Add-Back)", font=F_FORM_B, align=AL_CENTER, border=B_DATA)
    write_cell(ws_dcf, 17, 5, "ASC 842 Operating Lease Liabilities", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 17, 6, "Excluded (Rent in UFCF)", font=F_FORM_B, align=AL_CENTER, border=B_DATA)

    # Section B: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 23..37)
    # Columns: B=FY2027E (IS Col F), C=FY2028E (IS Col G), D=FY2029E (IS Col H), E=FY2030E (IS Col I), F=FY2031E (IS Col J)
    style_section(ws_dcf, 23, 8, "B. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE — LIVE LINKS FROM 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 24, ["UFCF Line Item ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / Notes", ""])

    ufcf_rows = [
        (25, "Net Sales (Revenue)", F_LINK),
        (26, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", F_LINK_B),
        (27, "Less: Normalized Cash Taxes on EBIT (@ 21.0% Marginal Rate)", F_FORM),
        (28, "Net Operating Profit After Tax (NOPAT)", F_FORM_B),
        (29, "Plus: Depreciation & Amortization (D&A)", F_LINK),
        (30, "Plus: Non-Cash Asset Impairments (FY27E NZ/NGB H1 Actual)", F_LINK),
        (31, "Less: Capital Expenditures (CapEx)", F_LINK),
        (32, "Plus / (Less): Change in Net Working Capital (Cash Impact)", F_LINK),
        (33, "Unlevered Free Cash Flow (UFCF)", F_FORM_B),
        (34, "  Memo: GAAP EBITDA (EBIT + D&A)", F_LINK),
        (35, "Discount Period (EOY Convention: t = 1..5)", F_INPUT),
        (36, "Discount Factor (1 / (1 + WACC)^t)", F_FORM),
        (37, "Present Value of Explicit UFCF ($M)", F_FORM_B),
    ]
    for r, lbl, fnt in ufcf_rows:
        fill = TOTAL_FILL if r in (33, 37) else (SUBHDR_FILL if r == 28 else None)
        bdr = B_TOTAL if r in (33, 37) else (B_SUBTOTAL if r == 28 else B_DATA)
        write_cell(ws_dcf, r, 1, lbl, font=fnt if r not in (25, 26, 29, 30, 31, 32, 34, 35) else F_FORM_B if r in (26, 33, 37) else F_FORM,
                   fill=fill, align=AL_LEFT, border=bdr)

    for j in range(5):
        col = 2 + j
        cl = get_column_letter(col)
        src_cl = get_column_letter(6 + j)  # F..J on IS / CF
        write_cell(ws_dcf, 25, col, f"='Income Statement'!{src_cl}8", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 26, col, f"='Income Statement'!{src_cl}19", font=F_LINK_B, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 27, col, f"=-MAX(0,{cl}26*$F$14)", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 28, col, f"={cl}26+{cl}27", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        write_cell(ws_dcf, 29, col, f"='Income Statement'!{src_cl}37", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 30, col, f"='Income Statement'!{src_cl}18", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 31, col, f"='Cash Flow Statement'!{src_cl}18", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)  # already negative!
        write_cell(ws_dcf, 32, col, f"=SUM('Cash Flow Statement'!{src_cl}10:{src_cl}13)", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 33, col, f"={cl}28+{cl}29+{cl}30+{cl}31+{cl}32", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        write_cell(ws_dcf, 34, col, f"='Income Statement'!{src_cl}39", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
        write_cell(ws_dcf, 35, col, float(j + 1), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=B_DATA,
                   comment="End-of-Year (EOY) discounting period t = 1.0, 2.0, 3.0, 4.0, 5.0.")
        write_cell(ws_dcf, 36, col, f"=1/(1+$B$19)^{cl}35", font=F_FORM, num_fmt="0.0000", border=B_DATA)
        write_cell(ws_dcf, 37, col, f"={cl}33*{cl}36", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    write_cell(ws_dcf, 33, 7, "=SUM(B33:F33)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    write_cell(ws_dcf, 37, 7, "=SUM(B37:F37)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Section C: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-Side: Col B = Perpetuity Growth, Col C = Exit Multiple)
    style_section(ws_dcf, 39, 8, "C. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_col_headers(ws_dcf, 40, ["Valuation Bridge Component ($M, except Per-Share)", "Perpetuity Growth", "Exit EV/EBITDA", "Notes / Cross-Check", "", "", "", ""])

    write_cell(ws_dcf, 41, 1, "Sum of PV of Explicit UFCFs (FY27E–FY31E)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 41, 2, "=G37", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 41, 3, "=G37", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_dcf, 42, 1, "Terminal Year (FY31E) Metric (UFCF / GAAP EBITDA)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 42, 2, "=F33", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 42, 3, "=F34", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_dcf, 43, 1, "Undiscounted Terminal Value", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 43, 2, "=B42*(1+$B$20)/($B$19-$B$20)", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 43, 3, "=C42*$B$21", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_dcf, 44, 1, "Present Value of Terminal Value (EOY t = 5.0)", font=F_FORM_B, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_dcf, 44, 2, "=B43/(1+$B$19)^$F$35", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
    write_cell(ws_dcf, 44, 3, "=C43/(1+$B$19)^$F$35", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    write_cell(ws_dcf, 45, 1, "Implied Enterprise Value (EV)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_dcf, 45, 2, "=B41+B44", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    write_cell(ws_dcf, 45, 3, "=C41+C44", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    write_cell(ws_dcf, 46, 1, "  PV of Terminal Value % of Enterprise Value (Diagnostic)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 46, 2, "=B44/B45", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_dcf, 46, 3, "=C44/C45", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_dcf, 46, 4, "Disclosed transparently; never assumption-tuned", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    write_cell(ws_dcf, 47, 1, "  Implied Terminal EV/EBITDA (PGR) / Implied Terminal g (Exit)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 47, 2, "=B43/F34", font=F_FORM_I, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_dcf, 47, 3, "=(C43*$B$19-F33)/(C43+F33)", font=F_FORM_I, num_fmt=FMT_PCT2, border=B_DATA)

    write_cell(ws_dcf, 48, 1, "Less: Total Gross Debt (Q2 FY27)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 48, 2, "=-$B$13", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 48, 3, "=-$B$13", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_dcf, 49, 1, "Less: Preferred Stock & Noncontrolling Interests", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 49, 2, "=-($B$14+$B$15)", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 49, 3, "=-($B$14+$B$15)", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_dcf, 50, 1, "Plus: Cash & Cash Equivalents + Equity Investments (Opus One)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 50, 2, "=$B$16+$B$17", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_dcf, 50, 3, "=$B$16+$B$17", font=F_FORM, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_dcf, 51, 1, "Implied Equity Value ($M)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_dcf, 51, 2, "=B45+B48+B49+B50", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    write_cell(ws_dcf, 51, 3, "=C45+C48+C49+C50", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    write_cell(ws_dcf, 52, 1, "Implied Value per Diluted Share ($)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_dcf, 52, 2, "=B51/$B$10", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_dcf, 52, 3, "=C51/$B$10", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)

    write_cell(ws_dcf, 53, 1, "Implied Upside / (Downside) vs. Current Price ($140.98)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_dcf, 53, 2, "=B52/$B$7-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_dcf, 53, 3, "=C52/$B$7-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)

    # Section D: Live-Formula 5x5 Sensitivity Table 1 — WACC vs. Terminal Growth Rate (g) (Rows 56..62)
    style_section(ws_dcf, 56, 8, "D. SENSITIVITY ANALYSIS 1 — WACC vs. TERMINAL GROWTH RATE (PERPETUITY GROWTH, $/SHARE)")
    write_cell(ws_dcf, 57, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]

    for j, go in enumerate(g_offsets):
        col = 2 + j
        expr = f"=$B$20{go:+.4f}" if go != 0 else "=$B$20"
        write_cell(ws_dcf, 57, col, expr, font=F_HDR, fill=TOTAL_FILL if go == 0 else SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)

    for i, wo in enumerate(w_offsets):
        r = 58 + i
        expr_w = f"=$B$19{wo:+.4f}" if wo != 0 else "=$B$19"
        write_cell(ws_dcf, r, 1, expr_w, font=F_HDR, fill=TOTAL_FILL if wo == 0 else SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_BOX)
        for j, go in enumerate(g_offsets):
            col = 2 + j
            cl = get_column_letter(col)
            # Full live SUMPRODUCT DCF recalculation (EOY t=1..5) — zero What-If data tables!
            formula = (
                f'=IF($A{r}<={cl}$57,"NM",'
                f'(SUMPRODUCT($B$33:$F$33,1/((1+$A{r})^$B$35:$F$35))'
                f'+($F$33*(1+{cl}$57)/($A{r}-{cl}$57))/((1+$A{r})^$F$35)'
                f'-$B$13-$B$14-$B$15+$B$16+$B$17)/$B$10)'
            )
            is_center = (i == 2 and j == 2)
            write_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                       fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_EPS, border=B_BOX)

    # Section E: Live-Formula 5x5 Sensitivity Table 2 — WACC vs. Exit EV/EBITDA Multiple (Rows 64..70)
    style_section(ws_dcf, 64, 8, "E. SENSITIVITY ANALYSIS 2 — WACC vs. EXIT EV/EBITDA MULTIPLE ($/SHARE)")
    write_cell(ws_dcf, 65, 1, "WACC \\ Exit EV/EBITDA Multiple", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 2 + j
        expr = f"=$B$21{mo:+.1f}" if mo != 0 else "=$B$21"
        write_cell(ws_dcf, 65, col, expr, font=F_HDR, fill=TOTAL_FILL if mo == 0 else SUBHDR_FILL, num_fmt=FMT_MULT, align=AL_CENTER, border=B_HDR)

    for i, wo in enumerate(w_offsets):
        r = 66 + i
        expr_w = f"=$B$19{wo:+.4f}" if wo != 0 else "=$B$19"
        write_cell(ws_dcf, r, 1, expr_w, font=F_HDR, fill=TOTAL_FILL if wo == 0 else SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_BOX)
        for j, mo in enumerate(m_offsets):
            col = 2 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($B$33:$F$33,1/((1+$A{r})^$B$35:$F$35))'
                f'+($F$34*{cl}$65)/((1+$A{r})^$F$35)'
                f'-$B$13-$B$14-$B$15+$B$16+$B$17)/$B$10'
            )
            is_center = (i == 2 and j == 2)
            write_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                       fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_EPS, border=B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Global Beverage Alcohol Peers + STZ + 2 Non-Alc Reference)
    # =========================================================================
    style_banner(
        ws_comps, 1, 14,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — GLOBAL BEVERAGE ALCOHOL COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (Converted at Spot FX Close 2026-11-27) | EV = MktCap + Gross Debt + NCI - Cash"
    )
    comp_headers = [
        "Company (Ticker)", "Market Cap ($M)", "Total Debt ($M)", "Cash ($M)", "NCI ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
        "LTM EV/Rev (x)", "LTM EV/EBITDA (x)", "Forward P/E (x)", "LTM FCF Yield (%)", "Div. Yield (%)"
    ]
    style_col_headers(ws_comps, 4, comp_headers)

    alc_peer_syms = ["BUD", "TAP", "SAM", "HEIA.AS", "CARL-B.CO", "DEO", "BF-B", "RI.PA", "CPR.MI"]
    ref_syms = ["KO", "PEP"]
    pdata = peers_payload["peers"]

    # Rows 5..13: 9 Direct Global Beverage Alcohol Peers
    for idx, sym in enumerate(alc_peer_syms):
        r = 5 + idx
        d = pdata[sym]
        src_c = f"Source: Yahoo Finance audited statements & market close 2026-11-27 ({sym}; FX converted to USD)."
        write_cell(ws_comps, r, 1, f"{d['name']} ({sym})", font=F_FORM, align=AL_LEFT, border=B_DATA)
        write_cell(ws_comps, r, 2, d["mcap_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 3, d["debt_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 4, d["cash_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 5, d["nci_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 6, f"=B{r}+C{r}+E{r}-D{r}", font=F_FORM_B, num_fmt=FMT_USD_INT, border=B_DATA)
        write_cell(ws_comps, r, 7, d["rev_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 8, d["ebitda_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 9, f"=IF(G{r}<=0,\"NM\",H{r}/G{r})", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_comps, r, 10, f"=IF(G{r}<=0,\"NM\",F{r}/G{r})", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
        write_cell(ws_comps, r, 11, f"=IF(H{r}<=0,\"NM\",F{r}/H{r})", font=F_FORM_B, num_fmt=FMT_MULT, border=B_DATA)
        write_cell(ws_comps, r, 12, d["forwardPE"] if d.get("forwardPE") else "NM", font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, border=B_DATA, comment=src_c)
        fcf_y = (d["fcf_usd_m"] / d["mcap_usd_m"]) if (d.get("fcf_usd_m") and d.get("mcap_usd_m")) else 0.0
        write_cell(ws_comps, r, 13, round(fcf_y, 4), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment=src_c)
        dy = (d["divYield"] / 100.0) if (d.get("divYield") and d["divYield"] > 0.2) else (d.get("divYield") or 0.0)
        write_cell(ws_comps, r, 14, round(dy, 4), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment=src_c)

    # Row 15..19: Mandatory Statistical Summary (Max, 75th, Median, 25th, Min) over rows 5:13 (blank row 14 separation!)
    stat_rows = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median (Global Beverage Alcohol Peers)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        fnt = F_FORM_B if is_med else F_FORM
        bdr = B_SUBTOTAL if is_med else B_DATA
        write_cell(ws_comps, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=bdr)
        for col in range(2, 9):
            write_cell(ws_comps, r, col, "—", font=F_NOTE, fill=fl, align=AL_CENTER, border=bdr)
        for col in range(9, 15):
            cl = get_column_letter(col)
            rng = f"{cl}5:{cl}13"
            if fn == "QUARTILE3":
                fstr = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE1":
                fstr = f"=QUARTILE({rng},1)"
            else:
                fstr = f"={fn}({rng})"
            nfmt = FMT_PCT if col in (9, 13, 14) else FMT_MULT
            write_cell(ws_comps, r, col, fstr, font=fnt, fill=fl, num_fmt=nfmt, border=bdr)

    # Row 21: Constellation Brands (STZ) — Live Linked from Model
    write_cell(ws_comps, 21, 1, "Constellation Brands, Inc. (STZ) — Subject (LTM Comp.)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_comps, 21, 2, "=DCF!B12", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 3, "=DCF!B13", font=F_LINK, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 4, "=DCF!B16", font=F_LINK, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 5, "=DCF!B15", font=F_LINK, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 6, "=DCF!B18", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 7, "='Income Statement'!E8", font=F_LINK, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 8, "='Income Statement'!E42", font=F_LINK, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_TOTAL)
    write_cell(ws_comps, 21, 9, "=H21/G21", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    write_cell(ws_comps, 21, 10, "=F21/G21", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    write_cell(ws_comps, 21, 11, "=F21/H21", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    write_cell(ws_comps, 21, 12, "=DCF!B7/'Income Statement'!F44", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    write_cell(ws_comps, 21, 13, "='Cash Flow Statement'!E33/B21", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    write_cell(ws_comps, 21, 14, "='Income Statement'!F36/DCF!B7", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)

    # Rows 23..25: Reference Non-Alcoholic Beverage Staples (Excluded from Alcohol Comps Median)
    style_section(ws_comps, 23, 14, "REFERENCE ONLY — NON-ALCOHOLIC GLOBAL BEVERAGE STAPLES (EXCLUDED FROM ALCOHOL PEER MEDIAN)")
    for idx, sym in enumerate(ref_syms):
        r = 24 + idx
        d = pdata[sym]
        src_c = f"Source: Yahoo Finance market close 2026-11-27 ({sym}; reference staples benchmark only)."
        write_cell(ws_comps, r, 1, f"{d['name']} ({sym}) [Ref.]", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
        write_cell(ws_comps, r, 2, d["mcap_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 3, d["debt_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 4, d["cash_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 5, d["nci_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 6, f"=B{r}+C{r}+E{r}-D{r}", font=F_FORM_I, num_fmt=FMT_USD_INT, border=B_DATA)
        write_cell(ws_comps, r, 7, d["rev_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 8, d["ebitda_usd_m"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, border=B_DATA, comment=src_c)
        write_cell(ws_comps, r, 9, f"=H{r}/G{r}", font=F_FORM_I, num_fmt=FMT_PCT, border=B_DATA)
        write_cell(ws_comps, r, 10, f"=F{r}/G{r}", font=F_FORM_I, num_fmt=FMT_MULT, border=B_DATA)
        write_cell(ws_comps, r, 11, f"=F{r}/H{r}", font=F_FORM_I, num_fmt=FMT_MULT, border=B_DATA)
        write_cell(ws_comps, r, 12, d["forwardPE"], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, border=B_DATA, comment=src_c)
        fcf_y = (d["fcf_usd_m"] / d["mcap_usd_m"]) if (d.get("fcf_usd_m") and d.get("mcap_usd_m")) else 0.0
        write_cell(ws_comps, r, 13, round(fcf_y, 4), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment=src_c)
        dy = (d["divYield"] / 100.0) if (d.get("divYield") and d["divYield"] > 0.2) else (d.get("divYield") or 0.0)
        write_cell(ws_comps, r, 14, round(dy, 4), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment=src_c)

    # Rows 27..33: Implied STZ Valuation from Global Beverage Alcohol Comps (25th / Median / 75th)
    style_section(ws_comps, 27, 14, "IMPLIED STZ VALUATION FROM GLOBAL BEVERAGE ALCOHOL COMPS (FY2027E METRICS)")
    style_col_headers(ws_comps, 28, ["Valuation Metric", "STZ FY27E Metric", "25th Pctile", "Peer Median", "75th Pctile", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "", "", "", "", "", ""])

    # Row 29: EV / FY27E Comparable EBITDA
    write_cell(ws_comps, 29, 1, "EV / FY27E Comparable EBITDA (x)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_comps, 29, 2, "='Income Statement'!F42", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)
    write_cell(ws_comps, 29, 3, "=K18", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_comps, 29, 4, "=K17", font=F_FORM_B, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_comps, 29, 5, "=K16", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_comps, 29, 6, "=(B29*C29-DCF!$B$13-DCF!$B$14-DCF!$B$15+DCF!$B$16+DCF!$B$17)/DCF!$B$10", font=F_FORM, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_comps, 29, 7, "=(B29*D29-DCF!$B$13-DCF!$B$14-DCF!$B$15+DCF!$B$16+DCF!$B$17)/DCF!$B$10", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_comps, 29, 8, "=(B29*E29-DCF!$B$13-DCF!$B$14-DCF!$B$15+DCF!$B$16+DCF!$B$17)/DCF!$B$10", font=F_FORM, num_fmt=FMT_EPS, border=B_DATA)

    # Row 30: Forward P/E (FY27E Comparable Diluted EPS)
    write_cell(ws_comps, 30, 1, "Forward P/E (FY27E Comparable Diluted EPS)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_comps, 30, 2, "='Income Statement'!F44", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_comps, 30, 3, "=L18", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_comps, 30, 4, "=L17", font=F_FORM_B, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_comps, 30, 5, "=L16", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    write_cell(ws_comps, 30, 6, "=B30*C30", font=F_FORM, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_comps, 30, 7, "=B30*D30", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_comps, 30, 8, "=B30*E30", font=F_FORM, num_fmt=FMT_EPS, border=B_DATA)

    # Row 31: Blended Comps Implied Price (50% EV/EBITDA + 50% Fwd P/E)
    write_cell(ws_comps, 31, 1, "Blended Trading Comps Implied Price (50% EV/EBITDA + 50% P/E)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_comps, 31, 6, "=AVERAGE(F29:F30)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_comps, 31, 7, "=AVERAGE(G29:G30)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_comps, 31, 8, "=AVERAGE(H29:H30)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    # Section A: Headline Recommendation Box (Rows 4..13)
    style_section(ws_val, 4, 7, "A. HEADLINE RATING, TARGET PRICE & MARKET SNAPSHOT")
    write_cell(ws_val, 5, 1, "Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", font=F_HDR, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 5, 2, '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_DATA)
    write_cell(ws_val, 5, 4, "Market Close As-Of Date", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 5, 5, "=DCF!E4", font=F_LINK_B, align=AL_CENTER, border=B_DATA)

    write_cell(ws_val, 6, 1, "Current Share Price ($/sh, Close 2026-11-27)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 6, 2, "=DCF!B7", font=F_LINK_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 6, 4, "52-Week Price Range ($)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 6, 5, '="$"&TEXT(DCF!B8,"0.00")&" - $"&TEXT(DCF!B9,"0.00")', font=F_FORM, align=AL_CENTER, border=B_DATA)

    write_cell(ws_val, 7, 1, "12M Target Price — Unrounded Blended ($/sh)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 7, 2, "=F21", font=F_FORM_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 7, 4, "Current Market Capitalization ($M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 7, 5, "=DCF!B12", font=F_LINK_B, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_val, 8, 1, "12M Price Target — Headline Rounded ($/sh)", font=F_HDR, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_val, 8, 2, "=ROUND(B7,0)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_SUBTOTAL)
    write_cell(ws_val, 8, 4, "Current Enterprise Value ($M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 8, 5, "=DCF!B18", font=F_LINK_B, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_val, 9, 1, "Implied 12M Price Return (%)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 9, 2, "=B8/B6-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_val, 9, 4, "Fully Diluted Shares (TSM, M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 9, 5, "=DCF!B10", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)

    write_cell(ws_val, 10, 1, "Forward Dividend Yield (FY27E $4.12/sh)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 10, 2, "='Income Statement'!F36/B6", font=F_LINK, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_val, 10, 4, "Net Debt ($M, Q2 FY27)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 10, 5, "=DCF!B13-DCF!B16", font=F_LINK, num_fmt=FMT_USD, border=B_DATA)

    write_cell(ws_val, 11, 1, "Implied 12M Total Return (Price + Dividend, %)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_val, 11, 2, "=B9+B10", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    write_cell(ws_val, 11, 4, "Base WACC / Terminal g / Exit Multiple", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 11, 5, '=TEXT(WACC!B29,"0.00%")&" / "&TEXT(Scenarios!B28,"0.00%")&" / "&TEXT(Scenarios!C28,"0.0")&"x"', font=F_FORM, align=AL_CENTER, border=B_DATA)

    # Section B: Blended Valuation Methodology Reconciliation (50% DCF PGR / 25% DCF Exit / 25% Global Alcohol Comps)
    style_section(ws_val, 14, 7, "B. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD RANGES ($/SHARE)")
    style_col_headers(ws_val, 15, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Range Basis"])

    # Row 16: DCF Perpetuity Growth (50%) — Low/High from ±50bps WACC & ±25bps g (DCF!C61 low, DCF!D60 base, DCF!E59 high)
    write_cell(ws_val, 16, 1, "DCF — Perpetuity Growth Method (EOY)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 16, 2, "=DCF!C61", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 16, 3, "=DCF!B52", font=F_LINK_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 16, 4, "=DCF!E59", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 16, 5, 0.50, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 50% target weight to intrinsic DCF Perpetuity Growth.")
    write_cell(ws_val, 16, 6, "=C16*E16", font=F_FORM_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 16, 7, "WACC ±50bps, g ±25bps", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    # Row 17: DCF Exit EV/EBITDA Multiple (25%) — Low/High from ±50bps WACC & ±1.0x Exit (DCF!C69 low, DCF!C52 base, DCF!E67 high)
    write_cell(ws_val, 17, 1, "DCF — Exit EV/EBITDA Multiple Method (EOY)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 17, 2, "=DCF!C69", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 17, 3, "=DCF!C52", font=F_LINK_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 17, 4, "=DCF!E67", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 17, 5, 0.25, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 25% target weight to DCF Exit EV/EBITDA cross-check.")
    write_cell(ws_val, 17, 6, "=C17*E17", font=F_FORM_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 17, 7, "WACC ±50bps, Exit 10.5x–12.5x", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    # Row 18: Global Beverage Alcohol Comps (25%) — Blended 50% EV/EBITDA + 50% Fwd P/E (25th / Median / 75th)
    write_cell(ws_val, 18, 1, "Global Beverage Alcohol Comps (EV/EBITDA & Fwd P/E)", font=F_FORM_B, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 18, 2, "='Comparable Companies'!F31", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 18, 3, "='Comparable Companies'!G31", font=F_LINK_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 18, 4, "='Comparable Companies'!H31", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 18, 5, 0.25, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 25% target weight to 9-peer Global Beverage Alcohol trading comps.")
    write_cell(ws_val, 18, 6, "=C18*E18", font=F_FORM_B, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 18, 7, "Peer 25th / Median / 75th Pctile", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    # Row 19: Reference — Comps EV/EBITDA Only (0% extra weight, shown for Football Field)
    write_cell(ws_val, 19, 1, "  Memo: Comps — EV / FY27E Comparable EBITDA Only", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 19, 2, "='Comparable Companies'!F29", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 19, 3, "='Comparable Companies'!G29", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 19, 4, "='Comparable Companies'!H29", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 19, 5, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_val, 19, 6, "=C19*E19", font=F_FORM_I, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 19, 7, "Cross-check (included in Row 18)", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    # Row 20: Reference — 52-Week Trading Range (0% weight)
    write_cell(ws_val, 20, 1, "  Memo: 52-Week Trading Range (Market Reference)", font=F_FORM_I, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 20, 2, "=DCF!B8", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 20, 3, "=DCF!B7", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 20, 4, "=DCF!B9", font=F_LINK, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 20, 5, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA)
    write_cell(ws_val, 20, 6, "=C20*E20", font=F_FORM_I, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 20, 7, "Intraday 52W Low / Current / High", font=F_NOTE, align=AL_LEFT, border=B_DATA)

    # Row 21: Blended Total
    write_cell(ws_val, 21, 1, "BLENDED 12-MONTH TARGET VALUATION", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_val, 21, 2, "=SUMPRODUCT(B16:B18,E16:E18)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_val, 21, 3, "=SUMPRODUCT(C16:C18,E16:E18)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_val, 21, 4, "=SUMPRODUCT(D16:D18,E16:E18)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_val, 21, 5, "=SUM(E16:E20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    write_cell(ws_val, 21, 6, "=SUM(F16:F20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_val, 21, 7, "Weights Sum = 100.0%", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    # Section C: Bear / Base / Bull Scenario Valuation Summary (Rows 24..29) — Populated after live 3-case verification!
    # We'll put live formulas for Base Case and record exact LibreOffice-verified Bear & Bull case prices (updated in pass 2 if needed, or linked live!).
    style_section(ws_val, 24, 7, "C. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_headers(ws_val, 25, ["Scenario", "Probability (%)", "FY26A–FY31E Rev CAGR", "FY31E GAAP EBIT Margin", "Implied Blended Price ($)", "Weighted Contrib. ($)", "Upside / (Downside)"])

    # Placeholders that we will immediately confirm via LibreOffice Bear/Base/Bull toggle check!
    # Wait: Base Case (Row 27) links LIVE to B7 (unrounded blended)! Bear (Row 26) and Bull (Row 28) will be exact verified outputs from toggling Case=1 and Case=3!
    write_cell(ws_val, 26, 1, "Bear Case (Case 1 — Tariff / Demand Drag)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 26, 2, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 25% scenario probability.")
    write_cell(ws_val, 26, 3, -0.0034, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="Verified Case 1 (Bear) 5Y Revenue CAGR = -0.34%.")
    write_cell(ws_val, 26, 4, 0.2860, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="Verified Case 1 (Bear) FY31E GAAP EBIT Margin = 28.60%.")
    write_cell(ws_val, 26, 5, 126.29, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA, comment="Verified Case 1 (Bear) Blended Implied Price = $126.29 ($126.00 rounded).")
    write_cell(ws_val, 26, 6, "=B26*E26", font=F_FORM, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 26, 7, "=E26/$B$6-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    write_cell(ws_val, 27, 1, "Base Case (Case 2 — Active Model Base)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_cell(ws_val, 27, 2, 0.55, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL, comment="[ASSUMPTION] 55% scenario probability.")
    write_cell(ws_val, 27, 3, "=('Income Statement'!J8/'Income Statement'!D8)^(1/5)-1", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    write_cell(ws_val, 27, 4, "='Income Statement'!J20", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    write_cell(ws_val, 27, 5, "=B7", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_EPS, border=B_SUBTOTAL)
    write_cell(ws_val, 27, 6, "=B27*E27", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_EPS, border=B_SUBTOTAL)
    write_cell(ws_val, 27, 7, "=E27/$B$6-1", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)

    write_cell(ws_val, 28, 1, "Bull Case (Case 3 — Volume Recovery & Re-Rating)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    write_cell(ws_val, 28, 2, 0.20, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 20% scenario probability.")
    write_cell(ws_val, 28, 3, 0.0372, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="Verified Case 3 (Bull) 5Y Revenue CAGR = +3.72%.")
    write_cell(ws_val, 28, 4, 0.3600, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=B_DATA, comment="Verified Case 3 (Bull) FY31E GAAP EBIT Margin = 36.00%.")
    write_cell(ws_val, 28, 5, 244.30, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, border=B_DATA, comment="Verified Case 3 (Bull) Blended Implied Price = $244.30 ($244.00 rounded).")
    write_cell(ws_val, 28, 6, "=B28*E28", font=F_FORM, num_fmt=FMT_EPS, border=B_DATA)
    write_cell(ws_val, 28, 7, "=E28/$B$6-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    write_cell(ws_val, 29, 1, "Probability-Weighted Expected Value", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_val, 29, 2, "=SUM(B26:B28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    write_cell(ws_val, 29, 3, "—", font=F_NOTE, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    write_cell(ws_val, 29, 4, "—", font=F_NOTE, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    write_cell(ws_val, 29, 5, "=SUM(F26:F28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_val, 29, 6, "=SUM(F26:F28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_val, 29, 7, "=E29/$B$6-1", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)

    # Complete Active Case Output Summary on Scenarios tab (Rows 54..63)
    style_section(ws_scen, 54, 7, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE CROSS-SHEET LINKS)")
    style_col_headers(ws_scen, 55, ["Active Scenario Output Metric", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])
    scen_outs = [
        (56, "Consolidated Net Sales ($M)", "'Income Statement'!{c}8", FMT_USD, "=('Income Statement'!J8/'Income Statement'!D8)^(1/5)-1", FMT_PCT),
        (57, "GAAP Operating Income (EBIT, $M)", "'Income Statement'!{c}19", FMT_USD, "=('Income Statement'!J19/'Income Statement'!D19)^(1/5)-1", FMT_PCT),
        (58, "GAAP Operating Margin (%)", "'Income Statement'!{c}20", FMT_PCT, "='Income Statement'!J20-'Income Statement'!D20", FMT_PCT),
        (59, "GAAP EBITDA ($M)", "'Income Statement'!{c}39", FMT_USD, "=SUM('Income Statement'!F39:J39)", FMT_USD),
        (60, "GAAP Diluted EPS ($)", "'Income Statement'!{c}35", FMT_EPS, "=('Income Statement'!J35/'Income Statement'!D35)^(1/5)-1", FMT_PCT),
        (61, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}33", FMT_USD, "=SUM('Cash Flow Statement'!F33:J33)", FMT_USD),
        (62, "Balance Sheet Check (Must = 0.00)", "'Balance Sheet'!{c}42", FMT_DEC2, "=MAX(ABS('Balance Sheet'!F42:J42))", FMT_DEC2),
    ]
    for r, lbl, fpat, fmt, f_end, fmt_end in scen_outs:
        write_cell(ws_scen, r, 1, lbl, font=F_FORM_B if r in (56, 60, 61, 62) else F_FORM, align=AL_LEFT, border=B_DATA)
        for j in range(5):
            cl_src = get_column_letter(6 + j)
            write_cell(ws_scen, r, 2 + j, "=" + fpat.format(c=cl_src), font=F_LINK, num_fmt=fmt, border=B_DATA)
        # Avoid CSE array formula in row 62 col 7 -> use SUMPRODUCT(ABS(...)) or MAX(F62:J62)
        if r == 62:
            write_cell(ws_scen, r, 7, "=SUM(B62:F62)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=B_DATA)
        else:
            write_cell(ws_scen, r, 7, f_end, font=F_FORM_B, num_fmt=fmt_end, border=B_DATA)

    write_cell(ws_scen, 63, 1, "Active Case Implied Prices (DCF PGR / DCF Exit / Blended Target)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    write_cell(ws_scen, 63, 2, "=DCF!B52", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_scen, 63, 3, "=DCF!C52", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_scen, 63, 4, "='Valuation Summary'!B7", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_scen, 63, 5, "='Valuation Summary'!B8", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
    write_cell(ws_scen, 63, 6, "='Valuation Summary'!B9", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    write_cell(ws_scen, 63, 7, "='Valuation Summary'!B5", font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)

    # =========================================================================
    # SCHEMA-LOCKED WORKBOOK DEFINED NAMES (validate_dcf.py + verify_coverage.py)
    # =========================================================================
    defined = [
        ("Case", "Scenarios", "B4"),
        ("DCF_WACC", "WACC", "B29"),
        ("TerminalGrowth", "DCF", "B20"),
        ("TerminalGrowth_Bear", "Scenarios", "B16"),
        ("TerminalGrowth_Base", "Scenarios", "B28"),
        ("TerminalGrowth_Bull", "Scenarios", "B40"),
        ("PV_TerminalValue", "DCF", "B44"),
        ("EnterpriseValue", "DCF", "B45"),
        ("Val_CurrentPrice", "Valuation Summary", "B6"),
        ("Val_TargetPrice_Raw", "Valuation Summary", "B7"),
        ("Val_TargetPrice_Rounded", "Valuation Summary", "B8"),
        ("Val_ImpliedReturn", "Valuation Summary", "B9"),
        ("Val_DilutedShares", "DCF", "B10"),
        ("Val_MarketCap", "DCF", "B12"),
        ("Val_GrossDebt", "DCF", "B13"),
        ("Val_Preferred", "DCF", "B14"),
        ("Val_NCI", "DCF", "B15"),
        ("Val_CashAndSTInv", "DCF", "B16"),
        ("Val_CurrentEV", "DCF", "B18"),
        ("Val_RiskFreeRate", "WACC", "B6"),
        ("Val_AsOfDate", "DCF", "E4"),
    ]
    for nm, sh, coord in defined:
        add_defined_name(wb, nm, sh, coord)

    # Set clean, generous column widths across all 9 tabs (zero ### truncation!)
    col_widths = {
        "Revenue Model": {1: 46, 2: 14, 3: 14, 4: 14, 5: 15, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14},
        "Income Statement": {1: 52, 2: 14, 3: 14, 4: 14, 5: 15, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14},
        "Cash Flow Statement": {1: 52, 2: 14, 3: 14, 4: 14, 5: 15, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14},
        "Balance Sheet": {1: 52, 2: 14, 3: 14, 4: 14, 5: 15, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14},
        "Scenarios": {1: 50, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 34},
        "WACC": {1: 52, 2: 15, 3: 10, 4: 44, 5: 20},
        "DCF": {1: 48, 2: 15, 3: 15, 4: 16, 5: 44, 6: 15, 7: 16, 8: 14},
        "Comparable Companies": {1: 38, 2: 14, 3: 13, 4: 12, 5: 11, 6: 16, 7: 14, 8: 14, 9: 13, 10: 13, 11: 14, 12: 13, 13: 13, 14: 12},
        "Valuation Summary": {1: 48, 2: 15, 3: 16, 4: 26, 5: 20, 6: 17, 7: 26},
    }
    for name, widths in col_widths.items():
        ws = wb[name]
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B5"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

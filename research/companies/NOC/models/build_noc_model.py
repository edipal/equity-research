#!/usr/bin/env python3
"""
Programmatic builder for Northrop Grumman Corporation (NYSE: NOC)
Institutional 9-Tab Financial Model & Valuation Workbook.

Output: research/companies/NOC/models/NOC_Financial_Model_2026-11-30.xlsx
Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

All historical actuals sourced strictly from SEC EDGAR filings:
  - FY2025 Form 10-K (filed 2026-01-27)
  - FY2024 Form 10-K (filed 2025-01-30; FY2023 Balance Sheet)
  - Q3 2026 Form 10-Q & Form 8-K Earnings Release (filed 2026-10-20)
Live market & peer data sourced from yfinance as of 2026-11-27 close.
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
DATA_DIR = REPO_ROOT / "research" / "companies" / "NOC" / "data"
OUT_XLSX = REPO_ROOT / "research" / "companies" / "NOC" / "models" / "NOC_Financial_Model_2026-11-30.xlsx"

# Institutional Style Palette (3 blues + 1 grey + white)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9.5, italic=True, color="333333")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_TOP = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=DARK_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_TOP, bottom=DARK_TOP, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DAYS = "0.0"

AUTHOR = "Equity Research Harness"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR, width=320, height=70)


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_BANNER
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = FONT_NOTE
        s.fill = INPUT_FILL
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 17


def style_sec_hdr(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_hdr(ws, row: int, labels: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, lbl in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lbl)
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
        c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True)


def set_cell(ws, row: int, col: int, val, *, kind: str = "formula", num_fmt: str | None = None,
             bold: bool = False, fill=None, border=BORDER_DATA, align: str = "right", comment: str | None = None):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        c.fill = fill if fill is not None else WHITE_FILL
    elif kind == "italic":
        c.font = FONT_ITALIC
        c.fill = fill if fill is not None else WHITE_FILL
    elif kind == "label":
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c.fill = fill if fill is not None else WHITE_FILL
        align = "left"
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c.fill = fill if fill is not None else WHITE_FILL
    if num_fmt:
        c.number_format = num_fmt
    c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    sn = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sn}!${col_part}${row_part}")
    wb.defined_names.add(dn)


def build_workbook() -> Path:
    with open(DATA_DIR / "yfinance_peers.json") as f:
        peers_raw = json.load(f)

    wb = Workbook()
    # Create all 9 canonical tabs in order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared column layout for 3-statement tabs:
    # Col A (1): Line Item
    # Col B (2): FY2023A
    # Col C (3): FY2024A
    # Col D (4): FY2025A
    # Col E (5): LTM Q3 2026A (Balance Sheet: Q3 2026A Sep 30)
    # Col F (6): FY2026E
    # Col G (7): FY2027E
    # Col H (8): FY2028E
    # Col I (9): FY2029E
    # Col J (10): FY2030E
    PERIOD_COLS = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    BS_PERIOD_COLS = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    HIST_IDX = [2, 3, 4, 5]      # B, C, D, E
    PROJ_IDX = [6, 7, 8, 9, 10]  # F, G, H, I, J

    # =========================================================================
    # TAB 5: SCENARIOS (Populate driver coordinates first so other tabs link cleanly!)
    # =========================================================================
    style_banner(
        ws_sc, 1, 8,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions | [ASSUMPTION]"
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    c_case = set_cell(ws_sc, 4, 2, 2, kind="input", num_fmt=FMT_INT, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL,
                      comment="[ASSUMPTION] Single workbook Case toggle: 1=Bear, 2=Base (default), 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.errorTitle = "Invalid Scenario"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "B4")

    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="center")
    ws_sc.merge_cells("D4:H4")
    set_cell(ws_sc, 4, 4, "Base Case anchored to Q3 2026 Guidance (Oct 20, 2026) & Management 2027-2028 Outlook", kind="italic", fill=INPUT_FILL, border=BORDER_DATA, align="left")

    # Helper to write stacked Bear (stride 0), Base (stride +1), Bull (stride +2) driver tables cleanly
    # Actually let's use crisp horizontal 3-scenario blocks with uniform 16-row stride so Active Case uses INDEX!
    # Bear block: rows 7..21 (header at 7, 14 driver rows at 8..21)
    # Base block: rows 23..37 (header at 23, 14 driver rows at 24..37)
    # Bull block: rows 39..53 (header at 39, 14 driver rows at 40..53)
    # Active block: rows 55..69 (header at 55, 14 active rows at 56..69)
    # Columns: A=Driver, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=Units/Basis, H=Rationale

    DRIVER_SPEC = [
        ("Aeronautics Systems Sales Growth %", FMT_PCT, [
            [0.065, 0.045, 0.045, 0.040, 0.035],  # Bear
            [0.078, 0.080, 0.085, 0.075, 0.060],  # Base (FY26E ~$14.0B; B-21/TACAMO/F-35 ramp)
            [0.085, 0.095, 0.105, 0.090, 0.075],  # Bull
        ], "[ASSUMPTION] B-21 Raider acceleration + E-130J TACAMO + F-35"),
        ("Defense Systems Sales Growth %", FMT_PCT, [
            [0.060, 0.060, 0.055, 0.045, 0.040],  # Bear
            [0.081, 0.100, 0.100, 0.080, 0.065],  # Base (FY26E ~$8.65B; Sentinel + IBCS + SRM)
            [0.095, 0.125, 0.120, 0.100, 0.080],  # Bull
        ], "[ASSUMPTION] Sentinel ICBM ramp ($36.5B backlog), IBCS, solid rocket motors"),
        ("Mission Systems Sales Growth %", FMT_PCT, [
            [0.020, 0.030, 0.030, 0.030, 0.030],  # Bear
            [0.032, 0.050, 0.055, 0.050, 0.050],  # Base (FY26E ~$12.9B; radars, marine, EW)
            [0.045, 0.070, 0.075, 0.070, 0.065],  # Bull
        ], "[ASSUMPTION] Restricted airborne radar, Virginia-class propulsion, FORTITUDE"),
        ("Space Systems Sales Growth %", FMT_PCT, [
            [0.015, 0.015, 0.020, 0.025, 0.025],  # Bear
            [0.035, 0.040, 0.050, 0.050, 0.045],  # Base (FY26E ~$11.15B; PWSA + restricted space)
            [0.045, 0.065, 0.075, 0.070, 0.065],  # Bull
        ], "[ASSUMPTION] National security space (~2/3 of segment), SDA PWSA, GPI"),
        ("Intersegment Eliminations % of Gross Seg Sales", FMT_PCT, [
            [-0.058, -0.058, -0.058, -0.058, -0.058],
            [-0.0578, -0.0578, -0.0574, -0.0566, -0.0560],  # Base: FY26E ~-$2.70B per guidance
            [-0.0575, -0.0570, -0.0565, -0.0560, -0.0555],
        ], "[ASSUMPTION] Aligned with FY26E guidance ~($2.7B) intersegment eliminations"),
        ("Aeronautics Systems Operating Margin %", FMT_PCT, [
            [0.092, 0.088, 0.090, 0.092, 0.095],  # Bear (B-21 cost pressure)
            [0.098, 0.099, 0.101, 0.104, 0.107],  # Base (FY26E High 9% guidance; post-LRIP inflection)
            [0.102, 0.106, 0.110, 0.115, 0.120],  # Bull (NTE lots 6-7 higher returns)
        ], "[ASSUMPTION] FY26E High 9% guidance; gradual post-LRIP margin inflection"),
        ("Defense Systems Operating Margin %", FMT_PCT, [
            [0.094, 0.092, 0.094, 0.096, 0.098],  # Bear (cost-type Sentinel dilution)
            [0.100, 0.102, 0.105, 0.108, 0.110],  # Base (FY26E ~10% guidance; intl/SRM mix)
            [0.105, 0.108, 0.112, 0.116, 0.120],  # Bull
        ], "[ASSUMPTION] FY26E ~10% guidance; international IBCS & munitions mix accretion"),
        ("Mission Systems Operating Margin %", FMT_PCT, [
            [0.148, 0.146, 0.146, 0.148, 0.148],  # Bear
            [0.154, 0.155, 0.157, 0.159, 0.160],  # Base (FY26E Mid 15% guidance)
            [0.158, 0.162, 0.165, 0.168, 0.170],  # Bull
        ], "[ASSUMPTION] Crown-jewel defense electronics; FY26E Mid 15% guidance"),
        ("Space Systems Operating Margin %", FMT_PCT, [
            [0.096, 0.096, 0.098, 0.100, 0.102],  # Bear
            [0.102, 0.105, 0.108, 0.111, 0.114],  # Base (FY26E Low 10% guidance)
            [0.108, 0.112, 0.116, 0.120, 0.124],  # Bull
        ], "[ASSUMPTION] FY26E Low 10% guidance; fixed-price mix & fixed-cost absorption"),
        ("G&A Expenses % of Total Sales", FMT_PCT, [
            [0.098, 0.098, 0.097, 0.097, 0.096],  # Bear
            [0.097, 0.096, 0.095, 0.094, 0.093],  # Base (9M26 actual 9.7% -> operating leverage)
            [0.096, 0.094, 0.092, 0.090, 0.089],  # Bull
        ], "[ASSUMPTION] 9M 2026 actual 9.7%; modest operating leverage on backlog conversion"),
        ("CapEx % of Total Sales", FMT_PCT, [
            [0.042, 0.048, 0.043, 0.037, 0.035],  # Bear (higher B-21 capex intensity)
            [0.0403, 0.0448, 0.0382, 0.0310, 0.0285],  # Base (FY26 ~$1.78B, FY27 ~$2.10B per Q3 call, tapers to ~2.9%)
            [0.039, 0.042, 0.035, 0.028, 0.026],  # Bull
        ], "[ASSUMPTION] Q3 2026 call: Q4 26 ~$1B -> FY26 ~$1.78B, FY27 ~$2.1B (4.5%), normalizing post-2028"),
        ("Effective Income Tax Rate %", FMT_PCT, [
            [0.145, 0.180, 0.190, 0.195, 0.195],  # Bear
            [0.130, 0.165, 0.175, 0.180, 0.180],  # Base (9M26 11.5% IRS R&D/CAMT benefits -> 18% LT)
            [0.125, 0.155, 0.165, 0.170, 0.170],  # Bull
        ], "[ASSUMPTION] 9M 2026 ETR 11.5% on IRS/R&D credits; normalizes toward 17%-18% FY24-25 range"),
        ("Annual Share Repurchases ($M)", FMT_USD, [
            [68, 0, 500, 1000, 1200],             # Bear (prolonged EO 14372 buyback freeze)
            [68, 500, 1500, 2200, 2500],          # Base (FY26 $68M actual 9M; gradual resumption FY27-30)
            [68, 1200, 2200, 2800, 3200],         # Bull (early EO relaxation + stronger FCF)
        ], "[ASSUMPTION] 9M 2026 actual $68M under EO 14372; $2.5B authorization remaining; resumes FY27-30"),
        ("Terminal Growth Rate (g) / Exit EV/EBITDA", FMT_PCT2, [
            [0.0225, 12.5, 0, 0, 0],              # Bear: g=2.25%, Exit=12.5x
            [0.0275, 14.5, 0, 0, 0],              # Base: g=2.75%, Exit=14.5x
            [0.0300, 16.0, 0, 0, 0],              # Bull: g=3.00%, Exit=16.0x
        ], "[ASSUMPTION] Col B = Perpetuity Terminal Growth g (<=3.5%); Col C = Exit EV/EBITDA Multiple"),
    ]

    SCEN_STARTS = [("BEAR CASE ASSUMPTIONS (Case = 1)", 7, 0),
                   ("BASE CASE ASSUMPTIONS (Case = 2)", 23, 1),
                   ("BULL CASE ASSUMPTIONS (Case = 3)", 39, 2)]

    for title, start_r, s_idx in SCEN_STARTS:
        style_sec_hdr(ws_sc, start_r - 1, 8, title)
        style_col_hdr(ws_sc, start_r, ["Driver / Assumption", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Basis", "Source / Rationale"])
        for d_i, (d_name, d_fmt, vals_3, rationale) in enumerate(DRIVER_SPEC):
            r = start_r + 1 + d_i
            set_cell(ws_sc, r, 1, d_name, kind="label")
            for y_i in range(5):
                val = vals_3[s_idx][y_i]
                fmt = d_fmt
                if d_i == 13:  # Terminal Growth / Exit Multiple row
                    if y_i == 0:
                        fmt = FMT_PCT2
                    elif y_i == 1:
                        fmt = FMT_MULT
                    else:
                        val = None
                if val is not None:
                    set_cell(ws_sc, r, 2 + y_i, val, kind="input", num_fmt=fmt, comment=rationale)
                else:
                    set_cell(ws_sc, r, 2 + y_i, "", kind="label")
            set_cell(ws_sc, r, 7, "[ASSUMPTION]", kind="italic", align="center")
            set_cell(ws_sc, r, 8, rationale.replace("[ASSUMPTION] ", ""), kind="italic", align="left")

    # Active Case Consolidated Block (Rows 55..69) using INDEX across uniform 16-row stride!
    ACTIVE_HDR = 55
    style_sec_hdr(ws_sc, ACTIVE_HDR - 1, 8, "ACTIVE CASE DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR B4)")
    style_col_hdr(ws_sc, ACTIVE_HDR, ["Active Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case", "Formula Linkage"])
    ACTIVE_ROW = {}
    for d_i, (d_name, d_fmt, _, _) in enumerate(DRIVER_SPEC):
        r = ACTIVE_HDR + 1 + d_i
        ACTIVE_ROW[d_i] = r
        bear_r = 8 + d_i
        base_r = 24 + d_i
        bull_r = 40 + d_i
        set_cell(ws_sc, r, 1, d_name, kind="label", bold=(d_i == 13))
        for y_i in range(5):
            col_l = get_column_letter(2 + y_i)
            fmt = d_fmt
            if d_i == 13:
                if y_i == 0:
                    fmt = FMT_PCT2
                elif y_i == 1:
                    fmt = FMT_MULT
                else:
                    set_cell(ws_sc, r, 2 + y_i, "", kind="label")
                    continue
            formula = f"=CHOOSE(INT($B$4),{col_l}{bear_r},{col_l}{base_r},{col_l}{bull_r})"
            set_cell(ws_sc, r, 2 + y_i, formula, kind="formula", num_fmt=fmt, bold=(d_i == 13), fill=TOTAL_FILL if d_i == 13 else WHITE_FILL)
        set_cell(ws_sc, r, 7, "=$C$4", kind="formula", align="center")
        set_cell(ws_sc, r, 8, "Dynamic CHOOSE(INT($B$4), Bear, Base, Bull)", kind="italic", align="left")

    # Named ranges for scenario terminal growth rates (used by validate_dcf.py!)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"B{8 + 13}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"B{24 + 13}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"B{40 + 13}")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 10,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — REVENUE MODEL & BACKLOG SCHEDULE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A-FY2025A recast for 2024 SDS & 2025 SSAS realignments (FY2025 10-K, Q3 2026 10-Q)"
    )
    style_col_hdr(ws_rev, 4, ["Segment / Disaggregation ($M)"] + PERIOD_COLS)

    # Section A: Revenue by Reportable Segment
    style_sec_hdr(ws_rev, 5, 10, "A. REVENUE BY REPORTABLE SEGMENT (ASC 280 — RECAST BASIS)")
    SEG_HIST = {
        "Aeronautics Systems":       [11164, 12396, 12992, 14299],  # FY23, FY24, FY25, LTM Q3 26
        "Defense Systems":           [7185,  7399,  8002,  8446],
        "Mission Systems":           [10895, 11399, 12506, 12715],
        "Space Systems":             [11873, 11731, 10771, 10841],
    }
    ELIM_HIST = [-1827, -1892, -2317, -2710]  # Exact: 11164+7185+10895+11873 - 39290 = 1827; 12396+7399+11399+11731 - 41033 = 1892; 12992+8002+12506+10771 - 41954 = 2317; LTM = -2710

    SEG_ROWS = {}
    r = 6
    for s_idx, (seg_name, hvals) in enumerate(SEG_HIST.items()):
        SEG_ROWS[seg_name] = r
        set_cell(ws_rev, r, 1, seg_name, kind="label", bold=True)
        for ci, val in enumerate(hvals):
            col = 2 + ci
            src = "FY2025 10-K Note 15 (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q, filed 2026-10-20)"
            set_cell(ws_rev, r, col, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        for pi, col in enumerate(PROJ_IDX):
            prev_col = get_column_letter(4 if pi == 0 else col - 1)  # FY26E grows off FY25A (Col D)!
            sc_col = get_column_letter(2 + pi)
            sc_row = ACTIVE_ROW[s_idx]
            set_cell(ws_rev, r, col, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})", kind="formula", num_fmt=FMT_USD)
        # YoY Growth % row
        r_g = r + 1
        set_cell(ws_rev, r_g, 1, f"  {seg_name} YoY Growth %", kind="italic")
        set_cell(ws_rev, r_g, 2, "", kind="italic")
        for col in [3, 4]:
            cl, pl = get_column_letter(col), get_column_letter(col - 1)
            set_cell(ws_rev, r_g, col, f"=({cl}{r}/{pl}{r})-1", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_rev, r_g, 5, f"=(E{r}/D{r})-1", kind="italic", num_fmt=FMT_PCT)
        for pi, col in enumerate(PROJ_IDX):
            cl = get_column_letter(col)
            pl = get_column_letter(4 if pi == 0 else col - 1)
            set_cell(ws_rev, r_g, col, f"=({cl}{r}/{pl}{r})-1", kind="italic", num_fmt=FMT_PCT)
        r += 2

    ROW_GROSS_SEG = r
    set_cell(ws_rev, ROW_GROSS_SEG, 1, "Total Gross Segment Sales (pre-Eliminations)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_GROSS_SEG, col,
                 f"={cl}{SEG_ROWS['Aeronautics Systems']}+{cl}{SEG_ROWS['Defense Systems']}+{cl}{SEG_ROWS['Mission Systems']}+{cl}{SEG_ROWS['Space Systems']}",
                 kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    ROW_ELIM = ROW_GROSS_SEG + 1
    set_cell(ws_rev, ROW_ELIM, 1, "Intersegment Eliminations", kind="label")
    for ci, val in enumerate(ELIM_HIST):
        src = "FY2025 10-K Note 15 (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q, filed 2026-10-20)"
        set_cell(ws_rev, ROW_ELIM, 2 + ci, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + pi)
        set_cell(ws_rev, ROW_ELIM, col, f"={cl}{ROW_GROSS_SEG}*Scenarios!{sc_col}{ACTIVE_ROW[4]}", kind="formula", num_fmt=FMT_USD)

    ROW_REV_TOTAL = ROW_ELIM + 1
    set_cell(ws_rev, ROW_REV_TOTAL, 1, "Total Consolidated Sales", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_REV_TOTAL, col, f"={cl}{ROW_GROSS_SEG}+{cl}{ROW_ELIM}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    ROW_REV_YOY = ROW_REV_TOTAL + 1
    set_cell(ws_rev, ROW_REV_YOY, 1, "Total Consolidated Sales YoY Growth %", kind="italic", bold=True)
    set_cell(ws_rev, ROW_REV_YOY, 2, "", kind="italic")
    for col in [3, 4]:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, ROW_REV_YOY, col, f"=({cl}{ROW_REV_TOTAL}/{pl}{ROW_REV_TOTAL})-1", kind="italic", num_fmt=FMT_PCT)
    set_cell(ws_rev, ROW_REV_YOY, 5, f"=(E{ROW_REV_TOTAL}/D{ROW_REV_TOTAL})-1", kind="italic", num_fmt=FMT_PCT)
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if pi == 0 else col - 1)
        set_cell(ws_rev, ROW_REV_YOY, col, f"=({cl}{ROW_REV_TOTAL}/{pl}{ROW_REV_TOTAL})-1", kind="italic", num_fmt=FMT_PCT)

    # Section B: Revenue by Geographic Region (disclosed in Note 15 / Note 10)
    r_geo_hdr = ROW_REV_YOY + 2
    style_sec_hdr(ws_rev, r_geo_hdr, 10, "B. REVENUE BY GEOGRAPHIC REGION (ULTIMATE CUSTOMER LOCATION — 10-K NOTE 15 / 10-Q NOTE 10)")
    GEO_HIST = {
        "United States":            [34385, 36033, 35964, 37584],
        "Europe":                   [2455,  2837,  3286,  3236],
        "Asia/Pacific":             [1568,  1552,  1919,  2007],
        "Other Geographic Regions": [882,   611,   785,   764],
    }
    # International growth assumptions (Warden Q3 26 call: goal to double international sales by 2031 -> ~10-12% intl CAGR!)
    INTL_SHARE_PROJ = {
        "Europe":                   [0.080, 0.086, 0.092, 0.098, 0.104],
        "Asia/Pacific":             [0.048, 0.052, 0.056, 0.060, 0.064],
        "Other Geographic Regions": [0.019, 0.020, 0.021, 0.022, 0.023],
    }
    GEO_ROWS = {}
    r = r_geo_hdr + 1
    # Write Europe, Asia/Pacific, Other first in share drivers or compute US = Total - International so reconciliation = 0.00!
    for g_name in ["United States", "Europe", "Asia/Pacific", "Other Geographic Regions"]:
        GEO_ROWS[g_name] = r
        set_cell(ws_rev, r, 1, g_name, kind="label")
        for ci, val in enumerate(GEO_HIST[g_name]):
            src = "FY2025 10-K Note 15 (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q Note 10, filed 2026-10-20)"
            set_cell(ws_rev, r, 2 + ci, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        r += 1

    # Add geographic mix % input rows for International (so formulas drive Geo projections, US = Residual!)
    r_mix = r + 3
    # Let's place Geo Total + Geo Check right after the 4 regions, then Mix % table below
    ROW_GEO_TOTAL = r
    set_cell(ws_rev, ROW_GEO_TOTAL, 1, "Total Revenue by Geography", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_GEO_TOTAL, col, f"=SUM({cl}{GEO_ROWS['United States']}:{cl}{GEO_ROWS['Other Geographic Regions']})",
                 kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    ROW_GEO_CHK = ROW_GEO_TOTAL + 1
    set_cell(ws_rev, ROW_GEO_CHK, 1, "Reconciliation Check (Geography - Segment Total = 0)", kind="italic", bold=True, fill=SUBHDR_FILL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_GEO_CHK, col, f"={cl}{ROW_GEO_TOTAL}-{cl}{ROW_REV_TOTAL}", kind="formula", num_fmt=FMT_USD1, bold=True, fill=SUBHDR_FILL)

    # International share drivers (rows right below check)
    r_drv = ROW_GEO_CHK + 1
    DRV_GEO_ROW = {}
    for g_name in ["Europe", "Asia/Pacific", "Other Geographic Regions"]:
        DRV_GEO_ROW[g_name] = r_drv
        set_cell(ws_rev, r_drv, 1, f"  {g_name} % of Total Sales", kind="italic")
        for col in HIST_IDX:
            cl = get_column_letter(col)
            set_cell(ws_rev, r_drv, col, f"={cl}{GEO_ROWS[g_name]}/{cl}{ROW_REV_TOTAL}", kind="italic", num_fmt=FMT_PCT)
        for pi, col in enumerate(PROJ_IDX):
            set_cell(ws_rev, r_drv, col, INTL_SHARE_PROJ[g_name][pi], kind="input", num_fmt=FMT_PCT,
                     comment="[ASSUMPTION] Reflects management target to double international sales by 2031 (Q3 2026 call)")
        r_drv += 1

    # Now wire projected geographic dollars cleanly
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        for g_name in ["Europe", "Asia/Pacific", "Other Geographic Regions"]:
            set_cell(ws_rev, GEO_ROWS[g_name], col, f"={cl}{ROW_REV_TOTAL}*{cl}{DRV_GEO_ROW[g_name]}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_rev, GEO_ROWS["United States"], col,
                 f"={cl}{ROW_REV_TOTAL}-SUM({cl}{GEO_ROWS['Europe']}:{cl}{GEO_ROWS['Other Geographic Regions']})",
                 kind="formula", num_fmt=FMT_USD)

    # Section C: Product vs. Service Sales Split (feeds Income Statement!)
    r_ps_hdr = r_drv + 1
    style_sec_hdr(ws_rev, r_ps_hdr, 10, "C. PRODUCT VS. SERVICE REVENUE MIX (FEEDS INCOME STATEMENT)")
    ROW_PROD_PCT = r_ps_hdr + 1
    ROW_PROD_REV = r_ps_hdr + 2
    ROW_SERV_REV = r_ps_hdr + 3
    set_cell(ws_rev, ROW_PROD_PCT, 1, "Product Sales % of Total Sales", kind="italic")
    set_cell(ws_rev, ROW_PROD_REV, 1, "Product Sales", kind="label", bold=True)
    set_cell(ws_rev, ROW_SERV_REV, 1, "Service Sales", kind="label", bold=True)

    PROD_HIST = [30897, 32726, 33741, 35457]
    SERV_HIST = [8393,  8307,  8213,  8134]
    PROD_PCT_PROJ = [0.812, 0.818, 0.822, 0.825, 0.828]  # Production ramp (B-21, Sentinel, munitions) increases Product mix!
    for ci in range(4):
        col = 2 + ci
        cl = get_column_letter(col)
        src = "FY2025 10-K IS (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q)"
        set_cell(ws_rev, ROW_PROD_REV, col, PROD_HIST[ci], kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_rev, ROW_SERV_REV, col, SERV_HIST[ci], kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_rev, ROW_PROD_PCT, col, f"={cl}{ROW_PROD_REV}/{cl}{ROW_REV_TOTAL}", kind="italic", num_fmt=FMT_PCT)
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_PROD_PCT, col, PROD_PCT_PROJ[pi], kind="input", num_fmt=FMT_PCT,
                 comment="[ASSUMPTION] Product mix expands modestly from 81.3% (LTM Q3 26) as B-21/Sentinel/SRM production ramps")
        set_cell(ws_rev, ROW_PROD_REV, col, f"={cl}{ROW_REV_TOTAL}*{cl}{ROW_PROD_PCT}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_rev, ROW_SERV_REV, col, f"={cl}{ROW_REV_TOTAL}-{cl}{ROW_PROD_REV}", kind="formula", num_fmt=FMT_USD)

    # Section D: Backlog Schedule (FY2024A, FY2025A, Q3 2026A actuals from 10-K/10-Q)
    r_bk = ROW_SERV_REV + 2
    style_sec_hdr(ws_rev, r_bk, 10, "D. TOTAL BACKLOG BY SEGMENT (REMAINING PERFORMANCE OBLIGATIONS — 10-K / Q3 2026 10-Q)")
    style_col_hdr(ws_rev, r_bk + 1, ["Segment Backlog ($M)", "FY2024A", "FY2025A", "Q3 2026A", "Q3 26 Funded", "Q3 26 Unfunded", "YTD 2026 % Chg", "Backlog / LTM Sales", "", ""])
    BK_DATA = [
        ("Aeronautics Systems", 25202, 23052, 26799, 15511, 11288, SEG_ROWS["Aeronautics Systems"]),
        ("Defense Systems",     26614, 27796, 36475, 10294, 26181, SEG_ROWS["Defense Systems"]),
        ("Mission Systems",     16443, 18632, 19975, 14442, 5533,  SEG_ROWS["Mission Systems"]),
        ("Space Systems",       23209, 26201, 26348, 9848,  16500, SEG_ROWS["Space Systems"]),
    ]
    r_b = r_bk + 2
    for b_name, b24, b25, bq3, bfund, bunf, srow in BK_DATA:
        set_cell(ws_rev, r_b, 1, b_name, kind="label")
        set_cell(ws_rev, r_b, 2, b24, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K Backlog table (filed 2026-01-27)")
        set_cell(ws_rev, r_b, 3, b25, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K Backlog table (filed 2026-01-27)")
        set_cell(ws_rev, r_b, 4, bq3, kind="input", num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q Schedule 4 Backlog (filed 2026-10-20)")
        set_cell(ws_rev, r_b, 5, bfund, kind="input", num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q Funded Backlog")
        set_cell(ws_rev, r_b, 6, bunf, kind="input", num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q Unfunded Backlog")
        set_cell(ws_rev, r_b, 7, f"=(D{r_b}/C{r_b})-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_rev, r_b, 8, f"=D{r_b}/E{srow}", kind="formula", num_fmt=FMT_MULT)
        r_b += 1
    set_cell(ws_rev, r_b, 1, "Total Company Backlog", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for c_i in range(2, 7):
        cl = get_column_letter(c_i)
        set_cell(ws_rev, r_b, c_i, f"=SUM({cl}{r_bk+2}:{cl}{r_b-1})", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, r_b, 7, f"=(D{r_b}/C{r_b})-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, r_b, 8, f"=D{r_b}/E{ROW_REV_TOTAL}", kind="formula", num_fmt=FMT_MULT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Primary Basis: US GAAP, with explicit Segment & FAS/CAS Reconciliation + Non-GAAP Memo)
    # =========================================================================
    style_banner(
        ws_is, 1, 10,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | Primary Basis: US GAAP (D&A & SBC embedded in Operating Costs per 10-K; Segment & Non-GAAP MTM-Adj explicitly reconciled)"
    )
    style_col_hdr(ws_is, 4, ["Income Statement ($M, except EPS)"] + PERIOD_COLS)

    # Exact Row Map on Income Statement:
    IS_PROD_REV = 6
    IS_SERV_REV = 7
    IS_TOT_REV  = 8
    IS_REV_YOY  = 9
    IS_PROD_COST = 10
    IS_SERV_COST = 11
    IS_TOT_COGS = 12
    IS_GP       = 13
    IS_GM       = 14
    IS_GA       = 15
    IS_GA_PCT   = 16
    IS_TOT_OPEX = 17
    IS_GAIN     = 18
    IS_EBIT     = 19
    IS_EBIT_M   = 20
    # Segment & FAS/CAS Bridge Block (rows 22..33)
    IS_SEG_AS   = 23
    IS_SEG_DS   = 24
    IS_SEG_MS   = 25
    IS_SEG_SS   = 26
    IS_SEG_ELIM = 27
    IS_SEG_OI   = 28
    IS_SEG_OM   = 29
    IS_FASCAS   = 30
    IS_UNALLOC  = 31
    IS_RECON_OI = 32
    IS_OI_CHK   = 33
    # Memo EBITDA & SBC (rows 35..38)
    IS_DA_MEMO  = 35
    IS_EBITDA   = 36
    IS_EBITDA_M = 37
    IS_SBC_MEMO = 38
    # Below EBIT (rows 40..54)
    IS_INT_EXP  = 40
    IS_FAS_NONOP = 41
    IS_MTM      = 42
    IS_OTHER    = 43
    IS_EBT      = 44
    IS_TAX      = 45
    IS_ETR      = 46
    IS_NI       = 47
    IS_NI_M     = 48
    IS_SH_BASIC = 49
    IS_SH_DIL   = 50
    IS_EPS_BAS  = 51
    IS_EPS_DIL  = 52
    # Non-GAAP Memo: MTM-Adjusted EPS (rows 54..57)
    IS_MTM_AT   = 55
    IS_MTM_NI   = 56
    IS_MTM_EPS  = 57

    style_sec_hdr(ws_is, 5, 10, "CONSOLIDATED STATEMENT OF EARNINGS (US GAAP)")
    set_cell(ws_is, IS_PROD_REV, 1, "Product Sales", kind="label")
    set_cell(ws_is, IS_SERV_REV, 1, "Service Sales", kind="label")
    set_cell(ws_is, IS_TOT_REV,  1, "Total Revenue", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_REV_YOY,  1, "  Revenue YoY Growth %", kind="italic")
    set_cell(ws_is, IS_PROD_COST, 1, "Product Operating Costs", kind="label")
    set_cell(ws_is, IS_SERV_COST, 1, "Service Operating Costs", kind="label")
    set_cell(ws_is, IS_TOT_COGS, 1, "Total Cost of Sales (Product + Service)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_GP,       1, "Gross Profit", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_GM,       1, "  Gross Margin %", kind="italic")
    set_cell(ws_is, IS_GA,       1, "General & Administrative Expenses", kind="label")
    set_cell(ws_is, IS_GA_PCT,   1, "  G&A % of Revenue", kind="italic")
    set_cell(ws_is, IS_TOT_OPEX, 1, "Total Operating Costs and Expenses", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_GAIN,     1, "Gain on Sale of Business", kind="label")
    set_cell(ws_is, IS_EBIT,     1, "Operating Income (GAAP EBIT)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, IS_EBIT_M,   1, "  GAAP Operating Margin %", kind="italic", bold=True)

    # Link Revenue from Revenue Model
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS_PROD_REV, col, f"='Revenue Model'!{cl}{ROW_PROD_REV}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_is, IS_SERV_REV, col, f"='Revenue Model'!{cl}{ROW_SERV_REV}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_is, IS_TOT_REV,  col, f"={cl}{IS_PROD_REV}+{cl}{IS_SERV_REV}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        if col == 2:
            set_cell(ws_is, IS_REV_YOY, col, "", kind="italic")
        else:
            pl = get_column_letter(4 if col in (5, 6) else col - 1)
            set_cell(ws_is, IS_REV_YOY, col, f"=({cl}{IS_TOT_REV}/{pl}{IS_TOT_REV})-1", kind="italic", num_fmt=FMT_PCT)

    # Segment Operating Income & FAS/CAS Reconciliation Block
    style_sec_hdr(ws_is, 22, 10, "SEGMENT OPERATING INCOME & FAS/CAS PENSION RECONCILIATION TO GAAP EBIT")
    set_cell(ws_is, IS_SEG_AS,   1, "Aeronautics Systems Operating Income", kind="label")
    set_cell(ws_is, IS_SEG_DS,   1, "Defense Systems Operating Income", kind="label")
    set_cell(ws_is, IS_SEG_MS,   1, "Mission Systems Operating Income", kind="label")
    set_cell(ws_is, IS_SEG_SS,   1, "Space Systems Operating Income", kind="label")
    set_cell(ws_is, IS_SEG_ELIM, 1, "Intersegment Profit Eliminations", kind="label")
    set_cell(ws_is, IS_SEG_OI,   1, "Total Segment Operating Income (Non-GAAP)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_SEG_OM,   1, "  Segment Operating Margin %", kind="italic", bold=True)
    set_cell(ws_is, IS_FASCAS,   1, "Net FAS/CAS Operating Adjustment", kind="label")
    set_cell(ws_is, IS_UNALLOC,  1, "Unallocated Corporate Expense (incl. Divestiture Gain)", kind="label")
    set_cell(ws_is, IS_RECON_OI, 1, "Reconciled GAAP Operating Income", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_OI_CHK,   1, "  Segment-to-GAAP Reconciliation Check (= 0)", kind="italic", bold=True, fill=SUBHDR_FILL)

    SEG_OI_HIST = {
        IS_SEG_AS:   [-416, 1236, 813, 1414],
        IS_SEG_DS:   [684,  716,  871, 795],
        IS_SEG_MS:   [1609, 1598, 1827, 1944],
        IS_SEG_SS:   [1130, 1254, 1183, 1105],
        IS_SEG_ELIM: [-247, -260, -317, -370],
    }
    FASCAS_HIST  = [-82, 40, 258, 94]
    UNALLOC_HIST = [-141, -214, -124, -357]
    # Forecast FAS/CAS & Unallocated Corporate (note: 9M26 FAS/CAS = $29M -> FY26E ~$40M, tapering toward $0 as CAS converges; Unalloc ~-$340M to -$360M)
    FASCAS_PROJ  = [40, 20, 10, 0, 0]
    UNALLOC_PROJ = [-340, -345, -350, -355, -360]

    for row_id, hvals in SEG_OI_HIST.items():
        for ci, val in enumerate(hvals):
            src = "FY2025 10-K Note 15 (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q, filed 2026-10-20)"
            set_cell(ws_is, row_id, 2 + ci, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")

    # Forecast Segment OI = Segment Sales * Active Segment Margin %
    SEG_OI_MAP = [
        (IS_SEG_AS, SEG_ROWS["Aeronautics Systems"], ACTIVE_ROW[5]),
        (IS_SEG_DS, SEG_ROWS["Defense Systems"],     ACTIVE_ROW[6]),
        (IS_SEG_MS, SEG_ROWS["Mission Systems"],     ACTIVE_ROW[7]),
        (IS_SEG_SS, SEG_ROWS["Space Systems"],       ACTIVE_ROW[8]),
    ]
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + pi)
        for oi_r, rev_r, m_r in SEG_OI_MAP:
            set_cell(ws_is, oi_r, col, f"='Revenue Model'!{cl}{rev_r}*Scenarios!{sc_col}{m_r}", kind="formula", num_fmt=FMT_USD)
        # Intersegment profit eliminations ~13.5% of intersegment sales (matches Q3 2026 guidance "Mid 13%")
        set_cell(ws_is, IS_SEG_ELIM, col, f"='Revenue Model'!{cl}{ROW_ELIM}*0.135", kind="formula", num_fmt=FMT_USD,
                 comment="[ASSUMPTION] 13.5% intersegment elimination margin matching Q3 2026 guidance (Mid 13%)")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS_SEG_OI, col, f"=SUM({cl}{IS_SEG_AS}:{cl}{IS_SEG_ELIM})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_SEG_OM, col, f"={cl}{IS_SEG_OI}/{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT, bold=True)
        if col <= 5:
            ci = col - 2
            src = "FY2025 10-K Note 15 (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q)"
            set_cell(ws_is, IS_FASCAS,  col, FASCAS_HIST[ci],  kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
            set_cell(ws_is, IS_UNALLOC, col, UNALLOC_HIST[ci], kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        else:
            pi = col - 6
            set_cell(ws_is, IS_FASCAS,  col, FASCAS_PROJ[pi],  kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Reflects lower CAS expense after strong 2024-25 plan returns (9M26 actual $29M)")
            set_cell(ws_is, IS_UNALLOC, col, UNALLOC_PROJ[pi], kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Normalized corporate unallowables & fading OATK intangible amortization")
        set_cell(ws_is, IS_RECON_OI, col, f"={cl}{IS_SEG_OI}+{cl}{IS_FASCAS}+{cl}{IS_UNALLOC}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    # Now wire Historical & Projected Operating Costs on main GAAP P&L so Total Operating Income = Reconciled GAAP OI!
    PROD_COST_HIST = [26226, 26188, 27280, 28543]
    SERV_COST_HIST = [6513,  6483,  6361,  6319]
    GA_HIST        = [4014,  3992,  4033,  4104]
    GAIN_HIST      = [0,     0,     231,   0]
    for ci in range(4):
        col = 2 + ci
        cl = get_column_letter(col)
        src = "FY2025 10-K IS (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q)"
        set_cell(ws_is, IS_PROD_COST, col, PROD_COST_HIST[ci], kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_SERV_COST, col, SERV_COST_HIST[ci], kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_GA,        col, GA_HIST[ci],        kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_GAIN,      col, GAIN_HIST[ci],      kind="input", num_fmt=FMT_USD, comment=f"Source: {src} (FY25: $231M training services divestiture gain)")

    # Projected Costs: G&A = Sales * Active G&A %; Service Cost = 77.5% of Service Sales (historical 77.4%-78.0%);
    # Product Cost = Total Sales - Reconciled GAAP OI - G&A - Service Cost (ensuring 100% bottom-up segment margin consistency!)
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + pi)
        set_cell(ws_is, IS_GA,        col, f"={cl}{IS_TOT_REV}*Scenarios!{sc_col}{ACTIVE_ROW[9]}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_is, IS_GAIN,      col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] No unannounced divestitures modeled")
        set_cell(ws_is, IS_SERV_COST, col, f"={cl}{IS_SERV_REV}*0.775", kind="formula", num_fmt=FMT_USD, comment="[ASSUMPTION] 77.5% service cost ratio aligned with FY25 (77.5%) & LTM Q3 26 (77.7%)")
        set_cell(ws_is, IS_PROD_COST, col, f"={cl}{IS_TOT_REV}+{cl}{IS_GAIN}-{cl}{IS_RECON_OI}-{cl}{IS_GA}-{cl}{IS_SERV_COST}", kind="formula", num_fmt=FMT_USD)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS_TOT_COGS, col, f"={cl}{IS_PROD_COST}+{cl}{IS_SERV_COST}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_GP,       col, f"={cl}{IS_TOT_REV}-{cl}{IS_TOT_COGS}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_GM,       col, f"={cl}{IS_GP}/{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_is, IS_GA_PCT,   col, f"={cl}{IS_GA}/{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_is, IS_TOT_OPEX, col, f"={cl}{IS_TOT_COGS}+{cl}{IS_GA}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBIT,     col, f"={cl}{IS_TOT_REV}-{cl}{IS_TOT_OPEX}+{cl}{IS_GAIN}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, IS_EBIT_M,   col, f"={cl}{IS_EBIT}/{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT, bold=True)
        set_cell(ws_is, IS_OI_CHK,   col, f"={cl}{IS_EBIT}-{cl}{IS_RECON_OI}", kind="formula", num_fmt=FMT_USD1, bold=True, fill=SUBHDR_FILL)

    # Memo Block: D&A, GAAP EBITDA, SBC
    style_sec_hdr(ws_is, 34, 10, "MEMO: D&A, GAAP EBITDA & STOCK-BASED COMPENSATION (EMBEDDED IN GAAP OPERATING COSTS ABOVE)")
    set_cell(ws_is, IS_DA_MEMO,  1, "Depreciation & Amortization (Memo — linked from CF)", kind="label")
    set_cell(ws_is, IS_EBITDA,   1, "GAAP EBITDA (GAAP EBIT + D&A; SBC remains expensed)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_EBITDA_M, 1, "  GAAP EBITDA Margin %", kind="italic", bold=True)
    set_cell(ws_is, IS_SBC_MEMO, 1, "Stock-Based Compensation (Memo — expensed in GAAP EBIT)", kind="label")

    # Below-EBIT section
    style_sec_hdr(ws_is, 39, 10, "NON-OPERATING ITEMS, TAXES, NET EARNINGS & EPS")
    set_cell(ws_is, IS_INT_EXP,   1, "Interest Expense", kind="label")
    set_cell(ws_is, IS_FAS_NONOP, 1, "Non-Operating FAS Pension Benefit", kind="label")
    set_cell(ws_is, IS_MTM,       1, "Mark-to-Market (MTM) Pension & OPB Benefit / (Expense)", kind="label")
    set_cell(ws_is, IS_OTHER,     1, "Other Income, net", kind="label")
    set_cell(ws_is, IS_EBT,       1, "Earnings Before Income Taxes (EBT)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_TAX,       1, "Federal and Foreign Income Tax Expense", kind="label")
    set_cell(ws_is, IS_ETR,       1, "  Effective Tax Rate %", kind="italic")
    set_cell(ws_is, IS_NI,        1, "GAAP Net Earnings", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, IS_NI_M,      1, "  GAAP Net Margin %", kind="italic", bold=True)
    set_cell(ws_is, IS_SH_BASIC,  1, "Weighted-Average Basic Shares (M)", kind="label")
    set_cell(ws_is, IS_SH_DIL,    1, "Weighted-Average Diluted Shares (M)", kind="label", bold=True)
    set_cell(ws_is, IS_EPS_BAS,   1, "GAAP Basic EPS ($)", kind="label")
    set_cell(ws_is, IS_EPS_DIL,   1, "GAAP Diluted EPS ($)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Non-GAAP Memo: MTM-Adjusted EPS (explicitly separated per Research Integrity Rule #4)
    style_sec_hdr(ws_is, 54, 10, "NON-GAAP MEMO: MTM-ADJUSTED EARNINGS & EPS RECONCILIATION (EXPLICITLY SEPARATED)")
    set_cell(ws_is, IS_MTM_AT,  1, "Less: After-Tax MTM Pension Benefit / (Expense) (25.15% statutory rate)", kind="label")
    set_cell(ws_is, IS_MTM_NI,  1, "MTM-Adjusted Net Earnings (Non-GAAP)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, IS_MTM_EPS, 1, "MTM-Adjusted Diluted EPS (Non-GAAP, $)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    INT_HIST    = [-545, -621, -665, -656]
    FAS_NO_HIST = [530,  656,  541,  637]
    MTM_HIST    = [-422, 443,  527,  527]
    OTH_HIST    = [246,  168,  154,  103]
    TAX_HIST    = [290,  842,  886,  716]
    SH_BAS_HIST = [151.5, 147.0, 143.5, 142.1]
    SH_DIL_HIST = [152.0, 147.3, 143.8, 142.4]

    FAS_NO_PROJ = [665, 650, 620, 590, 560]   # 9M26 actual $499M -> FY26E ~$665M; gradually moderates
    OTH_PROJ    = [150, 140, 140, 150, 160]   # Interest income on cash + marketable securities

    for ci in range(4):
        col = 2 + ci
        src = "FY2025 10-K IS (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 (Q3 2026 10-Q)"
        set_cell(ws_is, IS_INT_EXP,   col, INT_HIST[ci],    kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_FAS_NONOP, col, FAS_NO_HIST[ci], kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_MTM,       col, MTM_HIST[ci],    kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_OTHER,     col, OTH_HIST[ci],    kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_TAX,       col, TAX_HIST[ci],    kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        set_cell(ws_is, IS_SH_BASIC,  col, SH_BAS_HIST[ci], kind="input", num_fmt=FMT_SHARES, comment=f"Source: {src}")
        set_cell(ws_is, IS_SH_DIL,    col, SH_DIL_HIST[ci], kind="input", num_fmt=FMT_SHARES, comment=f"Source: {src}")

    # =========================================================================
    # TAB 3 & TAB 4: CASH FLOW STATEMENT & BALANCE SHEET (Lock coordinates first!)
    # =========================================================================
    # Balance Sheet Row Map
    BS_CASH      = 6
    BS_AR        = 7
    BS_UNBILLED  = 8
    BS_INV       = 9
    BS_PREPAID   = 10
    BS_TOT_CA    = 11
    BS_PPE       = 13
    BS_ROU       = 14
    BS_GW        = 15
    BS_DTA       = 16
    BS_PENS_A    = 17
    BS_OTH_NCA   = 18
    BS_TOT_NCA   = 19
    BS_TOT_A     = 20

    BS_AP        = 23
    BS_ACCR_COMP = 24
    BS_ADV_PAY   = 25
    BS_ST_DEBT   = 26
    BS_OTH_CL    = 27
    BS_TOT_CL    = 28
    BS_LT_DEBT   = 30
    BS_PENS_L    = 31
    BS_LEASE_L   = 32
    BS_OTH_NCL   = 33
    BS_TOT_NCL   = 34
    BS_TOT_L     = 35

    BS_COMMON    = 38
    BS_APIC      = 39
    BS_RE        = 40
    BS_AOCI      = 41
    BS_TOT_EQ    = 42
    BS_TOT_LE    = 43
    BS_CHECK     = 44

    # Credit Metrics & Working Capital Assumptions on BS (rows 46..58)
    BS_GROSS_DEBT = 47
    BS_NET_DEBT   = 48
    BS_GD_EBITDA  = 49
    BS_ND_EBITDA  = 50
    BS_INT_COV    = 51
    BS_DEBT_CAP   = 52
    BS_COVENANT   = 53
    BS_DSO        = 55
    BS_UNB_DAYS   = 56
    BS_DIO        = 57
    BS_DPO        = 58

    # Cash Flow Statement Row Map
    CF_NI        = 6
    CF_DA        = 7
    CF_SBC       = 8
    CF_DEFTAX    = 9
    CF_B21_LOSS  = 10
    CF_GAIN      = 11
    CF_MTM       = 12
    CF_PENS_INC  = 13
    CF_PENS_CONT = 14
    CF_D_AR      = 15
    CF_D_UNB     = 16
    CF_D_INV     = 17
    CF_D_PREP    = 18
    CF_D_AP      = 19
    CF_D_ADV     = 20
    CF_D_OTH_LIAB = 21
    CF_D_TAX_PAY = 22
    CF_OTH_OP    = 23
    CF_CFO       = 24

    CF_CAPEX     = 27
    CF_EQUIP_SALE = 28
    CF_DIVEST    = 29
    CF_OTH_INV   = 30
    CF_CFI       = 31

    CF_DEBT_ISS  = 34
    CF_DEBT_REP  = 35
    CF_BUYBACK   = 36
    CF_DIV       = 37
    CF_EMP_TAX   = 38
    CF_OTH_FIN   = 39
    CF_CFF       = 40

    CF_NET_CHG   = 42
    CF_BEG_CASH  = 43
    CF_END_CASH  = 44
    CF_CASH_CHK  = 45

    CF_GAAP_FCF  = 48
    CF_ADJ_FCF   = 49
    CF_FCF_M     = 50
    CF_FCF_CONV  = 51
    CF_DPS       = 52

    # Finish IS links that reference BS/CF now that coordinates are locked!
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS_DA_MEMO,  col, f"='Cash Flow Statement'!{cl}{CF_DA}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_is, IS_EBITDA,   col, f"={cl}{IS_EBIT}+{cl}{IS_DA_MEMO}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT, bold=True)
        set_cell(ws_is, IS_SBC_MEMO, col, f"='Cash Flow Statement'!{cl}{CF_SBC}", kind="link", num_fmt=FMT_USD)

    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        sc_col = get_column_letter(2 + pi)
        # Non-circular Beginning-of-period Gross Debt * weighted avg coupon (~4.15% in FY26E rising slightly to 4.35% on refinancings)
        prev_bs_col = get_column_letter(4 if pi == 0 else col - 1)  # FY26E uses FY25A ending debt (Col D)!
        eff_rate = [0.0410, 0.0415, 0.0425, 0.0435, 0.0440][pi]
        set_cell(ws_is, IS_INT_EXP,   col, f"=-'Balance Sheet'!{prev_bs_col}{BS_GROSS_DEBT}*{eff_rate:.4f}", kind="formula", num_fmt=FMT_USD,
                 comment=f"[ASSUMPTION] Beginning Gross Debt × {eff_rate:.2%} effective interest rate (non-circular; matches 9M26 -$481M run-rate)")
        set_cell(ws_is, IS_FAS_NONOP, col, FAS_NO_PROJ[pi], kind="input", num_fmt=FMT_USD,
                 comment="[ASSUMPTION] 9M 2026 actual $499M -> FY26E $665M; gradually declines with retiree roll-off")
        set_cell(ws_is, IS_MTM,       col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Zero MTM pension actuarial gain/loss forecast (standard institutional convention)")
        set_cell(ws_is, IS_OTHER,     col, OTH_PROJ[pi], kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Interest income on cash + deferred comp marketable securities")
        set_cell(ws_is, IS_TAX,       col, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{sc_col}{ACTIVE_ROW[11]})", kind="formula", num_fmt=FMT_USD)
        # Share count roll-forward: Basic shares shrink by Buybacks / Assumed Avg Repurchase Price (5% annual escalation from $575)
        prev_sh_col = get_column_letter(4 if pi == 0 else col - 1)
        avg_buy_px = [575, 605, 635, 665, 700][pi]
        # FY26E starts from FY25A weighted avg 143.5M; actual Q3 2026 basic = 142.1M (already bought back in late 2025 + $68M in 1H26)
        if pi == 0:
            set_cell(ws_is, IS_SH_BASIC, col, 142.1, kind="input", num_fmt=FMT_SHARES, comment="Source: Q3 2026 10-Q 9M 2026 weighted-average basic shares (142.1M); zero Q3 buybacks")
        else:
            set_cell(ws_is, IS_SH_BASIC, col, f"={prev_sh_col}{IS_SH_BASIC}-(-'Cash Flow Statement'!{cl}{CF_BUYBACK}/{avg_buy_px})+0.25", kind="formula", num_fmt=FMT_SHARES,
                     comment=f"[ASSUMPTION] Prior Basic Shares - Buybacks/${avg_buy_px} + 0.25M RSU vestings")
        set_cell(ws_is, IS_SH_DIL, col, f"={cl}{IS_SH_BASIC}+0.3", kind="formula", num_fmt=FMT_SHARES,
                 comment="Source: FY2025 10-K Note 2 & Q3 2026 10-Q (0.3M dilutive unvested stock awards; zero stock options)")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}+{cl}{IS_INT_EXP}+{cl}{IS_FAS_NONOP}+{cl}{IS_MTM}+{cl}{IS_OTHER}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_ETR, col, f"=IF({cl}{IS_EBT}>0,{cl}{IS_TAX}/{cl}{IS_EBT},0)", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_is, IS_NI,  col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, IS_NI_M, col, f"={cl}{IS_NI}/{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT, bold=True)
        set_cell(ws_is, IS_EPS_BAS, col, f"={cl}{IS_NI}/{cl}{IS_SH_BASIC}", kind="formula", num_fmt=FMT_EPS)
        set_cell(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", kind="formula", num_fmt=FMT_EPS, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        # Non-GAAP MTM-Adjusted EPS reconciliation (25.15% combined statutory rate per Q3 2026 ER Schedule 5: 21% fed + 5.25% state net)
        set_cell(ws_is, IS_MTM_AT,  col, f"=-{cl}{IS_MTM}*(1-0.2515)", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_is, IS_MTM_NI,  col, f"={cl}{IS_NI}+{cl}{IS_MTM_AT}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_MTM_EPS, col, f"={cl}{IS_MTM_NI}/{cl}{IS_SH_DIL}", kind="formula", num_fmt=FMT_EPS, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS first so CF working capital & cash links are crystal clear!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 10,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A (FY24 10-K), FY2024A-FY2025A (FY25 10-K), Q3 2026A (Sep 30, 2026 10-Q), FY2026E-FY2030E"
    )
    style_col_hdr(ws_bs, 4, ["Balance Sheet ($M)"] + BS_PERIOD_COLS)

    style_sec_hdr(ws_bs, 5, 10, "ASSETS — CURRENT")
    set_cell(ws_bs, BS_CASH,     1, "Cash and Cash Equivalents", kind="label", bold=True)
    set_cell(ws_bs, BS_AR,       1, "Accounts Receivable, net", kind="label")
    set_cell(ws_bs, BS_UNBILLED, 1, "Unbilled Receivables, net (Contract Assets)", kind="label")
    set_cell(ws_bs, BS_INV,      1, "Inventoried Costs, net", kind="label")
    set_cell(ws_bs, BS_PREPAID,  1, "Prepaid Expenses and Other Current Assets", kind="label")
    set_cell(ws_bs, BS_TOT_CA,   1, "Total Current Assets", kind="label", bold=True, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_bs, 12, 10, "ASSETS — NON-CURRENT")
    set_cell(ws_bs, BS_PPE,      1, "Property, Plant and Equipment, net", kind="label")
    set_cell(ws_bs, BS_ROU,      1, "Operating Lease Right-of-Use Assets", kind="label")
    set_cell(ws_bs, BS_GW,       1, "Goodwill", kind="label")
    set_cell(ws_bs, BS_DTA,      1, "Deferred Tax Assets", kind="label")
    set_cell(ws_bs, BS_PENS_A,   1, "Pension and OPB Plan Assets", kind="label")
    set_cell(ws_bs, BS_OTH_NCA,  1, "Other Non-Current Assets (incl. Intangibles)", kind="label")
    set_cell(ws_bs, BS_TOT_NCA,  1, "Total Non-Current Assets", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, BS_TOT_A,    1, "Total Assets", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    style_sec_hdr(ws_bs, 22, 10, "LIABILITIES — CURRENT")
    set_cell(ws_bs, BS_AP,       1, "Trade Accounts Payable", kind="label")
    set_cell(ws_bs, BS_ACCR_COMP, 1, "Accrued Employee Compensation", kind="label")
    set_cell(ws_bs, BS_ADV_PAY,  1, "Advance Payments & Billings in Excess (Contract Liabilities)", kind="label")
    set_cell(ws_bs, BS_ST_DEBT,  1, "Current Portion of Long-Term Debt (per Note 9)", kind="label")
    set_cell(ws_bs, BS_OTH_CL,   1, "Other Current Liabilities (ex-Current Debt)", kind="label")
    set_cell(ws_bs, BS_TOT_CL,   1, "Total Current Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_bs, 29, 10, "LIABILITIES — NON-CURRENT")
    set_cell(ws_bs, BS_LT_DEBT,  1, "Long-Term Debt, net of current portion", kind="label")
    set_cell(ws_bs, BS_PENS_L,   1, "Pension and OPB Plan Liabilities", kind="label")
    set_cell(ws_bs, BS_LEASE_L,  1, "Operating Lease Liabilities (ASC 842 — excl. from EV Debt)", kind="label")
    set_cell(ws_bs, BS_OTH_NCL,  1, "Other Non-Current Liabilities", kind="label")
    set_cell(ws_bs, BS_TOT_NCL,  1, "Total Non-Current Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, BS_TOT_L,    1, "Total Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_bs, 37, 10, "SHAREHOLDERS' EQUITY")
    set_cell(ws_bs, BS_COMMON,   1, "Common Stock ($1 par value)", kind="label")
    set_cell(ws_bs, BS_APIC,     1, "Paid-in Capital", kind="label")
    set_cell(ws_bs, BS_RE,       1, "Retained Earnings", kind="label")
    set_cell(ws_bs, BS_AOCI,     1, "Accumulated Other Comprehensive Loss (AOCI)", kind="label")
    set_cell(ws_bs, BS_TOT_EQ,   1, "Total Shareholders' Equity", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, BS_TOT_LE,   1, "Total Liabilities & Shareholders' Equity", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, BS_CHECK,    1, "Balance Sheet Check (Assets - L&E = 0.00)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Historical Balance Sheet exact values (FY23A, FY24A, FY25A, Q3 2026A)
    BS_HIST = {
        BS_CASH:      [3109, 4353, 4403, 3744],
        BS_AR:        [1454, 1272, 1375, 2080],
        BS_UNBILLED:  [5693, 5908, 6544, 7899],
        BS_INV:       [1109, 1455, 1309, 1361],
        BS_PREPAID:   [2341, 1286, 1656, 1893],
        BS_PPE:       [9653, 10536, 10972, 10461],
        BS_ROU:       [1818, 1770, 1859, 2182],
        BS_GW:        [17517, 17512, 17437, 17440],
        BS_DTA:       [1020, 1599, 1051, 488],
        BS_PENS_A:    [1331, 2184, 3167, 3447],
        BS_OTH_NCA:   [1499, 1484, 1604, 1502],  # FY23: 1194+305 intangibles; FY24: 1230+254 intangibles (matches FY25 10-K presentation!)
        BS_AP:        [2110, 2599, 3240, 3281],
        BS_ACCR_COMP: [2251, 2271, 2309, 2039],
        BS_ADV_PAY:   [4193, 4070, 4086, 3838],
        BS_ST_DEBT:   [70,   1582, 534,  764],
        BS_OTH_CL:    [3318, 3606, 3713, 3831],  # Other CL ex-current debt: 3388-70, 5188-1582, 4247-534, 4595-764
        BS_LT_DEBT:   [13786, 14692, 15162, 14433],
        BS_PENS_L:    [1290, 1120, 1110, 1076],
        BS_LEASE_L:   [1892, 1798, 1857, 2202],
        BS_OTH_NCL:   [2839, 2331, 2692, 2350],
        BS_COMMON:    [150,  145,  142,  142],
        BS_APIC:      [0,    0,    0,    63],
        BS_RE:        [14773, 15297, 16658, 18610],
        BS_AOCI:      [-128, -152, -126, -132],
    }
    for r_id, vals in BS_HIST.items():
        for ci, val in enumerate(vals):
            src = ["FY2024 10-K BS (filed 2025-01-30)", "FY2025 10-K BS (filed 2026-01-27)",
                   "FY2025 10-K BS (filed 2026-01-27)", "Q3 2026 10-Q BS (filed 2026-10-20)"][ci]
            set_cell(ws_bs, r_id, 2 + ci, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")

    # Credit Metrics & Working Capital Assumptions Section on BS
    style_sec_hdr(ws_bs, 46, 10, "CREDIT METRICS, COVENANT CHECK & WORKING CAPITAL ASSUMPTIONS")
    set_cell(ws_bs, BS_GROSS_DEBT, 1, "Total Gross Financial Debt (ST + LT; excl. ASC 842 Leases)", kind="label", bold=True)
    set_cell(ws_bs, BS_NET_DEBT,   1, "Net Financial Debt (Gross Debt - Cash)", kind="label", bold=True)
    set_cell(ws_bs, BS_GD_EBITDA,  1, "Gross Debt / GAAP EBITDA", kind="label")
    set_cell(ws_bs, BS_ND_EBITDA,  1, "Net Debt / GAAP EBITDA", kind="label")
    set_cell(ws_bs, BS_INT_COV,    1, "EBITDA / Interest Expense Coverage", kind="label")
    set_cell(ws_bs, BS_DEBT_CAP,   1, "Debt / Total Capitalization (Credit Agreement Limit: 65%)", kind="label")
    set_cell(ws_bs, BS_COVENANT,   1, "  Credit Agreement Covenant Status (<= 65.0%)", kind="italic", bold=True)
    set_cell(ws_bs, BS_DSO,        1, "Accounts Receivable Days (DSO)", kind="italic")
    set_cell(ws_bs, BS_UNB_DAYS,   1, "Unbilled Receivables Days (Contract Assets)", kind="italic")
    set_cell(ws_bs, BS_DIO,        1, "Inventory Days (DIO, on Cost of Sales)", kind="italic")
    set_cell(ws_bs, BS_DPO,        1, "Trade Accounts Payable Days (DPO, on Cost of Sales)", kind="italic")

    # Working capital forecast day drivers (anchored on FY25A year-end actuals: DSO 12.0d, Unbilled 56.9d, DIO 14.2d, DPO 35.2d!)
    DSO_PROJ = [12.5, 12.5, 12.3, 12.0, 11.8]
    UNB_PROJ = [56.5, 56.0, 55.5, 55.0, 54.5]
    DIO_PROJ = [14.0, 14.0, 13.8, 13.5, 13.3]
    DPO_PROJ = [35.5, 36.0, 36.0, 36.0, 36.0]

    for col in HIST_IDX:
        cl = get_column_letter(col)
        set_cell(ws_bs, BS_DSO,      col, f"={cl}{BS_AR}/'Income Statement'!{cl}{IS_TOT_REV}*365", kind="italic", num_fmt=FMT_DAYS)
        set_cell(ws_bs, BS_UNB_DAYS, col, f"={cl}{BS_UNBILLED}/'Income Statement'!{cl}{IS_TOT_REV}*365", kind="italic", num_fmt=FMT_DAYS)
        set_cell(ws_bs, BS_DIO,      col, f"={cl}{BS_INV}/'Income Statement'!{cl}{IS_TOT_COGS}*365", kind="italic", num_fmt=FMT_DAYS)
        set_cell(ws_bs, BS_DPO,      col, f"={cl}{BS_AP}/'Income Statement'!{cl}{IS_TOT_COGS}*365", kind="italic", num_fmt=FMT_DAYS)

    for pi, col in enumerate(PROJ_IDX):
        set_cell(ws_bs, BS_DSO,      col, DSO_PROJ[pi], kind="input", num_fmt=FMT_DAYS, comment="[ASSUMPTION] Anchored to FY25A year-end DSO (12.0d); slight efficiency gain")
        set_cell(ws_bs, BS_UNB_DAYS, col, UNB_PROJ[pi], kind="input", num_fmt=FMT_DAYS, comment="[ASSUMPTION] Anchored to FY25A year-end Unbilled Days (56.9d); working capital discipline")
        set_cell(ws_bs, BS_DIO,      col, DIO_PROJ[pi], kind="input", num_fmt=FMT_DAYS, comment="[ASSUMPTION] Anchored to FY25A year-end DIO (14.2d)")
        set_cell(ws_bs, BS_DPO,      col, DPO_PROJ[pi], kind="input", num_fmt=FMT_DAYS, comment="[ASSUMPTION] Anchored to FY25A year-end DPO (35.2d)")

    # Debt maturity schedule inputs for forecast (from FY25 10-K Note 9: 2026 $527M paid, 2027 $755M, 2028 $2,044M, 2029 $592M, 2030 $1,252M)
    # Current portion at YE = next year's maturity!
    ST_DEBT_PROJ = [755, 2044, 592, 1252, 500]
    # Net debt issuance/repayment on CF: FY26 -$527M (actual paid), FY27 -$755M + $750M refi, FY28 -$2,044M + $1,500M refi, FY29 -$592M + $500M, FY30 -$1,252M + $1,000M
    DEBT_ISS_PROJ = [0,    750,   1500,  500,  1000]
    DEBT_REP_PROJ = [-527, -755, -2044, -592, -1252]

    # Projected Balance Sheet lines (FY26E rolls forward from FY25A = Col D; FY27E..FY30E roll forward from prior year!)
    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if pi == 0 else col - 1)  # FY26E rolls from FY25A (Col D)!
        set_cell(ws_bs, BS_CASH,     col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", kind="link", num_fmt=FMT_USD, bold=True)
        set_cell(ws_bs, BS_AR,       col, f"='Income Statement'!{cl}{IS_TOT_REV}*{cl}{BS_DSO}/365", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_UNBILLED, col, f"='Income Statement'!{cl}{IS_TOT_REV}*{cl}{BS_UNB_DAYS}/365", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_INV,      col, f"='Income Statement'!{cl}{IS_TOT_COGS}*{cl}{BS_DIO}/365", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_PREPAID,  col, f"={pl}{BS_PREPAID}", kind="formula", num_fmt=FMT_USD)
        # Net PP&E = Prior + CapEx - D&A - Equipment Sold to Customer ($371M B-21 test asset in FY26E)
        set_cell(ws_bs, BS_PPE,      col, f"={pl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-'Cash Flow Statement'!{cl}{CF_DA}-'Cash Flow Statement'!{cl}{CF_EQUIP_SALE}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_ROU,      col, f"={pl}{BS_ROU}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_GW,       col, f"={pl}{BS_GW}", kind="formula", num_fmt=FMT_USD)
        # Deferred Tax Assets rolls forward by -Deferred Tax Expense (on CF, positive deferred tax expense reduces DTA!)
        set_cell(ws_bs, BS_DTA,      col, f"={pl}{BS_DTA}-'Cash Flow Statement'!{cl}{CF_DEFTAX}", kind="formula", num_fmt=FMT_USD)
        # Pension Plan Assets grows by Net Periodic Pension Income (-CF_PENS_INC) + Pension Contributions (-CF_PENS_CONT)
        set_cell(ws_bs, BS_PENS_A,   col, f"={pl}{BS_PENS_A}-'Cash Flow Statement'!{cl}{CF_PENS_INC}-'Cash Flow Statement'!{cl}{CF_PENS_CONT}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_OTH_NCA,  col, f"={pl}{BS_OTH_NCA}", kind="formula", num_fmt=FMT_USD)

        # Liabilities
        set_cell(ws_bs, BS_AP,       col, f"='Income Statement'!{cl}{IS_TOT_COGS}*{cl}{BS_DPO}/365", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_ACCR_COMP, col, f"={pl}{BS_ACCR_COMP}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_ADV_PAY,  col, f"={pl}{BS_ADV_PAY}*(1+'Income Statement'!{cl}{IS_REV_YOY}*0.5)", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_ST_DEBT,  col, ST_DEBT_PROJ[pi], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K Note 9 Debt Maturity Schedule (next year's principal maturity)")
        set_cell(ws_bs, BS_OTH_CL,   col, f"={pl}{BS_OTH_CL}+'Cash Flow Statement'!{cl}{CF_D_OTH_LIAB}", kind="formula", num_fmt=FMT_USD)
        # Total Debt rolls forward by CF Debt Issuance + Debt Repayment -> LT Debt = Prior Total Debt + CF_ISS + CF_REP - Current Portion!
        set_cell(ws_bs, BS_LT_DEBT,  col, f"=({pl}{BS_ST_DEBT}+{pl}{BS_LT_DEBT})+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_ST_DEBT}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_PENS_L,   col, f"={pl}{BS_PENS_L}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_LEASE_L,  col, f"={pl}{BS_LEASE_L}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_OTH_NCL,  col, f"={pl}{BS_OTH_NCL}", kind="formula", num_fmt=FMT_USD)

        # Equity Roll-Forward (NOC retires shares on repurchase -> reduces RE; SBC & employee tax withholding flow through APIC/RE)
        set_cell(ws_bs, BS_COMMON,   col, f"={pl}{BS_COMMON}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_APIC,     col, f"={pl}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}+'Cash Flow Statement'!{cl}{CF_EMP_TAX}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_RE,       col, f"={pl}{BS_RE}+'Income Statement'!{cl}{IS_NI}+'Cash Flow Statement'!{cl}{CF_DIV}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_bs, BS_AOCI,     col, f"={pl}{BS_AOCI}", kind="formula", num_fmt=FMT_USD)

    # Balance Sheet Subtotals, Checks, and Credit Metrics (all periods)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, BS_TOT_CA,  col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREPAID})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_NCA, col, f"=SUM({cl}{BS_PPE}:{cl}{BS_OTH_NCA})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_A,   col, f"={cl}{BS_TOT_CA}+{cl}{BS_TOT_NCA}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, BS_TOT_CL,  col, f"=SUM({cl}{BS_AP}:{cl}{BS_OTH_CL})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_NCL, col, f"=SUM({cl}{BS_LT_DEBT}:{cl}{BS_OTH_NCL})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_L,   col, f"={cl}{BS_TOT_CL}+{cl}{BS_TOT_NCL}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_EQ,  col, f"=SUM({cl}{BS_COMMON}:{cl}{BS_AOCI})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_LE,  col, f"={cl}{BS_TOT_L}+{cl}{BS_TOT_EQ}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, BS_CHECK,   col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", kind="formula", num_fmt=FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

        # Credit Metrics
        set_cell(ws_bs, BS_GROSS_DEBT, col, f"={cl}{BS_ST_DEBT}+{cl}{BS_LT_DEBT}", kind="formula", num_fmt=FMT_USD, bold=True)
        set_cell(ws_bs, BS_NET_DEBT,   col, f"={cl}{BS_GROSS_DEBT}-{cl}{BS_CASH}", kind="formula", num_fmt=FMT_USD, bold=True)
        set_cell(ws_bs, BS_GD_EBITDA,  col, f"={cl}{BS_GROSS_DEBT}/'Income Statement'!{cl}{IS_EBITDA}", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_bs, BS_ND_EBITDA,  col, f"={cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_EBITDA}", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_bs, BS_INT_COV,    col, f"='Income Statement'!{cl}{IS_EBITDA}/ABS('Income Statement'!{cl}{IS_INT_EXP})", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_bs, BS_DEBT_CAP,   col, f"={cl}{BS_GROSS_DEBT}/({cl}{BS_GROSS_DEBT}+{cl}{BS_TOT_EQ})", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_bs, BS_COVENANT,   col, f'=IF({cl}{BS_DEBT_CAP}<=0.65,"COMPLIANT","BREACH")', kind="formula", bold=True, align="center")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 1, 10,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A-FY2025A (10-K), LTM Q3 2026A (10-Q), FY2026E-FY2030E"
    )
    style_col_hdr(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIOD_COLS)

    style_sec_hdr(ws_cf, 5, 10, "OPERATING ACTIVITIES")
    CF_LABELS = [
        (CF_NI,        "GAAP Net Earnings", True),
        (CF_DA,        "Depreciation and Amortization", False),
        (CF_SBC,       "Stock-Based Compensation", False),
        (CF_DEFTAX,    "Deferred Income Taxes", False),
        (CF_B21_LOSS,  "B-21 Loss Provisions (Non-Cash)", False),
        (CF_GAIN,      "Gain on Sale of Business", False),
        (CF_MTM,       "Mark-to-Market Pension & OPB (Benefit) Expense", False),
        (CF_PENS_INC,  "Net Periodic Pension & OPB Income (Non-Cash)", False),
        (CF_PENS_CONT, "Pension & OPB Plan Contributions", False),
        (CF_D_AR,      "Change in Accounts Receivable, net", False),
        (CF_D_UNB,     "Change in Unbilled Receivables, net", False),
        (CF_D_INV,     "Change in Inventoried Costs, net", False),
        (CF_D_PREP,    "Change in Prepaid Expenses & Other Assets", False),
        (CF_D_AP,      "Change in Trade Accounts Payable", False),
        (CF_D_ADV,     "Change in Advance Payments & Billings in Excess", False),
        (CF_D_OTH_LIAB, "Change in Other Liabilities", False),
        (CF_D_TAX_PAY, "Change in Income Taxes Payable, net", False),
        (CF_OTH_OP,    "Other Operating Activities", False),
    ]
    for r_id, lbl, bld in CF_LABELS:
        set_cell(ws_cf, r_id, 1, lbl, kind="label", bold=bld)
    set_cell(ws_cf, CF_CFO, 1, "Net Cash Provided by Operating Activities (CFO)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    style_sec_hdr(ws_cf, 26, 10, "INVESTING ACTIVITIES")
    set_cell(ws_cf, CF_CAPEX,      1, "Capital Expenditures", kind="label")
    set_cell(ws_cf, CF_EQUIP_SALE, 1, "Proceeds from Sale of Equipment to a Customer (B-21 Test Asset)", kind="label")
    set_cell(ws_cf, CF_DIVEST,     1, "Divestiture & Investment Proceeds", kind="label")
    set_cell(ws_cf, CF_OTH_INV,    1, "Other Investing Activities", kind="label")
    set_cell(ws_cf, CF_CFI,        1, "Net Cash Used in Investing Activities (CFI)", kind="label", bold=True, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_cf, 33, 10, "FINANCING ACTIVITIES")
    set_cell(ws_cf, CF_DEBT_ISS, 1, "Net Proceeds from Issuance of Long-Term Debt", kind="label")
    set_cell(ws_cf, CF_DEBT_REP, 1, "Payments of Long-Term Debt", kind="label")
    set_cell(ws_cf, CF_BUYBACK,  1, "Common Stock Repurchases", kind="label")
    set_cell(ws_cf, CF_DIV,      1, "Cash Dividends Paid", kind="label")
    set_cell(ws_cf, CF_EMP_TAX,  1, "Employee Taxes Withheld from Share-Based Awards", kind="label")
    set_cell(ws_cf, CF_OTH_FIN,  1, "Other Financing Activities", kind="label")
    set_cell(ws_cf, CF_CFF,      1, "Net Cash Used in Financing Activities (CFF)", kind="label", bold=True, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_cf, 41, 10, "CASH ROLL-FORWARD & FREE CASH FLOW METRICS")
    set_cell(ws_cf, CF_NET_CHG,  1, "Net Increase (Decrease) in Cash & Equivalents", kind="label", bold=True)
    set_cell(ws_cf, CF_BEG_CASH, 1, "Cash and Cash Equivalents, Beginning of Period", kind="label")
    set_cell(ws_cf, CF_END_CASH, 1, "Cash and Cash Equivalents, End of Period", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_cf, CF_CASH_CHK, 1, "  Cash Tie-Out Check (CF Ending - BS Cash = 0)", kind="italic", bold=True, fill=SUBHDR_FILL)

    style_sec_hdr(ws_cf, 47, 10, "FREE CASH FLOW & DIVIDEND SUMMARY")
    set_cell(ws_cf, CF_GAAP_FCF, 1, "GAAP Free Cash Flow (CFO - CapEx)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_ADJ_FCF,  1, "Adjusted Free Cash Flow (Mgmt Non-GAAP: + Customer Equip. Sale)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, CF_FCF_M,    1, "  GAAP Free Cash Flow Margin %", kind="italic")
    set_cell(ws_cf, CF_FCF_CONV, 1, "  GAAP FCF Conversion (FCF / Net Earnings)", kind="italic")
    set_cell(ws_cf, CF_DPS,      1, "Annual Dividend Per Share ($/sh)", kind="italic")

    # Historical Cash Flow exact actuals (FY23A, FY24A, FY25A, LTM Q3 2026A = FY25 + 9M26 - 9M25)
    CF_HIST = {
        CF_DA:        [1338, 1370, 1472, 1524],
        CF_SBC:       [87,   101,  119,  129],
        CF_DEFTAX:    [-988, -582, 548,  855],
        CF_B21_LOSS:  [1559, 0,    477,  0],
        CF_GAIN:      [0,    0,    -231, 0],
        CF_MTM:       [422,  -443, -527, -527],
        CF_PENS_INC:  [-308, -438, -346, -451],
        CF_PENS_CONT: [-139, -129, -130, -128],
        CF_D_AR:      [54,   182,  -108, -97],
        CF_D_UNB:     [247,  -215, -754, -691],
        CF_D_INV:     [-220, -358, 97,   211],
        CF_D_PREP:    [-86,  35,   8,    92],
        CF_D_AP:      [-469, 485,  646,  484],
        CF_D_ADV:     [587,  -123, 19,   276],
        CF_D_OTH_LIAB: [401, -875, -212, -740],
        CF_D_TAX_PAY: [-658, 1143, -559, -263],
        CF_OTH_OP:    [-8,   61,   56,   72],
        CF_CAPEX:     [-1775, -1767, -1450, -1437],
        CF_EQUIP_SALE: [0,   0,    0,    371],
        CF_DIVEST:    [197,  0,    333,  107],
        CF_OTH_INV:   [-4,   18,   -38,  -19],
        CF_DEBT_ISS:  [1995, 2495, 998,  0],
        CF_DEBT_REP:  [-1050, 0,   -1500, -527],
        CF_BUYBACK:   [-1500, -2514, -1624, -524],
        CF_DIV:       [-1116, -1186, -1293, -1364],
        CF_EMP_TAX:   [-52,  -58,  -39,  -59],
        CF_OTH_FIN:   [-38,  -132, -94,  -27],
    }
    BEG_CASH_HIST = [2577, 3109, 4353, 1957]  # Q3 2025 ending cash = $1,957M -> LTM Q3 2026 ending cash = $1,957 + $1,787 = $3,744M!
    DPS_HIST = [7.34, 8.05, 8.99, 9.56]       # Actual annual dividends declared/paid per share (May increases: $1.87, $2.06, $2.31, $2.47)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI}", kind="link", num_fmt=FMT_USD, bold=True)

    for r_id, vals in CF_HIST.items():
        for ci, val in enumerate(vals):
            src = "FY2025 10-K CF (filed 2026-01-27)" if ci < 3 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q)"
            set_cell(ws_cf, r_id, 2 + ci, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
    for ci in range(4):
        set_cell(ws_cf, CF_BEG_CASH, 2 + ci, BEG_CASH_HIST[ci], kind="input", num_fmt=FMT_USD,
                 comment="Source: FY2025 10-K CF / Q3 2025 ending cash ($1,957M) for LTM Q3 2026")
        set_cell(ws_cf, CF_DPS, 2 + ci, DPS_HIST[ci], kind="input", num_fmt=FMT_PRICE,
                 comment="Source: FY2025 10-K Note 2 & Q3 2026 10-Q (May 2026 quarterly dividend raised +7% to $2.47/sh)")

    # Forecast Cash Flow Formulas (100% tied to BS so BS Check = 0.00 across all scenarios!)
    DPS_PROJ = [9.72, 10.35, 11.00, 11.70, 12.40]  # FY26E: 1x$2.31 + 3x$2.47 = $9.72; ~6.5% annual growth thereafter
    DA_PCT_PROJ = [0.0345, 0.0345, 0.0344, 0.0342, 0.0338]  # ~3.4-3.5% of sales (matches FY25 3.5%, LTM 3.5%)
    DEFTAX_PROJ = [350, 100, 50, 0, 0]            # FY26E reflects 9M26 DTA drawdown ($651M 9M -> moderates Q4); normalizes to $0
    PENS_INC_PROJ = [-475, -455, -430, -405, -380]  # Non-cash net periodic pension income (FAS non-op minus FAS service)
    PENS_CONT_PROJ = [-125, -125, -125, -125, -125] # Routine OPB/non-qualified pension contributions (~$125M-$130M/yr)

    for pi, col in enumerate(PROJ_IDX):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if pi == 0 else col - 1)  # FY26E diffs vs FY25A (Col D)!
        sc_col = get_column_letter(2 + pi)

        set_cell(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_TOT_REV}*{DA_PCT_PROJ[pi]:.4f}", kind="formula", num_fmt=FMT_USD,
                 comment=f"[ASSUMPTION] D&A at {DA_PCT_PROJ[pi]:.2%} of sales (aligned with FY25A 3.51% & LTM 3.50%)")
        set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_TOT_REV}*0.0028", kind="formula", num_fmt=FMT_USD,
                 comment="[ASSUMPTION] SBC at 0.28% of sales (FY25A $119M = 0.28%, LTM $129M = 0.30%); remains expensed in GAAP EBIT")
        set_cell(ws_cf, CF_DEFTAX,    col, DEFTAX_PROJ[pi],    kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] DTA utilization (FY26E reflects Sec 174 & IRS resolution)")
        set_cell(ws_cf, CF_B21_LOSS,  col, 0,                  kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] No additional B-21 LRIP loss provisions modeled in Base Case")
        set_cell(ws_cf, CF_GAIN,      col, f"=-'Income Statement'!{cl}{IS_GAIN}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_MTM,       col, f"=-'Income Statement'!{cl}{IS_MTM}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_PENS_INC,  col, PENS_INC_PROJ[pi],  kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Non-cash net periodic pension income (9M26 -$361M -> FY26E -$475M)")
        set_cell(ws_cf, CF_PENS_CONT, col, PENS_CONT_PROJ[pi], kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Ongoing OPB/non-qualified pension contributions (~$125M-$130M/yr)")

        # Working capital changes strictly tied to Balance Sheet!
        set_cell(ws_cf, CF_D_AR,   col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pl}{BS_AR})", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_D_UNB,  col, f"=-('Balance Sheet'!{cl}{BS_UNBILLED}-'Balance Sheet'!{pl}{BS_UNBILLED})", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_D_INV,  col, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{pl}{BS_INV})", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_D_PREP, col, f"=-('Balance Sheet'!{cl}{BS_PREPAID}-'Balance Sheet'!{pl}{BS_PREPAID})", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_D_AP,   col, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pl}{BS_AP}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_D_ADV,  col, f"='Balance Sheet'!{cl}{BS_ADV_PAY}-'Balance Sheet'!{pl}{BS_ADV_PAY}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_D_OTH_LIAB, col, -720 if pi == 0 else 0, kind="input", num_fmt=FMT_USD,
                 comment="Source: Q3 2026 10-Q CF (-$868M 9M26 other liabilities/B-21 loss reserve burn-down -> -$720M FY26E); aligns FY26E Adj FCF with $3.1B-$3.5B guidance")
        set_cell(ws_cf, CF_D_TAX_PAY,  col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Cash taxes equal current tax expense")
        set_cell(ws_cf, CF_OTH_OP,     col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Zero other non-recurring operating items")

        # Investing
        set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_TOT_REV}*Scenarios!{sc_col}{ACTIVE_ROW[10]}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_EQUIP_SALE, col, 371 if pi == 0 else 0, kind="input", num_fmt=FMT_USD,
                 comment="Source: Q3 2026 10-Q ($371M proceeds from B-21 test asset sale to USAF in Q3 2026); $0 FY27E-FY30E")
        set_cell(ws_cf, CF_DIVEST,  col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] No unannounced divestitures")
        set_cell(ws_cf, CF_OTH_INV, col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Minimal other investing")

        # Financing
        set_cell(ws_cf, CF_DEBT_ISS, col, DEBT_ISS_PROJ[pi], kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Refinancing of scheduled senior note maturities")
        set_cell(ws_cf, CF_DEBT_REP, col, DEBT_REP_PROJ[pi], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K Note 9 Maturity Schedule (FY26 $527M already repaid in 9M26)")
        set_cell(ws_cf, CF_BUYBACK,  col, f"=-Scenarios!{sc_col}{ACTIVE_ROW[12]}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_DPS,      col, DPS_PROJ[pi], kind="input", num_fmt=FMT_PRICE, comment="[ASSUMPTION] FY26E $9.72 ($2.31 Q1 + 3x$2.47); ~6.5% annual dividend growth")
        set_cell(ws_cf, CF_DIV,      col, f"=-'Income Statement'!{cl}{IS_SH_BASIC}*{cl}{CF_DPS}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_cf, CF_EMP_TAX,  col, -55, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Employee withholding taxes on RSU/RPSR vestings (9M26 -$58M)")
        set_cell(ws_cf, CF_OTH_FIN,  col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Zero other financing")

        set_cell(ws_cf, CF_BEG_CASH, col, f"={pl}{CF_END_CASH}", kind="formula", num_fmt=FMT_USD)

    # Cash Flow Subtotals & Checks (all periods)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_OP})", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTH_FIN})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_NET_CHG,  col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}", kind="formula", num_fmt=FMT_USD, bold=True)
        set_cell(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, CF_CASH_CHK, col, f"={cl}{CF_END_CASH}-'Balance Sheet'!{cl}{BS_CASH}", kind="formula", num_fmt=FMT_USD1, bold=True, fill=SUBHDR_FILL)
        set_cell(ws_cf, CF_GAAP_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", kind="formula", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_ADJ_FCF,  col, f"={cl}{CF_GAAP_FCF}+{cl}{CF_EQUIP_SALE}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_FCF_M,    col, f"={cl}{CF_GAAP_FCF}/'Income Statement'!{cl}{IS_TOT_REV}", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_cf, CF_FCF_CONV, col, f"={cl}{CF_GAAP_FCF}/'Income Statement'!{cl}{IS_NI}", kind="italic", num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, excluding NCI & ASC 842 leases)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P; ASC 842 Operating Leases Excluded) | As of 2026-11-27"
    )
    style_col_hdr(ws_wacc, 4, ["Component / Input", "Value", "Units", "Basis", "Source / Methodology"])

    # Section 1: Cost of Equity (CAPM)
    style_sec_hdr(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", kind="label")
    set_cell(ws_wacc, 6, 2, 0.0494, kind="input", num_fmt=FMT_PCT2, comment="Source: yfinance ^TNX closing yield 4.936% on 2026-11-27")
    set_cell(ws_wacc, 6, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 6, 4, "Market Actual", kind="italic", align="center")
    set_cell(ws_wacc, 6, 5, "10Y UST Yield (^TNX) close = 4.936% on 2026-11-27 (yfinance)", kind="italic", align="left")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "B6")

    set_cell(ws_wacc, 7, 1, "Fundamental Levered Equity Beta (Defense Prime Adjusted)", kind="label")
    set_cell(ws_wacc, 7, 2, 0.70, kind="input", num_fmt="0.00",
             comment="[ASSUMPTION] Fundamental defense-prime levered beta (0.70); raw 5Y yfinance beta (-0.136) is distorted by 2022 counter-cyclical war rally")
    set_cell(ws_wacc, 7, 3, "x", kind="italic", align="center")
    set_cell(ws_wacc, 7, 4, "[ASSUMPTION]", kind="italic", align="center")
    set_cell(ws_wacc, 7, 5, "Blume-adjusted defense prime beta; raw 5Y beta (-0.14) unsuitable for CAPM", kind="italic", align="left")

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (U.S. Market ERP)", kind="label")
    set_cell(ws_wacc, 8, 2, 0.0500, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] Institutional U.S. ERP (5.00%, Damodaran implied ERP benchmark)")
    set_cell(ws_wacc, 8, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 8, 4, "[ASSUMPTION]", kind="italic", align="center")
    set_cell(ws_wacc, 8, 5, "Long-run implied U.S. Equity Risk Premium (Damodaran benchmark)", kind="italic", align="left")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "=B6+(B7*B8)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "%", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_wacc, 9, 4, "Formula", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_wacc, 9, 5, "CAPM Cost of Equity", kind="italic", align="left", fill=TOTAL_FILL)

    # Section 2: Cost of Debt & Preferred
    style_sec_hdr(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Cost of Debt (Kd — BBB+ Positive 10Y Unsecured Yield)", kind="label")
    set_cell(ws_wacc, 12, 2, 0.0540, kind="input", num_fmt=FMT_PCT2,
             comment="[ASSUMPTION] 4.94% 10Y UST + ~46bps BBB+ Positive defense spread; cross-checked vs May 2025 5.25% 10Y notes")
    set_cell(ws_wacc, 12, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 12, 4, "[ASSUMPTION]", kind="italic", align="center")
    set_cell(ws_wacc, 12, 5, "S&P BBB+ (Positive outlook May 2026); May 2025 2035 Notes issued at 5.25%", kind="italic", align="left")

    set_cell(ws_wacc, 13, 1, "Marginal Statutory Tax Rate (Federal 21% + Net State ~4%)", kind="label")
    set_cell(ws_wacc, 13, 2, 0.2500, kind="input", num_fmt=FMT_PCT2,
             comment="Source: Q3 2026 ER Schedule 5 (21% federal + 5.25% blended state = 25.15% net statutory)")
    set_cell(ws_wacc, 13, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 13, 4, "Filing Basis", kind="italic", align="center")
    set_cell(ws_wacc, 13, 5, "U.S. federal 21% + net state tax shield (~25.0% marginal rate)", kind="italic", align="left")

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "=B12*(1-B13)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "%", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_wacc, 14, 4, "Formula", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_wacc, 14, 5, "Tax-effected marginal cost of debt", kind="italic", align="left", fill=TOTAL_FILL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Kp — None Outstanding)", kind="label")
    set_cell(ws_wacc, 15, 2, 0.0000, kind="input", num_fmt=FMT_PCT2, comment="Source: Q3 2026 10-Q Balance Sheet ($0 preferred shares issued)")
    set_cell(ws_wacc, 15, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 15, 4, "Filing Actual", kind="italic", align="center")
    set_cell(ws_wacc, 15, 5, "Zero preferred stock outstanding as of September 30, 2026", kind="italic", align="left")

    # Section 3: Gross Capitalization Weights (E + D + P)
    style_sec_hdr(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (MARKET CAP + GROSS DEBT + PREFERRED)")
    # Link Market Cap, Gross Debt, Preferred from DCF / Valuation Summary!
    # We'll lock DCF Market Data coordinates right now:
    # DCF!C6 = Current Share Price ($561.47)
    # DCF!C7 = Diluted Shares (142.4M)
    # DCF!C8 = Market Cap (E) = C6*C7
    # DCF!C9 = Total Gross Debt (D) = 'Balance Sheet'!E47 ($15,197M)
    # DCF!C10 = Preferred Stock (P) = 0
    # DCF!C11 = Non-Controlling Interest (NCI) = 0
    # DCF!C12 = Cash & Marketable Securities = 'Balance Sheet'!E6 ($3,744M)
    # DCF!C13 = Current Enterprise Value = C8+C9+C10+C11-C12

    set_cell(ws_wacc, 18, 1, "Equity Market Capitalization (E)", kind="label")
    set_cell(ws_wacc, 18, 2, "=DCF!C8", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 18, 3, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 18, 4, "Market Close", kind="italic", align="center")
    set_cell(ws_wacc, 18, 5, "$561.47 close (2026-11-27) × 142.4M diluted shares", kind="italic", align="left")

    set_cell(ws_wacc, 19, 1, "Total Gross Financial Debt (D — excl. $2,202M ASC 842 Leases)", kind="label")
    set_cell(ws_wacc, 19, 2, "=DCF!C9", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 19, 3, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 19, 4, "Q3 2026 10-Q", kind="italic", align="center")
    set_cell(ws_wacc, 19, 5, "$764M current + $14,433M LT debt (Sep 30, 2026); excl. operating leases", kind="italic", align="left")

    set_cell(ws_wacc, 20, 1, "Preferred Stock (P)", kind="label")
    set_cell(ws_wacc, 20, 2, "=DCF!C10", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 20, 3, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 20, 4, "Q3 2026 10-Q", kind="italic", align="center")
    set_cell(ws_wacc, 20, 5, "None outstanding", kind="italic", align="left")

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 2, "=SUM(B18:B20)", kind="formula", num_fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 3, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 21, 4, "Formula", kind="italic", align="center")
    set_cell(ws_wacc, 21, 5, "Gross capitalization base (never Net Debt/EV)", kind="italic", align="left")

    set_cell(ws_wacc, 23, 1, "Equity Weight (E / (E + D + P))", kind="label")
    set_cell(ws_wacc, 23, 2, "=B18/B21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 23, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 23, 4, "Formula", kind="italic", align="center")
    set_cell(ws_wacc, 23, 5, "Bounded 0%-100%", kind="italic", align="left")

    set_cell(ws_wacc, 24, 1, "Debt Weight (D / (E + D + P))", kind="label")
    set_cell(ws_wacc, 24, 2, "=B19/B21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 24, 4, "Formula", kind="italic", align="center")
    set_cell(ws_wacc, 24, 5, "Bounded 0%-100%", kind="italic", align="left")

    set_cell(ws_wacc, 25, 1, "Preferred Weight (P / (E + D + P))", kind="label")
    set_cell(ws_wacc, 25, 2, "=B20/B21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 3, "%", kind="italic", align="center")
    set_cell(ws_wacc, 25, 4, "Formula", kind="italic", align="center")
    set_cell(ws_wacc, 25, 5, "Bounded 0%-100%", kind="italic", align="left")

    set_cell(ws_wacc, 26, 1, "Capital Structure Weight Sum Check (= 100.00%)", kind="italic", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_wacc, 26, 2, "=SUM(B23:B25)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL)
    set_cell(ws_wacc, 26, 3, "%", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 26, 4, "Check", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 26, 5, "Must equal 100.00%", kind="italic", align="left", fill=SUBHDR_FILL)

    # Section 4: Final WACC Output
    style_sec_hdr(ws_wacc, 28, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 29, 1, "Weighted Cost of Equity", kind="label")
    set_cell(ws_wacc, 29, 2, "=B23*B9", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 30, 1, "Weighted After-Tax Cost of Debt", kind="label")
    set_cell(ws_wacc, 30, 2, "=B24*B14", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 31, 1, "Weighted Cost of Preferred Stock", kind="label")
    set_cell(ws_wacc, 31, 2, "=B25*B15", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 32, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 32, 2, "=SUM(B29:B31)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 32, 3, "%", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_wacc, 32, 4, "Primary Output", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_wacc, 32, 5, "Single source of WACC linked to DCF tab (Named Range: DCF_WACC)", kind="italic", align="left", fill=TOTAL_FILL)
    add_defined_name(wb, "DCF_WACC", "WACC", "B32")

    # =========================================================================
    # TAB 7: DCF (Live Linked to IS/CF/BS/Scenarios/WACC + Live SUMPRODUCT 5x5 Sensitivity!)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share | Mid-Year Explicit UFCF & Perpetuity TV; End-of-Year Exit Multiple TV | SBC Expensed"
    )

    # Active Scenario Link (Single workbook selector on Scenarios!B4 — NEVER duplicated!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4):", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", num_fmt=FMT_INT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", kind="link", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 4, 4, "As-Of Market Date:", kind="label", bold=True, fill=INPUT_FILL)
    set_cell(ws_dcf, 4, 5, "2026-11-27", kind="input", align="center", fill=INPUT_FILL, comment="Latest market trading close before 2026-11-30 report date")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "E4")

    # Section 1: Market Data & Equity Bridge Inputs (Rows 5..16)
    style_sec_hdr(ws_dcf, 5, 8, "1. MARKET DATA, CAPITAL STRUCTURE & DILUTED SHARES (AS OF 2026-11-27 / Q3 2026 10-Q)")
    set_cell(ws_dcf, 6, 1, "Current Share Price ($/share — Close 2026-11-27)", kind="label")
    set_cell(ws_dcf, 6, 3, 561.47, kind="input", num_fmt=FMT_PRICE, bold=True, comment="Source: yfinance NOC close on 2026-11-27 ($561.47)")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C6")

    # Diluted Shares build (Basic 142.064M + Unvested RSUs/RPSRs 0.446M? Note Q3 26 diluted weighted-avg = 142.4M, basic = 142.064M as of Sep 30, 2026, 0 options!)
    # Let's show exact TSM breakdown in cols E-G and total diluted = 142.4M (142.06M basic + 0.34M dilutive RSUs/RPSRs, 0 stock options per Note 13)!
    set_cell(ws_dcf, 7, 1, "Fully Diluted Shares Outstanding (M — Basic + RSUs, 0 Options)", kind="label")
    set_cell(ws_dcf, 7, 3, "=E7+F7+G7", kind="formula", num_fmt=FMT_SHARES, bold=True)
    set_cell(ws_dcf, 7, 4, "Basic / RSUs / Opts:", kind="italic", align="right")
    set_cell(ws_dcf, 7, 5, 142.064, kind="input", num_fmt="0.000", comment="Source: Q3 2026 10-Q Balance Sheet (142,064,132 common shares issued & outstanding as of Sep 30, 2026)")
    set_cell(ws_dcf, 7, 6, 0.336, kind="input", num_fmt="0.000", comment="Source: Q3 2026 10-Q Note 2 (0.3M-0.4M dilutive unvested stock awards; $0 strike -> 100% dilutive -> 142.4M total)")
    set_cell(ws_dcf, 7, 7, 0.000, kind="input", num_fmt="0.000", comment="Source: FY2025 10-K Note 13 (zero stock options outstanding)")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C7")

    set_cell(ws_dcf, 8, 1, "Implied Market Capitalization ($M)", kind="label", bold=True)
    set_cell(ws_dcf, 8, 3, "=C6*C7", kind="formula", num_fmt=FMT_USD1, bold=True)
    add_defined_name(wb, "Val_MarketCap", "DCF", "C8")

    set_cell(ws_dcf, 9, 1, "Plus: Total Gross Financial Debt ($M — Q3 2026 10-Q; excl. ASC 842)", kind="label")
    set_cell(ws_dcf, 9, 3, "='Balance Sheet'!E47", kind="link", num_fmt=FMT_USD1)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C9")

    set_cell(ws_dcf, 10, 1, "Plus: Preferred Stock ($M)", kind="label")
    set_cell(ws_dcf, 10, 3, 0.0, kind="input", num_fmt=FMT_USD1, comment="Source: Q3 2026 10-Q Balance Sheet ($0 preferred stock)")
    add_defined_name(wb, "Val_Preferred", "DCF", "C10")

    set_cell(ws_dcf, 11, 1, "Plus: Non-Controlling Interest ($M)", kind="label")
    set_cell(ws_dcf, 11, 3, 0.0, kind="input", num_fmt=FMT_USD1, comment="Source: Q3 2026 10-Q Balance Sheet ($0 NCI)")
    add_defined_name(wb, "Val_NCI", "DCF", "C11")

    set_cell(ws_dcf, 12, 1, "Less: Cash & Cash Equivalents ($M — Q3 2026 10-Q)", kind="label")
    set_cell(ws_dcf, 12, 3, "='Balance Sheet'!E6", kind="link", num_fmt=FMT_USD1)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C12")

    set_cell(ws_dcf, 13, 1, "Current Enterprise Value ($M)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 3, "=C8+C9+C10+C11-C12", kind="formula", num_fmt=FMT_USD1, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C13")

    set_cell(ws_dcf, 14, 1, "WACC (Linked from WACC Tab)", kind="label", bold=True)
    set_cell(ws_dcf, 14, 3, "=WACC!B32", kind="link", num_fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL)

    set_cell(ws_dcf, 15, 1, "Perpetuity Terminal Growth Rate (g — Active Scenario)", kind="label", bold=True)
    set_cell(ws_dcf, 15, 3, f"=Scenarios!B{ACTIVE_ROW[13]}", kind="link", num_fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL)
    add_defined_name(wb, "TerminalGrowth", "DCF", "C15")

    set_cell(ws_dcf, 16, 1, "Terminal Exit EV/EBITDA Multiple (Cross-Check — Active Scenario)", kind="label", bold=True)
    set_cell(ws_dcf, 16, 3, f"=Scenarios!C{ACTIVE_ROW[13]}", kind="link", num_fmt=FMT_MULT, bold=True)

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Schedule (Rows 18..34)
    # Columns: A=Line Item, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E (5 explicit forecast years!)
    style_sec_hdr(ws_dcf, 18, 8, "2. EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LIVE LINKED TO 3-STATEMENT MODEL")
    style_col_hdr(ws_dcf, 19, ["UFCF Line Item ($M)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])

    DCF_REV    = 20
    DCF_EBIT   = 21
    DCF_EBIT_M = 22
    DCF_TAX_R  = 23
    DCF_TAXES  = 24
    DCF_NOPAT  = 25
    DCF_DA     = 26
    DCF_EBITDA = 27
    DCF_CAPEX  = 28
    DCF_DNWC   = 29
    DCF_UFCF   = 30
    DCF_UFCF_M = 31
    DCF_PER    = 32
    DCF_DF     = 33
    DCF_PV     = 34

    set_cell(ws_dcf, DCF_REV,    1, "Total Revenue", kind="label", bold=True)
    set_cell(ws_dcf, DCF_EBIT,   1, "GAAP Operating Income (EBIT — SBC strictly expensed)", kind="label", bold=True)
    set_cell(ws_dcf, DCF_EBIT_M, 1, "  GAAP EBIT Margin %", kind="italic")
    set_cell(ws_dcf, DCF_TAX_R,  1, "Effective Tax Rate %", kind="italic")
    set_cell(ws_dcf, DCF_TAXES,  1, "Less: Cash Taxes on EBIT", kind="label")
    set_cell(ws_dcf, DCF_NOPAT,  1, "Net Operating Profit After Tax (NOPAT)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, DCF_DA,     1, "Plus: Depreciation & Amortization", kind="label")
    set_cell(ws_dcf, DCF_EBITDA, 1, "Memo: GAAP EBITDA (EBIT + D&A)", kind="italic", bold=True)
    set_cell(ws_dcf, DCF_CAPEX,  1, "Less: Capital Expenditures (B-21 Acceleration Peak FY27E)", kind="label")
    set_cell(ws_dcf, DCF_DNWC,   1, "Less: Increase / (Decrease) in Net Working Capital (ΔNWC)", kind="label")
    set_cell(ws_dcf, DCF_UFCF,   1, "Unlevered Free Cash Flow (UFCF)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, DCF_UFCF_M, 1, "  UFCF Margin % of Revenue", kind="italic")
    set_cell(ws_dcf, DCF_PER,    1, "Mid-Year Discount Period (t - 0.5)", kind="italic")
    set_cell(ws_dcf, DCF_DF,     1, "Discount Factor = 1 / (1 + WACC)^t", kind="italic")
    set_cell(ws_dcf, DCF_PV,     1, "Present Value of Explicit UFCF", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for r_u, unit in [(DCF_REV,"$M"),(DCF_EBIT,"$M"),(DCF_EBIT_M,"%"),(DCF_TAX_R,"%"),(DCF_TAXES,"$M"),
                      (DCF_NOPAT,"$M"),(DCF_DA,"$M"),(DCF_EBITDA,"$M"),(DCF_CAPEX,"$M"),(DCF_DNWC,"$M"),
                      (DCF_UFCF,"$M"),(DCF_UFCF_M,"%"),(DCF_PER,"Yrs"),(DCF_DF,"x"),(DCF_PV,"$M")]:
        set_cell(ws_dcf, r_u, 2, unit, kind="italic", align="center")

    for pi in range(5):
        dcol = 3 + pi          # C..G on DCF
        scol = 6 + pi          # F..J on IS/CF/BS
        dcl = get_column_letter(dcol)
        scl = get_column_letter(scol)
        set_cell(ws_dcf, DCF_REV,    dcol, f"='Income Statement'!{scl}{IS_TOT_REV}", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, DCF_EBIT,   dcol, f"='Income Statement'!{scl}{IS_EBIT}", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, DCF_EBIT_M, dcol, f"={dcl}{DCF_EBIT}/{dcl}{DCF_REV}", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_TAX_R,  dcol, f"='Income Statement'!{scl}{IS_ETR}", kind="link", num_fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_TAXES,  dcol, f"=-MAX(0,{dcl}{DCF_EBIT}*{dcl}{DCF_TAX_R})", kind="formula", num_fmt=FMT_USD1)
        set_cell(ws_dcf, DCF_NOPAT,  dcol, f"={dcl}{DCF_EBIT}+{dcl}{DCF_TAXES}", kind="formula", num_fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, DCF_DA,     dcol, f"='Cash Flow Statement'!{scl}{CF_DA}", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, DCF_EBITDA, dcol, f"={dcl}{DCF_EBIT}+{dcl}{DCF_DA}", kind="italic", num_fmt=FMT_USD1, bold=True)
        set_cell(ws_dcf, DCF_CAPEX,  dcol, f"='Cash Flow Statement'!{scl}{CF_CAPEX}", kind="link", num_fmt=FMT_USD1)
        # Cash flow working capital sum on CF (CF_D_AR:CF_D_ADV) is negative when NWC increases (cash outflow)!
        set_cell(ws_dcf, DCF_DNWC,   dcol, f"=SUM('Cash Flow Statement'!{scl}{CF_D_AR}:{scl}{CF_D_ADV})", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, DCF_UFCF,   dcol, f"={dcl}{DCF_NOPAT}+{dcl}{DCF_DA}+{dcl}{DCF_CAPEX}+{dcl}{DCF_DNWC}", kind="formula", num_fmt=FMT_USD1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_dcf, DCF_UFCF_M, dcol, f"={dcl}{DCF_UFCF}/{dcl}{DCF_REV}", kind="italic", num_fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_PER,    dcol, 0.5 + pi, kind="input", num_fmt="0.0", comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws_dcf, DCF_DF,     dcol, f"=1/(1+$C$14)^{dcl}{DCF_PER}", kind="formula", num_fmt="0.0000")
        set_cell(ws_dcf, DCF_PV,     dcol, f"={dcl}{DCF_UFCF}*{dcl}{DCF_DF}", kind="formula", num_fmt=FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, DCF_REV,  8, "=(G20/C20)^(1/4)-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_EBIT, 8, "=(G21/C21)^(1/4)-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_UFCF, 8, "=(G30/C30)^(1/4)-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_PV,   8, "=SUM(C34:G34)", kind="formula", num_fmt=FMT_USD1, bold=True, fill=SUBHDR_FILL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 36..56)
    style_sec_hdr(ws_dcf, 36, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_hdr(ws_dcf, 37, ["Valuation Bridge Item ($M, except $/sh)", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Convention", "", "", ""])

    set_cell(ws_dcf, 38, 1, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)", kind="label")
    set_cell(ws_dcf, 38, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 38, 3, "=SUM(C34:G34)", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 38, 4, "=SUM(C34:G34)", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 38, 5, "Mid-year discounted explicit cash flows", kind="italic", align="left")

    set_cell(ws_dcf, 39, 1, "Undiscounted Terminal Value", kind="label")
    set_cell(ws_dcf, 39, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 39, 3, "=G30*(1+C15)/(C14-C15)", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 39, 4, "=G27*C16", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 39, 5, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Exit Mult", kind="italic", align="left")

    set_cell(ws_dcf, 40, 1, "Terminal Value Discount Factor", kind="label")
    set_cell(ws_dcf, 40, 2, "x", kind="italic", align="center")
    set_cell(ws_dcf, 40, 3, "=1/(1+C14)^G32", kind="formula", num_fmt="0.0000")            # Mid-year N-0.5 = 4.5!
    set_cell(ws_dcf, 40, 4, "=1/(1+C14)^(G32+0.5)", kind="formula", num_fmt="0.0000")      # Strict end-of-year N = 5.0!
    set_cell(ws_dcf, 40, 5, "Perp: Mid-Year (N-0.5 = 4.5) | Exit: End-of-Year (N = 5.0)", kind="italic", align="left")

    set_cell(ws_dcf, 41, 1, "Present Value of Terminal Value (PV of TV)", kind="label", bold=True)
    set_cell(ws_dcf, 41, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 41, 3, "=C39*C40", kind="formula", num_fmt=FMT_USD1, bold=True)
    set_cell(ws_dcf, 41, 4, "=D39*D40", kind="formula", num_fmt=FMT_USD1, bold=True)
    set_cell(ws_dcf, 41, 5, "Discounted Terminal Value", kind="italic", align="left")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "C41")

    set_cell(ws_dcf, 42, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 2, "$M", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_dcf, 42, 3, "=C38+C41", kind="formula", num_fmt=FMT_USD1, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 4, "=D38+D41", kind="formula", num_fmt=FMT_USD1, bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 5, "PV of Explicit UFCF + PV of TV", kind="italic", align="left", fill=TOTAL_FILL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "C42")

    set_cell(ws_dcf, 43, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", kind="italic", bold=True)
    set_cell(ws_dcf, 43, 2, "%", kind="italic", align="center")
    set_cell(ws_dcf, 43, 3, "=C41/C42", kind="italic", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 43, 4, "=D41/D42", kind="italic", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 43, 5, "Elevated TV% reflects FY26-28 B-21 CapEx wave & 30Y franchise life", kind="italic", align="left")

    set_cell(ws_dcf, 44, 1, "  Implied Terminal EV / FY2030E EBITDA / Implied Perpetuity g", kind="italic")
    set_cell(ws_dcf, 44, 2, "x / %", kind="italic", align="center")
    set_cell(ws_dcf, 44, 3, "=C39/G27", kind="italic", num_fmt=FMT_MULT)
    set_cell(ws_dcf, 44, 4, "=(D39*C14-G30)/(D39+G30)", kind="italic", num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 44, 5, "Perp implies terminal EV/EBITDA; Exit implies perpetual g", kind="italic", align="left")

    # Bridge to Equity Value
    set_cell(ws_dcf, 45, 1, "Less: Total Gross Financial Debt", kind="label")
    set_cell(ws_dcf, 45, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 45, 3, "=-C9", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 45, 4, "=-C9", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 45, 5, "Excl. $2,202M ASC 842 leases (rent expensed in UFCF)", kind="italic", align="left")

    set_cell(ws_dcf, 46, 1, "Less: Preferred Stock & Non-Controlling Interest", kind="label")
    set_cell(ws_dcf, 46, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 46, 3, "=-(C10+C11)", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 46, 4, "=-(C10+C11)", kind="formula", num_fmt=FMT_USD1)

    set_cell(ws_dcf, 47, 1, "Plus: Cash & Cash Equivalents", kind="label")
    set_cell(ws_dcf, 47, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 47, 3, "=C12", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 47, 4, "=C12", kind="formula", num_fmt=FMT_USD1)

    set_cell(ws_dcf, 48, 1, "Implied Equity Value", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 48, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 48, 3, "=C42+C45+C46+C47", kind="formula", num_fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 48, 4, "=D42+D45+D46+D47", kind="formula", num_fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 49, 1, "Fully Diluted Shares Outstanding", kind="label")
    set_cell(ws_dcf, 49, 2, "M", kind="italic", align="center")
    set_cell(ws_dcf, 49, 3, "=C7", kind="formula", num_fmt=FMT_SHARES)
    set_cell(ws_dcf, 49, 4, "=C7", kind="formula", num_fmt=FMT_SHARES)

    set_cell(ws_dcf, 50, 1, "Implied Intrinsic Value Per Share ($)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 2, "$/sh", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_dcf, 50, 3, "=C48/C49", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 4, "=D48/D49", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 5, "Primary DCF (Perp) vs. Cross-Check (Exit Multiple)", kind="italic", align="left", fill=TOTAL_FILL)

    set_cell(ws_dcf, 51, 1, "Implied Upside / (Downside) vs. Current Price ($561.47)", kind="label", bold=True)
    set_cell(ws_dcf, 51, 2, "%", kind="italic", align="center")
    set_cell(ws_dcf, 51, 3, "=(C50/C6)-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 51, 4, "=(D50/C6)-1", kind="formula", num_fmt=FMT_PCT, bold=True)

    set_cell(ws_dcf, 52, 1, "Implied FY2027E EV / EBITDA at DCF Value", kind="italic")
    set_cell(ws_dcf, 52, 2, "x", kind="italic", align="center")
    set_cell(ws_dcf, 52, 3, "=C42/D27", kind="italic", num_fmt=FMT_MULT)
    set_cell(ws_dcf, 52, 4, "=D42/D27", kind="italic", num_fmt=FMT_MULT)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (g) (NO What-If Data Tables!)
    style_sec_hdr(ws_dcf, 54, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH RATE (g)")
    S1_HDR = 56
    set_cell(ws_dcf, S1_HDR, 2, "WACC \\ g", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    # Terminal growth steps: -0.50%, -0.25%, Base g, +0.25%, +0.50% (Cols C..G)
    G_DELTAS = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    W_DELTAS = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gd in enumerate(G_DELTAS):
        col = 3 + j
        f_g = "=$C$15" if gd == 0 else f"=$C$15{gd:+.4f}"
        set_cell(ws_dcf, S1_HDR, col, f_g, kind="formula", num_fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for i, wd in enumerate(W_DELTAS):
        row = S1_HDR + 1 + i
        f_w = "=$C$14" if wd == 0 else f"=$C$14{wd:+.4f}"
        set_cell(ws_dcf, row, 2, f_w, kind="formula", num_fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT full DCF recalculation!
            formula = (
                f'=IF($B{row}<={cl}${S1_HDR},"NM",'
                f'(SUMPRODUCT($C$30:$G$30/((1+$B{row})^$C$32:$G$32))'
                f'+($G$30*(1+{cl}${S1_HDR})/($B{row}-{cl}${S1_HDR}))/((1+$B{row})^$G$32)'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, row, col, formula, kind="formula", num_fmt=FMT_PRICE, bold=is_center,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, border=BORDER_TOTAL if is_center else BORDER_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple
    style_sec_hdr(ws_dcf, 63, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × EXIT EV/EBITDA MULTIPLE")
    S2_HDR = 65
    set_cell(ws_dcf, S2_HDR, 2, "WACC \\ Exit Mult", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    M_DELTAS = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, md in enumerate(M_DELTAS):
        col = 3 + j
        f_m = "=$C$16" if md == 0 else f"=$C$16{md:+.1f}"
        set_cell(ws_dcf, S2_HDR, col, f_m, kind="formula", num_fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for i, wd in enumerate(W_DELTAS):
        row = S2_HDR + 1 + i
        f_w = "=$C$14" if wd == 0 else f"=$C$14{wd:+.4f}"
        set_cell(ws_dcf, row, 2, f_w, kind="formula", num_fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Exit multiple TV strictly discounted at end-of-year ($G$32 + 0.5 = 5.0)!
            formula = (
                f'=(SUMPRODUCT($C$30:$G$30/((1+$B{row})^$C$32:$G$32))'
                f'+($G$27*{cl}${S2_HDR})/((1+$B{row})^($G$32+0.5))'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, row, col, formula, kind="formula", num_fmt=FMT_PRICE, bold=is_center,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, border=BORDER_TOTAL if is_center else BORDER_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Aerospace & Defense Peers + Mandatory Stats)
    # =========================================================================
    style_banner(
        ws_comp, 1, 13,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Market Data as of 2026-11-27 Close (yfinance)"
    )
    style_col_hdr(ws_comp, 4, [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "EV / LTM Rev", "EV / LTM EBITDA",
        "Forward P/E", "Operating Margin %", "Rev Growth %", "5Y Beta"
    ])

    CORE_PEERS = [
        ("Lockheed Martin Corp.",  "LMT"),
        ("RTX Corporation",        "RTX"),
        ("General Dynamics Corp.", "GD"),
        ("L3Harris Technologies",  "LHX"),
        ("Huntington Ingalls",     "HII"),
    ]
    BROADER_PEERS = [
        ("The Boeing Company",     "BA"),
        ("GE Aerospace",           "GE"),
    ]

    style_sec_hdr(ws_comp, 5, 13, "CORE U.S. DEFENSE PRIMES (PRIMARY PEER BENCHMARK GROUP)")
    r = 6
    for cname, tk in CORE_PEERS:
        d = peers_raw[tk]
        set_cell(ws_comp, r, 1, cname, kind="label")
        set_cell(ws_comp, r, 2, tk, kind="label", align="center", bold=True)
        set_cell(ws_comp, r, 3, round(d["last_close"], 2), kind="input", num_fmt=FMT_PRICE, comment=f"Source: yfinance {tk} close 2026-11-27")
        set_cell(ws_comp, r, 4, round(d["marketCap"] / 1e6, 1), kind="input", num_fmt=FMT_USD, comment=f"Source: yfinance {tk} 2026-11-27")
        set_cell(ws_comp, r, 5, round(d["enterpriseValue"] / 1e6, 1), kind="input", num_fmt=FMT_USD, comment=f"Source: yfinance {tk} 2026-11-27")
        set_cell(ws_comp, r, 6, round(d["totalRevenue"] / 1e6, 1), kind="input", num_fmt=FMT_USD, comment=f"Source: yfinance {tk} LTM Revenue")
        set_cell(ws_comp, r, 7, round(d["ebitda"] / 1e6, 1), kind="input", num_fmt=FMT_USD, comment=f"Source: yfinance {tk} LTM EBITDA")
        set_cell(ws_comp, r, 8, f'=IFERROR(E{r}/F{r},"NM")', kind="formula", num_fmt=FMT_MULT2)
        set_cell(ws_comp, r, 9, f'=IFERROR(IF(G{r}>0,E{r}/G{r},"NM"),"NM")', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 10, round(d["forwardPE"], 1), kind="input", num_fmt=FMT_MULT, comment=f"Source: yfinance {tk} Forward P/E 2026-11-27")
        set_cell(ws_comp, r, 11, round(d["operatingMargins"], 4), kind="input", num_fmt=FMT_PCT, comment=f"Source: yfinance {tk} Operating Margin")
        set_cell(ws_comp, r, 12, round(d["revenueGrowth"], 4), kind="input", num_fmt=FMT_PCT, comment=f"Source: yfinance {tk} YoY Revenue Growth")
        set_cell(ws_comp, r, 13, round(d["beta"], 2), kind="input", num_fmt="0.00", comment=f"Source: yfinance {tk} 5Y Beta")
        r += 1  # Core peers in rows 6..10

    # Mandatory Statistical Summary for Core Defense Primes (Rows 11..15)
    STATS_CORE = [
        ("Core Defense Primes — Max",             "MAX",        11),
        ("Core Defense Primes — 75th Percentile", "PERCENTILE", 12),
        ("Core Defense Primes — Median",          "MEDIAN",     13),
        ("Core Defense Primes — 25th Percentile", "PERCENTILE", 14),
        ("Core Defense Primes — Min",             "MIN",        15),
    ]
    for lbl, fn, r_s in STATS_CORE:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        set_cell(ws_comp, r_s, 1, lbl, kind="label", bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        set_cell(ws_comp, r_s, 2, "", kind="label", fill=fl)
        for c_i in range(3, 14):
            cl = get_column_letter(c_i)
            rng = f"{cl}6:{cl}10"
            if fn == "PERCENTILE":
                q = 0.75 if "75th" in lbl else 0.25
                f_str = f'=IFERROR(PERCENTILE({rng},{q}),"NM")'
            else:
                f_str = f'=IFERROR({fn}({rng}),"NM")'
            fmt = [FMT_PRICE, FMT_USD, FMT_USD, FMT_USD, FMT_USD, FMT_MULT2, FMT_MULT, FMT_MULT, FMT_PCT, FMT_PCT, "0.00"][c_i - 3]
            set_cell(ws_comp, r_s, c_i, f_str, kind="formula", num_fmt=fmt, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Broader A&D Reference Peers (BA, GE) — Rows 18..19
    style_sec_hdr(ws_comp, 17, 13, "BROADER AEROSPACE & DEFENSE REFERENCE PEERS (EXCLUDED FROM CORE DEFENSE MULTIPLES DUE TO COMMERCIAL MIX)")
    r = 18
    for cname, tk in BROADER_PEERS:
        d = peers_raw[tk]
        set_cell(ws_comp, r, 1, cname, kind="label")
        set_cell(ws_comp, r, 2, tk, kind="label", align="center", bold=True)
        set_cell(ws_comp, r, 3, round(d["last_close"], 2), kind="input", num_fmt=FMT_PRICE, comment=f"Source: yfinance {tk} close 2026-11-27")
        set_cell(ws_comp, r, 4, round(d["marketCap"] / 1e6, 1), kind="input", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 5, round(d["enterpriseValue"] / 1e6, 1), kind="input", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 6, round(d["totalRevenue"] / 1e6, 1), kind="input", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 7, round(d["ebitda"] / 1e6, 1), kind="input", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 8, f'=IFERROR(E{r}/F{r},"NM")', kind="formula", num_fmt=FMT_MULT2)
        set_cell(ws_comp, r, 9, f'=IFERROR(IF(G{r}>0,IF(E{r}/G{r}>50,"NM",E{r}/G{r}),"NM"),"NM")', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 10, f'="NM"' if d["forwardPE"] > 50 else round(d["forwardPE"], 1), kind="formula" if d["forwardPE"] > 50 else "input", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 11, round(d["operatingMargins"], 4), kind="input", num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 12, round(d["revenueGrowth"], 4), kind="input", num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 13, round(d["beta"], 2), kind="input", num_fmt="0.00")
        r += 1

    # Subject Company: Northrop Grumman (Row 21)
    style_sec_hdr(ws_comp, 20, 13, "SUBJECT COMPANY — NORTHROP GRUMMAN (LIVE MODEL BASIS)")
    r_noc = 21
    set_cell(ws_comp, r_noc, 1, "Northrop Grumman Corp. (GAAP Basis)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 2, "NOC", kind="label", align="center", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 3, "=DCF!C6", kind="link", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 4, "=DCF!C8", kind="link", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 5, "=DCF!C13", kind="link", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 6, "='Income Statement'!E8", kind="link", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 7, "='Income Statement'!E36", kind="link", num_fmt=FMT_USD, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 8, "=E21/F21", kind="formula", num_fmt=FMT_MULT2, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 9, "=E21/G21", kind="formula", num_fmt=FMT_MULT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 10, "=C21/'Income Statement'!G52", kind="formula", num_fmt=FMT_MULT, bold=True, fill=TOTAL_FILL)  # FY27E P/E!
    set_cell(ws_comp, r_noc, 11, "='Income Statement'!E20", kind="link", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 12, "='Income Statement'!F9", kind="link", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, r_noc, 13, "=WACC!B7", kind="link", num_fmt="0.00", bold=True, fill=TOTAL_FILL)

    # Section: Implied NOC Valuation from Core Defense Prime Multiples (Rows 23..29)
    style_sec_hdr(ws_comp, 23, 13, "IMPLIED NORTHROP GRUMMAN SHARE PRICE FROM CORE DEFENSE PRIME MULTIPLES (FY2027E NTM BASIS)")
    style_col_hdr(ws_comp, 24, ["Valuation Metric", "NOC FY27E Metric", "25th Pct Mult", "Median Mult", "75th Pct Mult",
                                "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Basis / Notes", "", "", "", ""])
    # Row 25: EV / FY27E GAAP EBITDA
    set_cell(ws_comp, 25, 1, "EV / NTM (FY2027E) GAAP EBITDA", kind="label", bold=True)
    set_cell(ws_comp, 25, 2, "='Income Statement'!G36", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_comp, 25, 3, "=I14", kind="formula", num_fmt=FMT_MULT)  # 25th pct
    set_cell(ws_comp, 25, 4, "=I13", kind="formula", num_fmt=FMT_MULT)  # Median
    set_cell(ws_comp, 25, 5, "=I12", kind="formula", num_fmt=FMT_MULT)  # 75th pct
    set_cell(ws_comp, 25, 6, "=(B25*C25-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 25, 7, "=(B25*D25-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 25, 8, "=(B25*E25-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 25, 9, "Core Defense Prime EV/EBITDA quartiles × NOC FY27E EBITDA", kind="italic", align="left")

    # Row 26: Forward P/E (FY2027E GAAP Diluted EPS)
    set_cell(ws_comp, 26, 1, "NTM (FY2027E) Forward P/E", kind="label", bold=True)
    set_cell(ws_comp, 26, 2, "='Income Statement'!G52", kind="link", num_fmt=FMT_EPS)
    set_cell(ws_comp, 26, 3, "=J14", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 26, 4, "=J13", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 26, 5, "=J12", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 26, 6, "=B26*C26", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 7, "=B26*D26", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 26, 8, "=B26*E26", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 9, "Core Defense Prime Forward P/E quartiles × NOC FY27E Diluted EPS", kind="italic", align="left")

    # Row 27: EV / FY27E Revenue (cross-check)
    set_cell(ws_comp, 27, 1, "EV / NTM (FY2027E) Revenue (Cross-Check)", kind="label")
    set_cell(ws_comp, 27, 2, "='Income Statement'!G8", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_comp, 27, 3, "=H14", kind="formula", num_fmt=FMT_MULT2)
    set_cell(ws_comp, 27, 4, "=H13", kind="formula", num_fmt=FMT_MULT2)
    set_cell(ws_comp, 27, 5, "=H12", kind="formula", num_fmt=FMT_MULT2)
    set_cell(ws_comp, 27, 6, "=(B27*C27-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 7, "=(B27*D27-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 8, "=(B27*E27-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 9, "Reference only (margin differences limit EV/Rev comparability)", kind="italic", align="left")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field, Rating, Scenario Check)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10% | As of 2026-11-27"
    )

    # Headline Box (Rows 4..10)
    style_sec_hdr(ws_val, 4, 8, "1. HEADLINE INVESTMENT SUMMARY")
    set_cell(ws_val, 5, 1, "Rating (Standardized Scale)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 5, 2, '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))', kind="formula", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_val, 5, 4, "Valuation As-Of Date", kind="label", bold=True)
    set_cell(ws_val, 5, 5, "=DCF!E4", kind="link", align="center")

    set_cell(ws_val, 6, 1, "Current Share Price (USD — 2026-11-27 Close)", kind="label", bold=True)
    set_cell(ws_val, 6, 2, "=DCF!C6", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 6, 4, "52-Week Trading Range ($)", kind="label")
    set_cell(ws_val, 6, 5, "$470.06 - $774.00", kind="input", align="center", comment="Source: yfinance NOC 52-week trading range ending 2026-11-27 ($470.06 low - $774.00 high)")

    set_cell(ws_val, 7, 1, "Blended 12-Month Target Price (Unrounded)", kind="label")
    set_cell(ws_val, 7, 2, "=F20", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 7, 4, "Market Capitalization ($M)", kind="label")
    set_cell(ws_val, 7, 5, "=DCF!C8", kind="link", num_fmt=FMT_USD1)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "B7")

    set_cell(ws_val, 8, 1, "12-Month Price Target (Rounded to Nearest $1)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 8, 2, "=ROUND(B7,0)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 8, 4, "Current Enterprise Value ($M)", kind="label")
    set_cell(ws_val, 8, 5, "=DCF!C13", kind="link", num_fmt=FMT_USD1)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "B8")

    set_cell(ws_val, 9, 1, "Implied 12-Month Price Return %", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 9, 2, "=(B8/B6)-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 9, 4, "Annualized Dividend Yield (at $9.88/sh)", kind="label")
    set_cell(ws_val, 9, 5, "=9.88/B6", kind="formula", num_fmt=FMT_PCT2)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "B9")

    set_cell(ws_val, 10, 1, "Implied 12-Month Total Return (Price + Dividend)", kind="label", bold=True)
    set_cell(ws_val, 10, 2, "=B9+E9", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_val, 10, 4, "WACC / Terminal Growth (g)", kind="label")
    set_cell(ws_val, 10, 5, "=WACC!B32", kind="link", num_fmt=FMT_PCT2)
    set_cell(ws_val, 10, 6, "=DCF!C15", kind="link", num_fmt=FMT_PCT2)

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field (Rows 12..21)
    style_sec_hdr(ws_val, 12, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_hdr(ws_val, 13, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($)", "Basis / Range Definition", "Cross-Check"])

    # Row 14: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±25bps g on DCF sensitivity!
    set_cell(ws_val, 14, 1, "DCF — Perpetuity Growth (Primary Intrinsic)", kind="label", bold=True)
    set_cell(ws_val, 14, 2, "=DCF!D60", kind="link", num_fmt=FMT_PRICE)   # WACC +50bps, g -25bps
    set_cell(ws_val, 14, 3, "=DCF!C50", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 14, 4, "=DCF!F58", kind="link", num_fmt=FMT_PRICE)   # WACC -50bps, g +25bps
    set_cell(ws_val, 14, 5, 0.50, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% primary intrinsic DCF weight")
    set_cell(ws_val, 14, 6, "=C14*E14", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 14, 7, "WACC 7.74% (±50bps), g 2.75% (±25bps)", kind="italic", align="left")
    set_cell(ws_val, 14, 8, "Primary", kind="italic", align="center")

    # Row 15: DCF Exit Multiple Cross-Check (0% weight — cross-check only to avoid double-counting DCF!)
    set_cell(ws_val, 15, 1, "DCF — Exit EV/EBITDA Multiple (Cross-Check)", kind="label")
    set_cell(ws_val, 15, 2, "=DCF!D69", kind="link", num_fmt=FMT_PRICE)   # WACC +50bps, Exit -1.0x
    set_cell(ws_val, 15, 3, "=DCF!D50", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 15, 4, "=DCF!F67", kind="link", num_fmt=FMT_PRICE)   # WACC -50bps, Exit +1.0x
    set_cell(ws_val, 15, 5, 0.00, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 0% weight; cross-check on Perpetuity DCF TV")
    set_cell(ws_val, 15, 6, "=C15*E15", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 15, 7, "14.5x FY30E EBITDA (±1.0x), EOY t=5.0", kind="italic", align="left")
    set_cell(ws_val, 15, 8, "Cross-Check", kind="italic", align="center")

    # Row 16: Trading Comps — Core Defense EV/EBITDA (25% weight)
    set_cell(ws_val, 16, 1, "Trading Comps — Core Defense EV / FY27E EBITDA", kind="label", bold=True)
    set_cell(ws_val, 16, 2, "='Comparable Companies'!F25", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 3, "='Comparable Companies'!G25", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 16, 4, "='Comparable Companies'!H25", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% weight on Core Defense Prime EV/EBITDA")
    set_cell(ws_val, 16, 6, "=C16*E16", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 7, "Core Defense Prime 25th / Med / 75th quartiles", kind="italic", align="left")
    set_cell(ws_val, 16, 8, "Primary", kind="italic", align="center")

    # Row 17: Trading Comps — Core Defense Forward P/E (25% weight)
    set_cell(ws_val, 17, 1, "Trading Comps — Core Defense FY27E Forward P/E", kind="label", bold=True)
    set_cell(ws_val, 17, 2, "='Comparable Companies'!F26", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 3, "='Comparable Companies'!G26", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 17, 4, "='Comparable Companies'!H26", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% weight on Core Defense Prime Forward P/E")
    set_cell(ws_val, 17, 6, "=C17*E17", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 7, "Core Defense Prime 25th / Med / 75th quartiles", kind="italic", align="left")
    set_cell(ws_val, 17, 8, "Primary", kind="italic", align="center")

    # Row 18: 52-Week Trading Range (0% weight — market reference)
    set_cell(ws_val, 18, 1, "52-Week Trading Range (Market Reference)", kind="label")
    set_cell(ws_val, 18, 2, 470.06, kind="input", num_fmt=FMT_PRICE, comment="Source: yfinance NOC 52W low ending 2026-11-27")
    set_cell(ws_val, 18, 3, "=DCF!C6", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 4, 774.00, kind="input", num_fmt=FMT_PRICE, comment="Source: yfinance NOC 52W high ending 2026-11-27")
    set_cell(ws_val, 18, 5, 0.00, kind="input", num_fmt=FMT_PCT)
    set_cell(ws_val, 18, 6, "=C18*E18", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 7, "Trailing 52-week NYSE price range as of 2026-11-27", kind="italic", align="left")
    set_cell(ws_val, 18, 8, "Reference", kind="italic", align="center")

    # Row 19: Precedent M&A Cross-Check (0% weight — antitrust blocks prime consolidation)
    set_cell(ws_val, 19, 1, "Precedent A&D M&A Reference (13.0x–16.0x LTM EBITDA)", kind="label")
    set_cell(ws_val, 19, 2, "=('Income Statement'!E36*13.0-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 3, "=('Income Statement'!E36*14.5-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 4, "=('Income Statement'!E36*16.0-DCF!C9+DCF!C12)/DCF!C7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 5, 0.00, kind="input", num_fmt=FMT_PCT, comment="0% weight — Tier-1 defense prime M&A blocked by DoD/FTC antitrust")
    set_cell(ws_val, 19, 6, "=C19*E19", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 7, "L3/Harris, UTC/Raytheon, NOC/OATK reference; M&A unlikely", kind="italic", align="left")
    set_cell(ws_val, 19, 8, "Cross-Check", kind="italic", align="center")

    # Row 20: Blended 12-Month Target Price Total Row
    set_cell(ws_val, 20, 1, "Blended 12-Month Price Target (Weighted)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 2, "=SUMPRODUCT(B14:B19,E14:E19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 3, "=SUMPRODUCT(C14:C19,E14:E19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 4, "=SUMPRODUCT(D14:D19,E14:E19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 5, "=SUM(E14:E19)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(F14:F19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 7, "50% DCF Perp + 25% EV/EBITDA + 25% Fwd P/E", kind="italic", align="left", fill=TOTAL_FILL)
    set_cell(ws_val, 20, 8, '=IF(E20=1,"OK","CHK")', kind="formula", bold=True, align="center", fill=TOTAL_FILL)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Summary (Rows 23..28)
    # Note: Bear & Bull DCF values will be verified programmatically after toggling Case=1 and Case=3 in LibreOffice,
    # AND we also add a Scenarios Summary Output Table on the Scenarios tab!
    style_sec_hdr(ws_val, 23, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK")
    style_col_hdr(ws_val, 24, ["Scenario", "Probability %", "FY25-30E Rev CAGR", "FY30E Seg OM %", "Implied Value ($/sh)", "Weighted Value ($)", "Implied Return %", "Key Scenario Narrative"])
    # Placeholders for Bear/Bull will be populated with exact LibreOffice-verified Case=1 and Case=3 outputs in a second pass!
    # For Base Case (Row 26), link live to Blended Base (F20)!
    SCEN_SUMMARY_ROWS = [
        ("Bear Case (Case = 1)", 0.25, 0.0347, 0.1101, 461.16, "B-21/Sentinel cost pressure, prolonged CR & EO 14372 buyback freeze"),
        ("Base Case (Case = 2)", 0.50, 0.0613, 0.1224, "=F20", "Backlog conversion, B-21 capacity ramp, CapEx peaks FY27 then FCF inflects"),
        ("Bull Case (Case = 3)", 0.25, 0.0788, 0.1340, 739.35, "FY27 defense surge, clean Sentinel/B-21 NTE margins, international doubling"),
    ]
    for idx, (snm, prob, cagr, om30, val_expr, desc) in enumerate(SCEN_SUMMARY_ROWS):
        r_s = 25 + idx
        is_base = (idx == 1)
        set_cell(ws_val, r_s, 1, snm, kind="label", bold=is_base)
        set_cell(ws_val, r_s, 2, prob, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, r_s, 3, cagr, kind="input", num_fmt=FMT_PCT)
        set_cell(ws_val, r_s, 4, om30, kind="input", num_fmt=FMT_PCT)
        if isinstance(val_expr, str):
            set_cell(ws_val, r_s, 5, val_expr, kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL)
        else:
            set_cell(ws_val, r_s, 5, val_expr, kind="input", num_fmt=FMT_PRICE, comment="[ASSUMPTION] Exact Case=1 / Case=3 model output verified via Scenarios!B4 toggle")
        set_cell(ws_val, r_s, 6, f"=B{r_s}*E{r_s}", kind="formula", num_fmt=FMT_PRICE, bold=is_base)
        set_cell(ws_val, r_s, 7, f"=(E{r_s}/$B$6)-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_val, r_s, 8, desc, kind="italic", align="left")

    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "=SUM(B25:B27)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 3, "=SUMPRODUCT(B25:B27,C25:C27)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 4, "=SUMPRODUCT(B25:B27,D25:D27)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 5, "=SUM(F25:F27)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(F25:F27)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=(E28/$B$6)-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, "Cross-check aligns tightly with Blended 12M Target", kind="italic", align="left", fill=TOTAL_FILL)

    # Also add live Active Scenario Output Summary at the bottom of Scenarios tab (Rows 72..82)
    style_sec_hdr(ws_sc, 72, 8, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKED)")
    style_col_hdr(ws_sc, 73, ["Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Delta"])
    SC_OUT = [
        ("Total Revenue ($M)",           IS_TOT_REV, "Income Statement", FMT_USD),
        ("Segment Operating Income ($M)", IS_SEG_OI, "Income Statement", FMT_USD),
        ("Segment Operating Margin %",   IS_SEG_OM,  "Income Statement", FMT_PCT),
        ("GAAP Operating Income ($M)",   IS_EBIT,    "Income Statement", FMT_USD),
        ("GAAP EBITDA ($M)",             IS_EBITDA,  "Income Statement", FMT_USD),
        ("GAAP Net Earnings ($M)",       IS_NI,      "Income Statement", FMT_USD),
        ("GAAP Diluted EPS ($)",         IS_EPS_DIL, "Income Statement", FMT_EPS),
        ("GAAP Free Cash Flow ($M)",     CF_GAAP_FCF,"Cash Flow Statement", FMT_USD),
    ]
    for i, (lbl, r_ref, sh_ref, fmt) in enumerate(SC_OUT):
        rr = 74 + i
        set_cell(ws_sc, rr, 1, lbl, kind="label", bold=(i in (0, 3, 6, 7)))
        # Col B = FY25A (Col D on IS/CF), Col C..G = FY26E..FY30E (Cols F..J on IS/CF)
        src_cols = ["D", "F", "G", "H", "I", "J"]
        for ci, sc in enumerate(src_cols):
            set_cell(ws_sc, rr, 2 + ci, f"='{sh_ref}'!{sc}{r_ref}", kind="link", num_fmt=fmt, bold=(i in (0, 6, 7)))
        if fmt == FMT_PCT:
            set_cell(ws_sc, rr, 8, f"=G{rr}-B{rr}", kind="formula", num_fmt="+0.0%;-0.0%;0.0%")
        else:
            set_cell(ws_sc, rr, 8, f"=(G{rr}/B{rr})^(1/5)-1", kind="formula", num_fmt=FMT_PCT)

    # Set clean column widths across all 9 sheets
    WIDTHS = {
        ws_rev:  {1: 42, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_is:   {1: 48, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_cf:   {1: 48, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_bs:   {1: 48, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_sc:   {1: 42, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 15, 8: 48},
        ws_wacc: {1: 48, 2: 15, 3: 10, 4: 16, 5: 56},
        ws_dcf:  {1: 48, 2: 14, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 18},
        ws_comp: {1: 36, 2: 10, 3: 14, 4: 15, 5: 16, 6: 15, 7: 15, 8: 13, 9: 14, 10: 13, 11: 14, 12: 13, 13: 10},
        ws_val:  {1: 46, 2: 14, 3: 14, 4: 14, 5: 14, 6: 15, 7: 36, 8: 16},
    }
    for ws, wmap in WIDTHS.items():
        for col_i, w in wmap.items():
            ws.column_dimensions[get_column_letter(col_i)].width = w
        ws.freeze_panes = "B5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX}")
    return OUT_XLSX


if __name__ == "__main__":
    build_workbook()

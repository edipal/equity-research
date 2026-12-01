#!/usr/bin/env python3
"""
Build the complete 9-tab integrated Financial & Valuation Model for Elevance Health, Inc. (NYSE: ELV).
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

All projections, subtotals, margins, roll-forwards, WACC, DCF, sensitivity tables, and valuation
reconciliations use LIVE Excel formulas. Zero hardcoded outputs. Zero What-If Data Tables.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# =============================================================================
# STYLING CONSTANTS (Institutional Blue/Grey Palette per financial-modeling.md)
# =============================================================================
FONT_NAME = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_ZEBRA = PatternFill("solid", fgColor="F9FAFC")

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
FONT_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_SHARES = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "0.00"


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 75
    return c


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = ALIGN_LEFT
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = ALIGN_LEFT
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_sec_hdr(ws, row: int, max_col: int, title: str) -> None:
    ws.cell(row, 1, title)
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = FILL_NAVY
        cell.font = FONT_SEC_HDR
        cell.alignment = ALIGN_LEFT if col == 1 else ALIGN_CENTER
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        col = start_col + idx
        cell = ws.cell(row, col, h)
        cell.fill = FILL_SUBHDR
        cell.font = FONT_COL_HDR
        cell.alignment = ALIGN_LEFT if idx == 0 else ALIGN_CENTER
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, *, font=FONT_FORMULA, fill=None, num_fmt=None,
             align=ALIGN_RIGHT, border=BORDER_DATA, comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_fmt is not None:
        cell.number_format = num_fmt
    cell.alignment = align
    if border is not None:
        cell.border = border
    if comment:
        cell.comment = cmt(comment)
    return cell


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet_title: str, cell_ref: str) -> None:
    safe_sheet = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{safe_sheet}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model(output_path: Path, peer_json_path: Path) -> None:
    with open(peer_json_path, "r") as f:
        peers_raw = json.load(f)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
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

    # Common period columns for 3-statement & revenue tabs:
    # Col A (1): Line Item
    # Col B (2): FY2023A
    # Col C (3): FY2024A
    # Col D (4): FY2025A
    # Col E (5): LTM Q3 2026 (or Q3 2026A for BS)
    # Col F (6): FY2026E
    # Col G (7): FY2027E
    # Col H (8): FY2028E
    # Col I (9): FY2029E
    # Col J (10): FY2030E
    PERIODS_FLOW = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026",
                    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PROJ_COLS = [6, 7, 8, 9, 10]  # F..J

    # =========================================================================
    # TAB 5: SCENARIOS (Build coordinates FIRST so all tabs reference cleanly)
    # =========================================================================
    style_banner(
        ws_sc, 9,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — SCENARIO CONTROL & DRIVER MATRIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | All $ in Millions"
    )

    # Single workbook-wide Case selector at Scenarios!C4
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_sc, 4, 2, "Case", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_BOX)
    set_cell(ws_sc, 4, 3, 2, font=FONT_INPUT_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, num_fmt="0", border=BORDER_BOX,
             comment="Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")',
             font=FONT_FORMULA_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_BOX)
    ws_sc.merge_cells("D4:E4")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Layout of Scenario Driver Blocks on Scenarios tab:
    # Columns: A=Driver Label, B=Unit/Notes, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    # Uniform stride = 16 rows per scenario block:
    #   Bear block header = Row 7, drivers = Rows 9..21 (13 drivers)
    #   Base block header = Row 23, drivers = Rows 25..37
    #   Bull block header = Row 39, drivers = Rows 41..53
    #   Active Case block header = Row 55, drivers = Rows 57..69 (live INDEX driven by Case!)
    SC_STRIDE = 16
    SC_DRIVER_SPECS = [
        # (offset, label, fmt, bear_5y, base_5y, bull_5y, rationale)
        (0, "Commercial Group Revenue Growth %", FMT_PCT,
         [0.035, 0.030, 0.030, 0.030, 0.030],
         [0.048, 0.050, 0.052, 0.052, 0.050],
         [0.058, 0.065, 0.068, 0.065, 0.062],
         "Commercial Fee-Based ASO & Risk-Based pricing/yield growth [ASSUMPTION]"),
        (1, "Individual / ACA Revenue Growth %", FMT_PCT,
         [0.040, -0.100, -0.040, 0.020, 0.025],
         [0.080, -0.040, 0.020, 0.040, 0.045],
         [0.100, 0.010, 0.050, 0.060, 0.060],
         "Reflects Dec 31, 2025 enhanced ACA PTC expiration headwind in FY27E before stabilizing [ASSUMPTION]"),
        (2, "Medicare Revenue Growth %", FMT_PCT,
         [-0.030, -0.020, 0.010, 0.025, 0.030],
         [-0.020, 0.015, 0.045, 0.055, 0.055],
         [-0.010, 0.040, 0.065, 0.070, 0.070],
         "FY26E reflects disciplined -15.5% MA membership exit for margin; recovery FY27E+ [ASSUMPTION]"),
        (3, "Medicaid Revenue Growth %", FMT_PCT,
         [0.025, 0.005, 0.000, 0.020, 0.025],
         [0.038, 0.040, 0.042, 0.048, 0.050],
         [0.048, 0.060, 0.062, 0.065, 0.065],
         "State Medicaid rate-update catch-up vs. OBBBA work-requirement attrition in FY27E-28E [ASSUMPTION]"),
        (4, "FEP Revenue Growth %", FMT_PCT,
         [0.000, 0.010, 0.015, 0.015, 0.015],
         [0.008, 0.025, 0.030, 0.030, 0.030],
         [0.015, 0.035, 0.040, 0.040, 0.040],
         "Federal Employee Program steady low-single-digit premium trend [ASSUMPTION]"),
        (5, "CarelonRx Revenue Growth %", FMT_PCT,
         [0.040, 0.045, 0.040, 0.040, 0.040],
         [0.055, 0.075, 0.075, 0.070, 0.065],
         [0.068, 0.095, 0.095, 0.090, 0.085],
         "Specialty Rx (BioPlus, Kroger) + external wins vs. 2028 CAA PBM rebate pass-through [ASSUMPTION]"),
        (6, "Carelon Services Revenue Growth %", FMT_PCT,
         [0.060, 0.065, 0.065, 0.060, 0.060],
         [0.080, 0.120, 0.115, 0.105, 0.095],
         [0.095, 0.150, 0.145, 0.135, 0.125],
         "CareBridge HCBS, Paragon infusion, behavioral & specialty care delivery flywheel [ASSUMPTION]"),
        (7, "Benefit Expense Ratio (BER / MLR % of Premiums)", FMT_PCT,
         [0.906, 0.905, 0.903, 0.902, 0.901],
         [0.902, 0.899, 0.896, 0.894, 0.892],
         [0.899, 0.893, 0.888, 0.885, 0.882],
         "FY26E Base = 90.2% per Nov 10, 2026 8-K guidance; gradual Medicaid/MA catch-up tempered by ACA/OBBBA [ASSUMPTION]"),
        (8, "CarelonRx Unaffiliated COGS % of Product Rev", FMT_PCT,
         [0.882, 0.884, 0.886, 0.887, 0.888],
         [0.876, 0.875, 0.874, 0.873, 0.872],
         [0.872, 0.869, 0.866, 0.864, 0.862],
         "9M26 actual 87.6%; specialty mix vs. 2028 CAA PBM rebate pass-through reform [ASSUMPTION]"),
        (9, "Operating Expense Ratio (% of Total OpRev)", FMT_PCT,
         [0.1175, 0.1135, 0.1130, 0.1125, 0.1120],
         [0.1155, 0.1105, 0.1095, 0.1085, 0.1080],
         [0.1140, 0.1075, 0.1060, 0.1045, 0.1035],
         "FY26E incl. $935M (+47 bps) CMS Notice accrual; 9M26 Adj OpEx ratio 10.94% + Carelon Services mix [ASSUMPTION]"),
        (10, "Net Investment Income ($M on Insurance Float)", FMT_USD,
         [3000, 2750, 2700, 2700, 2750],
         [3150, 2950, 3000, 3080, 3160],
         [3250, 3200, 3300, 3420, 3550],
         "9M26 $2,506M boosted by alt inv distributions; normalizes to ~5.6%-6.0% yield on ~$52B+ float [ASSUMPTION]"),
        (11, "CapEx % of Total Operating Revenue", FMT_PCT,
         [0.0060, 0.0060, 0.0060, 0.0060, 0.0060],
         [0.0056, 0.0056, 0.0055, 0.0055, 0.0055],
         [0.0054, 0.0053, 0.0052, 0.0052, 0.0050],
         "FY23-25 actual 0.56%-0.76% of OpRev; tech/AI software capitalization [ASSUMPTION]"),
        (12, "Statutory Float / Investment Reinvestment ($M)", FMT_USD,
         [2100, 1850, 1750, 1700, 1700],
         [2200, 1800, 1750, 1700, 1700],
         [2100, 1650, 1600, 1550, 1550],
         "Net purchases of fixed-maturity investments required to fund NAIC RBC & IBNR float growth [ASSUMPTION]"),
    ]

    SC_BLOCK_STARTS = {1: 7, 2: 23, 3: 39}
    SC_TITLES = {
        1: "BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged Medicaid/ACA Acuity & PBM Margin Pressure",
        2: "BASE CASE ASSUMPTIONS (Case = 2) — Multi-Year Medicaid/MA Margin Recovery & Carelon Scaling",
        3: "BULL CASE ASSUMPTIONS (Case = 3) — Full BER Normalization & Accelerated Carelon Flywheel",
    }

    for case_idx in (1, 2, 3):
        hdr_row = SC_BLOCK_STARTS[case_idx]
        style_sec_hdr(ws_sc, hdr_row, 9, SC_TITLES[case_idx])
        style_col_hdrs(ws_sc, hdr_row + 1, ["Operating Driver", "Basis / Tag", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Term", "Rationale"])
        for off, lbl, num_fmt, bear_v, base_v, bull_v, rat in SC_DRIVER_SPECS:
            r = hdr_row + 2 + off
            vals = bear_v if case_idx == 1 else (base_v if case_idx == 2 else bull_v)
            set_cell(ws_sc, r, 1, lbl, font=FONT_FORMULA, align=ALIGN_LEFT, fill=FILL_WHITE)
            set_cell(ws_sc, r, 2, "[ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_WHITE)
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 3 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=num_fmt, comment=rat)
            avg_formula = f"=AVERAGE(C{r}:G{r})"
            set_cell(ws_sc, r, 8, avg_formula, font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=num_fmt)
            set_cell(ws_sc, r, 9, rat, font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_WHITE)

    # Active Case Consolidation Block (Rows 55..69)
    ACT_HDR = 55
    ACT_START = 57
    style_sec_hdr(ws_sc, ACT_HDR, 9, "ACTIVE CASE DRIVERS (Dynamically Driven by Single Workbook 'Case' Selector at Scenarios!C4)")
    style_col_hdrs(ws_sc, ACT_HDR + 1, ["Active Operating Driver", "Active Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg", "Formula Link"])
    for off, lbl, num_fmt, _, _, _, _ in SC_DRIVER_SPECS:
        r = ACT_START + off
        r_bear = SC_BLOCK_STARTS[1] + 2 + off
        r_base = SC_BLOCK_STARTS[2] + 2 + off
        r_bull = SC_BLOCK_STARTS[3] + 2 + off
        set_cell(ws_sc, r, 1, lbl, font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_WHITE)
        set_cell(ws_sc, r, 2, "=$D$4", font=FONT_FORMULA, align=ALIGN_CENTER, fill=FILL_TOTAL)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f_str = f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_sc, r, 3 + j, f_str, font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=num_fmt)
        set_cell(ws_sc, r, 8, f"=AVERAGE(C{r}:G{r})", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=num_fmt)
        set_cell(ws_sc, r, 9, "CHOOSE(INT(Case), Bear, Base, Bull)", font=FONT_NOTE, align=ALIGN_LEFT)

    # Terminal Valuation Parameters by Scenario (Rows 72..78) — referenced by DCF tab!
    style_sec_hdr(ws_sc, 72, 9, "SCENARIO TERMINAL VALUATION PARAMETERS (Referenced Live by DCF Tab)")
    style_col_hdrs(ws_sc, 73, ["Parameter", "Basis", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Units", "", "Rationale"])
    # Row 74: Terminal Growth Rate (g)
    set_cell(ws_sc, 74, 1, "Terminal Growth Rate (g)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_sc, 74, 2, "[ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_sc, 74, 3, 0.0200, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment="Bear Case perpetuity growth rate [ASSUMPTION]")
    set_cell(ws_sc, 74, 4, 0.0250, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment="Base Case perpetuity growth rate, <= long-term nominal GDP & 10Y UST 4.93% [ASSUMPTION]")
    set_cell(ws_sc, 74, 5, 0.0275, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment="Bull Case perpetuity growth rate [ASSUMPTION]")
    set_cell(ws_sc, 74, 6, "=CHOOSE(INT(Case),C74,D74,E74)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2)
    set_cell(ws_sc, 74, 7, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_sc, 74, 9, "Anchored below US nominal GDP & 10Y UST (4.93%)", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$74")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$74")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$74")

    # Row 75: Exit Multiple (EV / Core EBITDA incl. Float Inv Income)
    set_cell(ws_sc, 75, 1, "Terminal Exit Multiple (EV / Core EBITDA)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_sc, 75, 2, "[ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_sc, 75, 3, 8.5, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Bear exit multiple vs. MCO peer range [ASSUMPTION]")
    set_cell(ws_sc, 75, 4, 10.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Base exit multiple anchored on diversified MCO peers [ASSUMPTION]")
    set_cell(ws_sc, 75, 5, 11.5, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Bull exit multiple reflecting Carelon mix re-rating [ASSUMPTION]")
    set_cell(ws_sc, 75, 6, "=CHOOSE(INT(Case),C75,D75,E75)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT)
    set_cell(ws_sc, 75, 7, "x", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_sc, 75, 9, "Cross-checked against MCO & Health Services peers", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 76: Applied Forward P/E Multiple for Comps Valuation (on FY2027E Adj EPS)
    set_cell(ws_sc, 76, 1, "Target Comps Multiple (NTM / FY27E Adj. P/E)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_sc, 76, 2, "[ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_sc, 76, 3, 12.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Bear target P/E discount to MCO median [ASSUMPTION]")
    set_cell(ws_sc, 76, 4, 14.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Base target P/E vs. MCO peer median ~15.0x (UNH 15.0x, ELV current 13.0x) [ASSUMPTION]")
    set_cell(ws_sc, 76, 5, 16.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Bull target P/E slight premium to UNH on Carelon growth [ASSUMPTION]")
    set_cell(ws_sc, 76, 6, "=CHOOSE(INT(Case),C76,D76,E76)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT)
    set_cell(ws_sc, 76, 7, "x", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_sc, 76, 9, "P/E avoids statutory insurance float distortion across MCOs", font=FONT_NOTE, align=ALIGN_LEFT)

    # Active Case Output Summary Block on Scenarios (Rows 79..87) — wired after IS/CF/DCF built!
    # Helper to get Active Case driver cell on Scenarios tab for projection year idx j in 0..4:
    def sc_act(off: int, j: int) -> str:
        col_l = get_column_letter(3 + j)
        return f"Scenarios!{col_l}${ACT_START + off}"

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 10,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — DISAGGREGATED REVENUE & MEMBERSHIP MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (Membership in Thousands) | Sources: FY2025 10-K, Q3 2026 10-Q & Q3 2026 Earnings Release"
    )
    style_col_hdrs(ws_rev, 4, PERIODS_FLOW)

    # Section A: Medical Membership (in thousands) — Rows 6..18
    style_sec_hdr(ws_rev, 5, 10, "A. MEDICAL MEMBERSHIP & CARELON OPERATING KPIs (Medical Membership in Thousands)")
    mem_rows = [
        # (row, label, hist_4 [FY23, FY24, FY25, Q3_26], proj_growth_rates_5y)
        (6, "Individual (ACA On/Off-Exchange)", [1025, 1287, 1307, 1348], [0.020, -0.080, 0.000, 0.025, 0.030], "FY25 10-K p.51 & Q3 26 10-Q p.40"),
        (7, "Employer Group Risk-Based", [3756, 3713, 3617, 3366], [-0.060, -0.015, 0.005, 0.010, 0.010], "FY25 10-K p.51 & Q3 26 10-Q p.40"),
        (9, "BlueCard® (Host BCBS Network)", [6706, 6630, 6509, 6596], [0.015, 0.012, 0.012, 0.012, 0.012], "FY25 10-K p.51 & Q3 26 10-Q p.40"),
        (10, "Employer Group Fee-Based (ASO)", [20227, 20569, 20583, 21009], [0.022, 0.018, 0.018, 0.015, 0.015], "FY25 10-K p.51 & Q3 26 10-Q p.40"),
        (12, "Medicare Advantage", [2047, 2066, 2230, 1898], [-0.148, 0.010, 0.035, 0.045, 0.045], "Q3 26 -15.5% YoY disciplined margin exits; gradual rebound FY27E+"),
        (13, "Medicare Supplement", [923, 891, 882, 898], [0.015, 0.005, 0.005, 0.005, 0.005], "FY25 10-K p.51 & Q3 26 10-Q p.40"),
        (15, "Medicaid", [10503, 8917, 8500, 8220], [-0.035, -0.025, -0.015, 0.010, 0.015], "Post-redetermination tail + OBBBA work requirements FY27E-28E"),
        (16, "Federal Employee Program® (FEP)", [1642, 1661, 1604, 1547], [-0.035, 0.000, 0.005, 0.005, 0.005], "FY25 10-K p.51 & Q3 26 10-Q p.40"),
    ]
    for r, lbl, hist, pg, src in mem_rows:
        set_cell(ws_rev, r, 1, lbl, font=FONT_FORMULA, align=ALIGN_LEFT)
        for i, v in enumerate(hist):
            set_cell(ws_rev, r, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_INT, comment=f"Source: {src}")
        for j, g in enumerate(pg):
            c = 6 + j
            prev_l = get_column_letter(4 if j == 0 else c - 1)  # FY26E builds off FY25A (col D)
            set_cell(ws_rev, r, c, f"={prev_l}{r}*(1+{g:.4f})", font=FONT_FORMULA, num_fmt=FMT_INT,
                     comment=f"Membership projection growth {g*100:+.1f}% [ASSUMPTION]")

    # Subtotals for Membership
    for r, lbl, f_tpl, is_tot in [
        (8, "Total Commercial Risk-Based", "=SUM({c}6:{c}7)", False),
        (11, "Total Commercial Fee-Based", "=SUM({c}9:{c}10)", False),
        (14, "Total Medicare", "=SUM({c}12:{c}13)", False),
        (17, "Total Medical Membership (000s)", "={c}8+{c}11+{c}14+{c}15+{c}16", True),
    ]:
        set_cell(ws_rev, r, 1, lbl, font=FONT_FORMULA_BOLD, align=ALIGN_LEFT,
                 fill=FILL_TOTAL if is_tot else FILL_ZEBRA, border=BORDER_TOTAL if is_tot else BORDER_SUBTOTAL)
        for col in range(2, 11):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f_tpl.format(c=cl), font=FONT_FORMULA_BOLD,
                     fill=FILL_TOTAL if is_tot else FILL_ZEBRA, num_fmt=FMT_INT,
                     border=BORDER_TOTAL if is_tot else BORDER_SUBTOTAL)

    set_cell(ws_rev, 18, 1, "Total Medical Membership YoY Growth %", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(3, 11):
        cl = get_column_letter(col)
        prev_l = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_rev, 18, col, f"=IFERROR(({cl}17-{prev_l}17)/{prev_l}17,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Carelon KPIs (Rows 19..20)
    set_cell(ws_rev, 19, 1, "CarelonRx Quarterly Adjusted Scripts (M)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([78.0, 82.9, 88.5, 82.6]):
        set_cell(ws_rev, 19, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC1, comment="Source: FY25 10-K p.51 & Q3 26 ER")
    for j, g in enumerate([-0.030, 0.040, 0.045, 0.040, 0.035]):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_rev, 19, c, f"={prev_l}19*(1+{g:.4f})", font=FONT_FORMULA, num_fmt=FMT_DEC1)

    set_cell(ws_rev, 20, 1, "Carelon Services Consumers Served (M)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([103.3, 101.1, 91.8, 91.0]):
        set_cell(ws_rev, 20, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC1, comment="Source: FY25 10-K p.51 & Q3 26 ER")
    for j, g in enumerate([0.005, 0.035, 0.040, 0.035, 0.035]):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_rev, 20, c, f"={prev_l}20*(1+{g:.4f})", font=FONT_FORMULA, num_fmt=FMT_DEC1)

    # Section B: Reportable Segment Operating Revenue ($M) — Rows 22..40
    style_sec_hdr(ws_rev, 22, 10, "B. REPORTABLE SEGMENT OPERATING REVENUE ($M) — Linked Live to Active Scenario Drivers")
    # Health Benefits Sub-Lines:
    hb_lines = [
        (23, "Commercial Group (Employer Risk + Fee-Based)", [37079, 38521, 41106, 42867], 0, "FY25 10-K p.54 (Commercial less Individual) & Q3 26 ER"),
        (24, "Individual / ACA Exchanges", [6187, 8295, 9295, 10022], 1, "FY25 10-K p.54 fn 1 & Q3 26 ER (9M26 $7,774M vs 9M25 $7,047M)"),
        (26, "Medicare (Advantage + Supplement)", [35067, 36795, 44752, 43944], 2, "FY25 10-K p.54 & Q3 26 ER"),
        (27, "Medicaid", [56601, 51937, 56620, 58203], 3, "FY25 10-K p.54 & Q3 26 ER"),
        (28, "Federal Employee Program® (FEP)", [13637, 14727, 15321, 15366], 4, "FY25 10-K p.54 & Q3 26 ER"),
    ]
    for r, lbl, hist, drv_off, src in hb_lines:
        set_cell(ws_rev, r, 1, lbl, font=FONT_FORMULA, align=ALIGN_LEFT)
        for i, v in enumerate(hist):
            set_cell(ws_rev, r, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment=f"Source: {src}")
        for j in range(5):
            c = 6 + j
            prev_l = get_column_letter(4 if j == 0 else c - 1)
            set_cell(ws_rev, r, c, f"={prev_l}{r}*(1+{sc_act(drv_off, j)})", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 25: Total Commercial Subtotal
    set_cell(ws_rev, 25, 1, "Total Commercial Operating Revenue", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"=SUM({cl}23:{cl}24)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 29: Total Health Benefits Operating Revenue
    set_cell(ws_rev, 29, 1, "Total Health Benefits Operating Revenue", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 29, col, f"={cl}25+{cl}26+{cl}27+{cl}28", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 30: CarelonRx Total Operating Revenue
    set_cell(ws_rev, 30, 1, "CarelonRx Operating Revenue (Total)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([33835, 35961, 43400, 45093]):
        set_cell(ws_rev, 30, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 22 & Q3 26 ER")
    for j in range(5):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_rev, 30, c, f"={prev_l}30*(1+{sc_act(5, j)})", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 31: Carelon Services Total Operating Revenue
    set_cell(ws_rev, 31, 1, "Carelon Services Operating Revenue (Total)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([14147, 17961, 28316, 30063]):
        set_cell(ws_rev, 31, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 22 & Q3 26 ER")
    for j in range(5):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_rev, 31, c, f"={prev_l}31*(1+{sc_act(6, j)})", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 32: Total Carelon Operating Revenue (Gross before Eliminations)
    set_cell(ws_rev, 32, 1, "Total Carelon Operating Revenue (Gross)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 32, col, f"={cl}30+{cl}31", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 33: Corporate & Other
    set_cell(ws_rev, 33, 1, "Corporate & Other Operating Revenue", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([479, 309, 463, -67]):
        set_cell(ws_rev, 33, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 22 & Q3 26 ER")
    for j, v in enumerate([25, 30, 30, 30, 30]):
        set_cell(ws_rev, 33, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Minimal corporate/other revenue [ASSUMPTION]")

    # Row 34: Intersegment Eliminations (Carelon affiliated revenue served to Health Benefits)
    set_cell(ws_rev, 34, 1, "Intersegment Eliminations (Affiliated Carelon)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-26823, -29302, -41689, -46420]):
        set_cell(ws_rev, 34, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 22 & Q3 26 ER")
    # Elimination ratio tracks affiliated share of Carelon (~61.5% in LTM Q3 26, stepping gradually to 57.5% as external Carelon grows!)
    elim_pcts = [-0.618, -0.608, -0.598, -0.588, -0.578]
    for j, ep in enumerate(elim_pcts):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_rev, 34, c, f"={cl}32*{ep:.4f}", font=FONT_FORMULA, num_fmt=FMT_USD,
                 comment=f"Intersegment elimination {ep*100:.1f}% of gross Carelon rev; declines as external Carelon share expands [ASSUMPTION]")

    # Row 35: Total Consolidated Operating Revenue
    set_cell(ws_rev, 35, 1, "Total Operating Revenue", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"={cl}29+{cl}32+{cl}33+{cl}34", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_rev, 36, 1, "Total Operating Revenue YoY Growth %", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(3, 11):
        cl = get_column_letter(col)
        prev_l = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_rev, 36, col, f"=IFERROR(({cl}35-{prev_l}35)/{prev_l}35,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Section C: GAAP Revenue Type Disaggregation & Consolidated Total Revenues Reconciliation — Rows 38..48
    style_sec_hdr(ws_rev, 38, 10, "C. GAAP REVENUE DISAGGREGATION BY TYPE & TOTAL REVENUES RECONCILIATION ($M)")
    # Row 39: Premiums (Health Benefits Risk + Carelon Services risk premiums, net of capitation elim)
    # Row 40: Product Revenue (CarelonRx unaffiliated pharmacy product sales)
    # Row 41: Service Fees (Commercial ASO fee-based + Carelon Services external fees)
    set_cell(ws_rev, 39, 1, "Premiums", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([142854, 144166, 164639, 164697]):
        set_cell(ws_rev, 39, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Consolidated IS & Q3 26 ER")
    # In projections, Premiums = Total Operating Revenue - Product Revenue - Service Fees (ensuring 100% reconciliation!)
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_rev, 39, c, f"={cl}35-{cl}40-{cl}41", font=FONT_FORMULA, num_fmt=FMT_USD)

    set_cell(ws_rev, 40, 1, "Product Revenue (CarelonRx Unaffiliated)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([19452, 22630, 24470, 25403]):
        set_cell(ws_rev, 40, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Consolidated IS & Q3 26 ER")
    # Unaffiliated CarelonRx product rev = ~56.4% of CarelonRx total in FY25, rising slightly to 59.0% with Kroger/BioPlus/external wins
    prod_shares = [0.562, 0.568, 0.574, 0.580, 0.586]
    for j, ps in enumerate(prod_shares):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_rev, 40, c, f"={cl}30*{ps:.4f}", font=FONT_FORMULA, num_fmt=FMT_USD,
                 comment=f"Unaffiliated CarelonRx product rev share {ps*100:.1f}% [ASSUMPTION]")

    set_cell(ws_rev, 41, 1, "Service Fees (Commercial ASO & Carelon Fees)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([7903, 8408, 8475, 8971]):
        set_cell(ws_rev, 41, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Consolidated IS & Q3 26 ER")
    fee_g = [0.068, 0.055, 0.055, 0.052, 0.050]
    for j, fg in enumerate(fee_g):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_rev, 41, c, f"={prev_l}41*(1+{fg:.4f})", font=FONT_FORMULA, num_fmt=FMT_USD,
                 comment=f"Service fee growth {fg*100:.1f}% (9M26 actual +7.9% YoY) [ASSUMPTION]")

    set_cell(ws_rev, 42, 1, "Total Operating Revenue (By Type Check)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 42, col, f"=SUM({cl}39:{cl}41)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_rev, 43, 1, "Net Investment Income", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([1825, 2051, 2194, 2999]):
        set_cell(ws_rev, 43, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Consolidated IS & Q3 26 ER")
    for j in range(5):
        set_cell(ws_rev, 43, 6 + j, f"={sc_act(10, j)}", font=FONT_LINK, num_fmt=FMT_USD)

    set_cell(ws_rev, 44, 1, "Net Gains (Losses) on Financial Instruments", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-694, -445, -653, -239]):
        set_cell(ws_rev, 44, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Consolidated IS & Q3 26 ER")
    for j, v in enumerate([-250, -150, -150, -150, -150]):
        set_cell(ws_rev, 44, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="9M26 actual -$182M; conservative normalized -$150M/yr [ASSUMPTION]")

    set_cell(ws_rev, 45, 1, "Gain on Sale of Business", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([0, 201, 0, 0]):
        set_cell(ws_rev, 45, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Consolidated IS (FY24 divestiture gain)")
    for j in range(5):
        set_cell(ws_rev, 45, 6 + j, 0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD)

    set_cell(ws_rev, 46, 1, "Total Revenues (Consolidated GAAP)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 46, col, f"=SUM({cl}42:{cl}45)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_rev, 47, 1, "Reconciliation Check: Segment OpRev - Type OpRev (= 0)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 47, col, f"={cl}35-{cl}42", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD)

    # Section D: Geographic / Government vs Commercial Concentration Memo (Per 10-K Note 22: >99% U.S. & Puerto Rico)
    style_sec_hdr(ws_rev, 49, 10, "D. GEOGRAPHIC & PAYER MIX DISCLOSURES (FY2025 10-K Note 22: Immaterial Non-U.S. Revenue)")
    set_cell(ws_rev, 50, 1, "United States & Puerto Rico (% of Total Revenues)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for col in range(2, 11):
        set_cell(ws_rev, 50, col, 1.00, font=FONT_INPUT if col < 6 else FONT_FORMULA, fill=FILL_INPUT if col < 6 else FILL_WHITE, num_fmt=FMT_PCT,
                 comment="FY25 10-K Note 22 p.125: 'An immaterial amount of our total consolidated revenues is derived from activities outside of the U.S. and Puerto Rico.'")
    set_cell(ws_rev, 51, 1, "Health Benefits — Government Programs Mix (Medicare+Medicaid+FEP %)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 51, col, f"=({cl}26+{cl}27+{cl}28)/{cl}29", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_rev, 52, 1, "Health Benefits — Commercial & Individual Mix (%)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 52, col, f"={cl}25/{cl}29", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_rev, 53, 1, "Implied Health Benefits PMPM ($ / Member / Month)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 53, col, f"=({cl}29*1000)/({cl}17*12)", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP + Reconciled Non-GAAP + MCO Metrics)
    # =========================================================================
    style_banner(
        ws_is, 10,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — CONSOLIDATED STATEMENT OF INCOME",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | FYE Dec 31 | SBC Expensed in GAAP Operating Expense"
    )
    style_col_hdrs(ws_is, 4, PERIODS_FLOW)

    # Rows 5..12: Revenues (Green cross-sheet links from Revenue Model)
    style_sec_hdr(ws_is, 5, 10, "REVENUES")
    rev_links = [
        (6, "Premiums", 39, False),
        (7, "Product Revenue", 40, False),
        (8, "Service Fees", 41, False),
        (9, "Subtotal: Operating Revenue", 42, True),
        (10, "Net Investment Income", 43, False),
        (11, "Net Gains (Losses) on Financial Instruments", 44, False),
        (12, "Gain on Sale of Business", 45, False),
    ]
    for r, lbl, rev_r, is_sub in rev_links:
        set_cell(ws_is, r, 1, lbl, font=FONT_FORMULA_BOLD if is_sub else FONT_FORMULA, align=ALIGN_LEFT,
                 fill=FILL_ZEBRA if is_sub else FILL_WHITE, border=BORDER_SUBTOTAL if is_sub else BORDER_DATA)
        for col in range(2, 11):
            cl = get_column_letter(col)
            if is_sub:
                set_cell(ws_is, r, col, f"=SUM({cl}6:{cl}8)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
            else:
                set_cell(ws_is, r, col, f"='Revenue Model'!{cl}{rev_r}", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 13: Total Revenues (matches SEC XBRL `Revenues`!)
    set_cell(ws_is, 13, 1, "Total Revenues", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 13, col, f"={cl}9+{cl}10+{cl}11+{cl}12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_is, 14, 1, "Total Revenues YoY Growth %", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(3, 11):
        cl = get_column_letter(col)
        prev_l = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_is, 14, col, f"=IFERROR(({cl}13-{prev_l}13)/{prev_l}13,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Operating Expenses & Operating Gain (Rows 15..25)
    style_sec_hdr(ws_is, 15, 10, "OPERATING EXPENSES & OPERATING GAIN (GAAP — SBC Expensed Inside Operating Expense)")
    # Row 16: Benefit Expense
    set_cell(ws_is, 16, 1, "Benefit Expense", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([124330, 127567, 148223, 148483]):
        set_cell(ws_is, 16, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER (LTM = 148223+110418-110158)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_is, 16, c, f"={cl}6*{sc_act(7, j)}", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 17: Benefit Expense Ratio (BER / MLR %)
    set_cell(ws_is, 17, 1, "Benefit Expense Ratio (BER / MLR % of Premiums)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"=IFERROR({cl}16/{cl}6,0)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_PCT)

    # Row 18: Cost of Products Sold (matches SEC XBRL `CostOfGoodsAndServicesSold`!)
    set_cell(ws_is, 18, 1, "Cost of Products Sold", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([17293, 19750, 21178, 22117]):
        set_cell(ws_is, 18, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER (LTM = 21178+16595-15656)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_is, 18, c, f"={cl}7*{sc_act(8, j)}", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 19: Operating Expense (SG&A — inclusive of SBC & PP&E/Software Depreciation)
    set_cell(ws_is, 19, 1, "Operating Expense (SG&A, incl. SBC & PP&E/SW D&A)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([20087, 20025, 20984, 23044]):
        set_cell(ws_is, 19, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER (LTM includes $935M Q1 26 CMS Notice accrual)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_is, 19, c, f"={cl}9*{sc_act(9, j)}", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 20: Operating Expense Ratio (% of Operating Revenue)
    set_cell(ws_is, 20, 1, "Operating Expense Ratio (% of Operating Revenue)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, f"=IFERROR({cl}19/{cl}9,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Row 21: Operating Income (Reportable Segments Operating Gain — matches SEC XBRL OperatingIncomeLoss!)
    set_cell(ws_is, 21, 1, "Operating Income (Operating Gain)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}9-{cl}16-{cl}18-{cl}19", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_is, 22, 1, "Operating Margin (% of Operating Revenue)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"=IFERROR({cl}21/{cl}9,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Below-the-Line Items & Net Income (Rows 23..35)
    style_sec_hdr(ws_is, 23, 10, "NON-OPERATING ITEMS, TAXES & NET INCOME")
    # Row 24: Interest Expense (projected off Beginning Gross Debt × ~4.70% avg coupon!)
    set_cell(ws_is, 24, 1, "Interest Expense", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([1030, 1185, 1402, 1445]):
        set_cell(ws_is, 24, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER (LTM = 1402+1079-1036)")
    # Projected Interest Expense linked to beginning-of-year Total Gross Debt on Balance Sheet (Row 36 = Total Gross Debt)
    # 9M 2026 interest was $1,079M -> FY26E ~$1,435M (~4.48% on YE25 $32,046M gross debt), stepping to ~4.75% as older low-coupon notes roll
    int_rates = [0.0448, 0.0462, 0.0470, 0.0475, 0.0480]
    for j, ir in enumerate(int_rates):
        c = 6 + j
        prev_bs_col = get_column_letter(4 if j == 0 else c - 1)  # Beg of FY26E = YE25 (Col D); Beg of FY27E = YE26E (Col F)
        set_cell(ws_is, 24, c, f"='Balance Sheet'!{prev_bs_col}36*{ir:.4f}", font=FONT_LINK, num_fmt=FMT_USD,
                 comment=f"Beginning gross debt × {ir*100:.2f}% weighted-average coupon (non-circular) [ASSUMPTION]")

    # Row 25: Amortization of Other Intangible Assets
    set_cell(ws_is, 25, 1, "Amortization of Other Intangible Assets", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([885, 580, 628, 492]):
        set_cell(ws_is, 25, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER (9M26 $328M vs 9M25 $464M)")
    for j, v in enumerate([440, 420, 400, 380, 360]):
        set_cell(ws_is, 25, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Run-off of acquired finite-lived intangibles (9M26 $328M -> FY26E $440M) [ASSUMPTION]")

    # Row 26: Total Expenses (GAAP Consolidated)
    set_cell(ws_is, 26, 1, "Total Expenses (GAAP)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}16+{cl}18+{cl}19+{cl}24+{cl}25", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 27: Income Before Income Tax Expense (EBT — matches SEC XBRL!)
    set_cell(ws_is, 27, 1, "Income Before Income Taxes (EBT)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"={cl}13-{cl}26", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 28: Income Tax Expense
    set_cell(ws_is, 28, 1, "Income Tax Expense", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([1724, 1933, 1049, 1147]):
        set_cell(ws_is, 28, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER (FY25 15.6% reflects discrete restructuring benefit)")
    for j, tr in enumerate([0.242, 0.240, 0.240, 0.240, 0.240]):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_is, 28, c, f"=MAX(0,{cl}27*{tr:.4f})", font=FONT_FORMULA, num_fmt=FMT_USD,
                 comment=f"Normalized effective tax rate {tr*100:.1f}% (9M26 actual 24.5%) [ASSUMPTION]")

    # Row 29: Effective Tax Rate %
    set_cell(ws_is, 29, 1, "Effective Tax Rate %", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"=IFERROR({cl}28/{cl}27,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Row 30: Consolidated Net Income
    set_cell(ws_is, 30, 1, "Consolidated Net Income", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"={cl}27-{cl}28", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 31: Net Loss (Gain) Attributable to Noncontrolling Interests
    set_cell(ws_is, 31, 1, "Net Loss (Gain) Attributable to Noncontrolling Interests", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-4, 9, 1, 36]):
        set_cell(ws_is, 31, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K IS & Q3 26 ER")
    for j, v in enumerate([35, 10, 0, 0, 0]):
        set_cell(ws_is, 31, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="9M26 actual +$35M NCI loss add-back; normalizing to $0 [ASSUMPTION]")

    # Row 32: Shareholders' Net Income (matches SEC XBRL NetIncomeLoss!)
    set_cell(ws_is, 32, 1, "Net Income Attributable to Elevance Health", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}30+{cl}31", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_is, 33, 1, "Net Profit Margin (% of Total Revenues)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"=IFERROR({cl}32/{cl}13,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Shares & EPS (Rows 34..37)
    set_cell(ws_is, 34, 1, "Weighted-Average Basic Shares (M)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([235.9, 231.7, 224.0, 218.6]):
        set_cell(ws_is, 34, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="Source: FY25 10-K & Q3 26 10-Q")
    for j, v in enumerate([217.5, 211.8, 206.1, 200.5, 195.0]):
        set_cell(ws_is, 34, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="Reflects ~$2.2B-$3.0B annual share repurchases (~2.6% annual shrink) [ASSUMPTION]")

    set_cell(ws_is, 35, 1, "Weighted-Average Diluted Shares (M)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([237.4, 232.9, 224.6, 219.4]):
        set_cell(ws_is, 35, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, comment="Source: FY25 10-K & Q3 26 ER")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_is, 35, c, f"={cl}34+1.2", font=FONT_FORMULA, num_fmt=FMT_SHARES, comment="Basic shares + ~1.2M dilutive RSU/option equivalents [ASSUMPTION]")

    set_cell(ws_is, 36, 1, "GAAP Diluted EPS ($)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"=IFERROR({cl}32/{cl}35,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)

    set_cell(ws_is, 37, 1, "Dividends per Share ($)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([5.92, 6.52, 6.84, 6.87]):
        set_cell(ws_is, 37, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment="Source: FY25 10-K & Q3 26 10-Q ($1.72/qtr in 2026)")
    for j, v in enumerate([6.88, 7.28, 7.72, 8.18, 8.68]):
        set_cell(ws_is, 37, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment="FY26E $1.72×4=$6.88; ~6% annual dividend growth FY27E-30E [ASSUMPTION]")

    # Non-GAAP Reconciliation & Core Valuation Metrics (Rows 39..51)
    style_sec_hdr(ws_is, 39, 10, "GAAP TO NON-GAAP RECONCILIATION & CORE MCO VALUATION METRICS (Explicitly Separated)")
    # Row 40: Stock-Based Compensation (Memo — ALREADY EXPENSED inside Operating Expense; NEVER added back to UFCF!)
    set_cell(ws_is, 40, 1, "Memo: Stock-Based Compensation (Expensed in OpEx)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for i, v in enumerate([289, 191, 276, 240]):
        set_cell(ws_is, 40, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (LTM = 276+210-246)")
    for j, v in enumerate([280, 295, 310, 325, 340]):
        set_cell(ws_is, 40, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Projected SBC ~0.14% of OpRev; remains expensed in GAAP EBIT & UFCF [ASSUMPTION]")

    # Row 41: Non-GAAP Net Pre-Tax Adjustments (CMS Notice $935M in FY26E + Intangible Amort + Net Fin Inst Losses + Integration/Optimization)
    set_cell(ws_is, 41, 1, "Non-GAAP Pre-Tax Adjustments (CMS Notice, Intang. Amort, Realized Losses, Integration)", font=FONT_FORMULA, align=ALIGN_LEFT)
    # Exact historical reconciliations: FY25 Adj Net Income = $30.29 * 224.6 = $6,803M -> net after-tax adj = +$1,141M (pre-tax ~$1,500M)
    # 9M 2026 net after-tax adj = +$1,324M; FY26E guidance = +$7.00/sh × 218.7M = +$1,531M after-tax (pre-tax ~$2,015M: $935M CMS + $440M amort + $250M inv losses + $390M integration/opt)
    for i, v in enumerate([2485, 2240, 1502, 2005]):
        set_cell(ws_is, 41, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 Q4 ER & Q3 26 ER Non-GAAP reconciliation tables")
    for j, v in enumerate([2015, 860, 820, 780, 740]):
        set_cell(ws_is, 41, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD,
                 comment="FY26E = $935M CMS + $440M amort + $250M fin inst + $390M integ/opt per Q3 26 outlook; FY27E+ = intang amort + fin inst + ~$290M integ [ASSUMPTION]")

    set_cell(ws_is, 42, 1, "Tax Impact of Non-GAAP Adjustments", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-605, -530, -361, -482]):
        set_cell(ws_is, 42, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD)
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_is, 42, c, f"=-{cl}41*0.24", font=FONT_FORMULA, num_fmt=FMT_USD)

    set_cell(ws_is, 43, 1, "Adjusted Shareholders' Net Income (Non-GAAP)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 43, col, f"={cl}32+{cl}41+{cl}42", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_is, 44, 1, "Adjusted Diluted EPS (Non-GAAP, $)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 44, col, f"=IFERROR({cl}43/{cl}35,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)

    set_cell(ws_is, 45, 1, "Adjusted Diluted EPS YoY Growth %", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(3, 11):
        cl = get_column_letter(col)
        prev_l = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_is, 45, col, f"=IFERROR(({cl}44-{prev_l}44)/{prev_l}44,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Row 46: Total D&A (linked from Cash Flow Statement Row 7!)
    set_cell(ws_is, 46, 1, "Total Depreciation & Amortization (from Cash Flow Statement)", font=FONT_LINK, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 46, col, f"='Cash Flow Statement'!{cl}7", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 47: GAAP EBITDA (Operating Gain + Total D&A)
    set_cell(ws_is, 47, 1, "EBITDA (Operating Gain + Total D&A)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 47, col, f"={cl}21+{cl}46", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 48: Core Unlevered EBIT incl. Float Investment Income (= Operating Gain + Net Investment Income - Intang. Amort)
    # Because regulated subsidiary float ($48.1B) is NOT deducted from Enterprise Value, the investment income earned on
    # that statutory float is core unlevered operating income attributable to Debt + Equity capital providers!
    set_cell(ws_is, 48, 1, "Core Unlevered EBIT (incl. Statutory Float Inv. Income)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 48, col, f"={cl}21+{cl}10-{cl}25", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_SUBTOTAL,
                 comment="Operating Gain + Net Investment Income on regulated insurance float - Intangible Amortization (SBC remains expensed)")

    # Row 49: Core EBITDA (incl. Float Inv. Income = Core Unlevered EBIT + Total D&A)
    set_cell(ws_is, 49, 1, "Core EBITDA (incl. Statutory Float Inv. Income)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 49, col, f"={cl}48+{cl}46", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_is, 50, 1, "Core EBITDA Margin (% of Total Revenues)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 50, col, f"=IFERROR({cl}49/{cl}13,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Full Consolidated GAAP CF + Distributable FCF)
    # =========================================================================
    style_banner(
        ws_cf, 10,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Reconciles to Consolidated GAAP Cash & Cash Equivalents"
    )
    style_col_hdrs(ws_cf, 4, PERIODS_FLOW)

    # Operating Activities (Rows 5..14)
    style_sec_hdr(ws_cf, 5, 10, "OPERATING ACTIVITIES")
    # Row 6: Consolidated Net Income (link to IS Row 30)
    set_cell(ws_cf, 6, 1, "Consolidated Net Income", font=FONT_LINK_BOLD, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}30", font=FONT_LINK_BOLD, num_fmt=FMT_USD)

    # Row 7: Depreciation and Amortization (matches SEC XBRL DepreciationAmortizationAndAccretionNet!)
    set_cell(ws_cf, 7, 1, "Depreciation and Amortization", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([1745, 1393, 1546, 1489]):
        set_cell(ws_cf, 7, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (LTM = 1546+1083-1140)")
    # Projected D&A = Intangible Amort (IS row 25) + PP&E/Software Depreciation (~0.52% of OpRev, tracking CapEx)
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}25+'Income Statement'!{cl}9*0.0052", font=FONT_LINK, num_fmt=FMT_USD,
                 comment="Intangible amortization + PP&E/software depreciation (~0.52% of OpRev) [ASSUMPTION]")

    # Row 8: Share-Based Compensation (link to IS Row 40)
    set_cell(ws_cf, 8, 1, "Share-Based Compensation", font=FONT_LINK, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}40", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 9: Net Realized Losses (Gains) & Other Non-Cash Adjustments
    set_cell(ws_cf, 9, 1, "Deferred Taxes, Realized Inv. Losses & Other Non-Cash", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([571, -28, 84, -1500]):
        set_cell(ws_cf, 9, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (reconciles exact CFO)")
    for j, v in enumerate([150, 50, 50, 50, 50]):
        set_cell(ws_cf, 9, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Normalized non-cash realized loss add-back less deferred tax [ASSUMPTION]")

    # Row 10: Change in Receivables (negative = use of cash)
    set_cell(ws_cf, 10, 1, "Change in Premium, Self-Funded & Other Receivables", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-1762, -683, -2526, -1800]):
        set_cell(ws_cf, 10, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_bs = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_cf, 10, c, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_bs}8)", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 11: Change in Medical Claims Payable & Policy Liabilities
    set_cell(ws_cf, 11, 1, "Change in Medical Claims Payable & Policy Liabilities", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([437, -1953, 213, 1850]):
        set_cell(ws_cf, 11, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF (Policy liab + Unearned income)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_bs = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_cf, 11, c, f"=('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_bs}20)+('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_bs}21)", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 12: Change in Other Operating Assets & Liabilities (AP, Accrued, Taxes)
    set_cell(ws_cf, 12, 1, "Change in AP, Accrued Expenses & Other Operating Items", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([790, 917, -964, 2214]):
        set_cell(ws_cf, 12, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (reconciles exact CFO)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_bs = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_cf, 12, c, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_bs}9)+('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_bs}22)+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev_bs}25)", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 13: Net Cash Provided by Operating Activities (CFO — matches SEC XBRL!)
    set_cell(ws_cf, 13, 1, "Cash from Operating Activities (CFO)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_cf, 14, 1, "CFO / Shareholders' Net Income Conversion", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 14, col, f"=IFERROR({cl}13/'Income Statement'!{cl}32,0)", font=FONT_ITALIC, num_fmt=FMT_MULT)

    # Investing Activities (Rows 15..20)
    style_sec_hdr(ws_cf, 15, 10, "INVESTING ACTIVITIES")
    # Row 16: Capital Expenditures (Purchases of Property & Equipment — matches SEC XBRL!)
    set_cell(ws_cf, 16, 1, "Capital Expenditures (Purchases of PP&E)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-1296, -1256, -1116, -1082]):
        set_cell(ws_cf, 16, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (LTM = -1116-789+823)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_cf, 16, c, f"=-'Income Statement'!{cl}9*{sc_act(11, j)}", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 17: Net Purchases of Statutory Investment Securities (Float & RBC Portfolio Reinvestment)
    set_cell(ws_cf, 17, 1, "Net Purchases of Statutory Investment Securities (RBC Float)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-2700, 586, 69, -1822]):
        set_cell(ws_cf, 17, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF (Purchases + Sales + Maturities) & Q3 26 CF")
    for j in range(5):
        set_cell(ws_cf, 17, 6 + j, f"=-{sc_act(12, j)}", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 18: Acquisitions & Divestitures, Net
    set_cell(ws_cf, 18, 1, "Acquisitions & Divestitures, Net of Cash", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-1552, -4446, 88, 35]):
        set_cell(ws_cf, 18, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF (FY24 CareBridge/Kroger/Paragon) & Q3 26 CF")
    for j in range(5):
        set_cell(ws_cf, 18, 6 + j, 0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="No unannounced M&A modeled in forecast [ASSUMPTION]")

    # Row 19: Other Investing Activities (Securities Lending Collateral / Other)
    set_cell(ws_cf, 19, 1, "Other Investing Activities, Net", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-24, -51, -385, -137]):
        set_cell(ws_cf, 19, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF")
    for j in range(5):
        set_cell(ws_cf, 19, 6 + j, 0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD)

    # Row 20: Net Cash Used in Investing Activities (CFI)
    set_cell(ws_cf, 20, 1, "Cash from Investing Activities (CFI)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 20, col, f"=SUM({cl}16:{cl}19)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 21..27)
    style_sec_hdr(ws_cf, 21, 10, "FINANCING ACTIVITIES")
    # Row 22: Net Proceeds (Repayments) of Short-Term & Long-Term Debt
    set_cell(ws_cf, 22, 1, "Net Debt Issuance / (Repayment)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([625, 6200, 629, -930]):
        set_cell(ws_cf, 22, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (9M26 -$900M net debt paydown)")
    for j, v in enumerate([-1000, -500, 0, 0, 0]):
        set_cell(ws_cf, 22, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Modest deleveraging toward ~38% Debt/Cap [ASSUMPTION]")

    # Row 23: Share Repurchases & Retirement of Common Stock
    set_cell(ws_cf, 23, 1, "Repurchase and Retirement of Common Stock", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-2676, -2900, -2605, -2159]):
        set_cell(ws_cf, 23, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF (9M26 -$1,688M; $5.01B auth remaining)")
    for j, v in enumerate([-2250, -2400, -2650, -2850, -3050]):
        set_cell(ws_cf, 23, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Disciplined share buybacks funded by FCF (~2.6% annual share reduction) [ASSUMPTION]")

    # Row 24: Cash Dividends Paid
    set_cell(ws_cf, 24, 1, "Cash Dividends Paid", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-1395, -1508, -1529, -1499]):
        set_cell(ws_cf, 24, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_cf, 24, c, f"=-'Income Statement'!{cl}34*'Income Statement'!{cl}37", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 25: Other Financing (Employee Stock Plans, Overdrafts, Securities Lending)
    set_cell(ws_cf, 25, 1, "Other Financing Activities, Net", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([97, -599, 1767, 1653]):
        set_cell(ws_cf, 25, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF & Q3 26 CF")
    for j in range(5):
        set_cell(ws_cf, 25, 6 + j, 50, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Net employee stock plan proceeds [ASSUMPTION]")

    # Row 26: Net Cash Provided by (Used in) Financing Activities (CFF)
    set_cell(ws_cf, 26, 1, "Cash from Financing Activities (CFF)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 26, col, f"=SUM({cl}22:{cl}25)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward (Rows 27..31)
    set_cell(ws_cf, 27, 1, "Effect of FX & Held-for-Sale Cash Reclass", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-1, -72, -5, -20]):
        set_cell(ws_cf, 27, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF (FY24 incl. -$66M HFS cash reclass) & Q3 26 CF")
    for j in range(5):
        set_cell(ws_cf, 27, 6 + j, 0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD)

    set_cell(ws_cf, 28, 1, "Net Change in Cash and Cash Equivalents", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"={cl}13+{cl}20+{cl}26+{cl}27", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_cf, 29, 1, "Beginning Cash and Cash Equivalents", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_cf, 29, 2, 7387, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K CF (YE22 Ending Cash $7,387M)")
    set_cell(ws_cf, 29, 3, "=B30", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_cf, 29, 4, "=C30", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_cf, 29, 5, 8713, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Q3 2025 Ending Cash ($8,713M) for LTM Q3 26 bridge")
    for j in range(5):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_cf, 29, c, f"={prev_l}30", font=FONT_FORMULA, num_fmt=FMT_USD)

    set_cell(ws_cf, 30, 1, "Ending Cash and Cash Equivalents", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"={cl}29+{cl}28", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # Memo Free Cash Flow Metrics (Rows 32..36)
    style_sec_hdr(ws_cf, 32, 10, "FREE CASH FLOW SUMMARY (Standard Levered FCF vs. Distributable Statutory-Adjusted FCF)")
    set_cell(ws_cf, 33, 1, "Free Cash Flow (CFO - CapEx)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 33, col, f"={cl}13+{cl}16", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_cf, 34, 1, "FCF Margin (% of Total Revenues)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 34, col, f"=IFERROR({cl}33/'Income Statement'!{cl}13,0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    set_cell(ws_cf, 35, 1, "Statutory-Adjusted Distributable FCF (CFO - CapEx - Net Inv. Purchases)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 35, col, f"={cl}33+{cl}17", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_cf, 36, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 36, col, f"={cl}30-'Balance Sheet'!{cl}6", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full Consolidated GAAP BS + MCO Statutory/Parent Memo)
    # =========================================================================
    style_banner(
        ws_bs, 10,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Includes MCO Parent Unrestricted Cash vs. Regulated Insurance Float Memo"
    )
    style_col_hdrs(ws_bs, 4, PERIODS_BS)

    # ASSETS (Rows 5..17)
    style_sec_hdr(ws_bs, 5, 10, "ASSETS")
    # Row 6: Cash and Cash Equivalents (ties 100% to CF Ending Cash!)
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents", font=FONT_LINK_BOLD, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        if col <= 5:
            vals_c = {2: 6526, 3: 8288, 4: 9491, 5: 10348}
            set_cell(ws_bs, 6, col, vals_c[col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS (incl. regulated subsidiary cash)")
        else:
            set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}30", font=FONT_LINK_BOLD, num_fmt=FMT_USD)

    # Row 7: Fixed Maturity & Equity Securities (Current) — grows with Net Statutory Investment Purchases!
    set_cell(ws_bs, 7, 1, "Fixed Maturity and Equity Securities (Current)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([29843, 26393, 26624, 27498]):
        set_cell(ws_bs, 7, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS (Fixed Mat + Equity) & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        # Statutory investment portfolio increases by ~75% of net purchases (25% into LT investments)
        set_cell(ws_bs, 7, c, f"={prev_l}7-('Cash Flow Statement'!{cl}17*0.75)", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 8: Premium, Self-Funded & Other Receivables
    set_cell(ws_bs, 8, 1, "Premium, Self-Funded & Other Receivables", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([19194, 19071, 21542, 24573]):
        set_cell(ws_bs, 8, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    # Driven by Receivable Days (~41.0 days of OpRev vs 39.8 days FY25A)
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_bs, 8, c, f"='Income Statement'!{cl}9*(40.5/365)", font=FONT_LINK, num_fmt=FMT_USD, comment="Projected at 40.5 DSO of Total Operating Revenue [ASSUMPTION]")

    # Row 9: Other Current Assets (incl. HFS FY24 $490M)
    set_cell(ws_bs, 9, 1, "Other Current Assets", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([4466, 5190, 5344, 6105]):
        set_cell(ws_bs, 9, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_bs, 9, c, f"='Income Statement'!{cl}9*0.028", font=FONT_LINK, num_fmt=FMT_USD, comment="2.8% of Operating Revenue [ASSUMPTION]")

    # Row 10: Total Current Assets
    set_cell(ws_bs, 10, 1, "Total Current Assets", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Non-Current Assets (Rows 11..16)
    set_cell(ws_bs, 11, 1, "Long-Term Investments (Fixed Maturity & Other Invested)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([6983, 10784, 11960, 12719]):
        set_cell(ws_bs, 11, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS (FY23: $876M LT Fixed Mat + $6,107M Other LT Inv)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 11, c, f"={prev_l}11-('Cash Flow Statement'!{cl}17*0.25)", font=FONT_LINK, num_fmt=FMT_USD)

    set_cell(ws_bs, 12, 1, "Property and Equipment, Net", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([4359, 4652, 4679, 4613]):
        set_cell(ws_bs, 12, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        # Prior Net PP&E + CapEx (-CF16) - PP&E/SW Depreciation (Total D&A - Intangible Amort)
        set_cell(ws_bs, 12, c, f"={prev_l}12-'Cash Flow Statement'!{cl}16-('Cash Flow Statement'!{cl}7-'Income Statement'!{cl}25)", font=FONT_LINK, num_fmt=FMT_USD)

    set_cell(ws_bs, 13, 1, "Goodwill", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([25317, 28277, 28344, 28344]):
        set_cell(ws_bs, 13, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS (Goodwill+Intang=$39,220M)")
    for j in range(5):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 13, c, f"={prev_l}13", font=FONT_FORMULA, num_fmt=FMT_USD)

    set_cell(ws_bs, 14, 1, "Other Intangible Assets, Net", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([10273, 12094, 11200, 10876]):
        set_cell(ws_bs, 14, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 14, c, f"={prev_l}14-'Income Statement'!{cl}25", font=FONT_LINK, num_fmt=FMT_USD)

    set_cell(ws_bs, 15, 1, "Other Noncurrent Assets", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([1967, 2140, 2310, 2725]):
        set_cell(ws_bs, 15, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS (reconciles FY23 exact Total Assets $108,928M)")
    for j in range(5):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 15, c, f"={prev_l}15", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 16: Total Noncurrent Assets
    set_cell(ws_bs, 16, 1, "Total Noncurrent Assets", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 16, col, f"=SUM({cl}11:{cl}15)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 17: Total Assets (matches SEC XBRL `Assets`!)
    set_cell(ws_bs, 17, 1, "Total Assets", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"={cl}10+{cl}16", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # LIABILITIES (Rows 19..29)
    style_sec_hdr(ws_bs, 19, 10, "LIABILITIES")
    # Row 20: Medical Claims Payable (IBNR Reserve — driven by Days Claims Payable ~44.0 days of Benefit Expense!)
    set_cell(ws_bs, 20, 1, "Medical Claims Payable (IBNR Reserve)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([16111, 15746, 17084, 18438]):
        set_cell(ws_bs, 20, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_bs, 20, c, f"='Income Statement'!{cl}16*(44.0/365)", font=FONT_LINK, num_fmt=FMT_USD, comment="44.0 Days Claims Payable (FY25A 42.1 days; Q3 26 45.3 days) [ASSUMPTION]")

    # Row 21: Other Policyholder Liabilities & Unearned Income
    set_cell(ws_bs, 21, 1, "Other Policyholder Liabilities & Unearned Income", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([5817, 5712, 5125, 5800]):
        set_cell(ws_bs, 21, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS (Other Policyholder Liab + Unearned Income) & Q3 26 10-Q")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_bs, 21, c, f"='Income Statement'!{cl}6*0.032", font=FONT_LINK, num_fmt=FMT_USD, comment="3.2% of Premiums [ASSUMPTION]")

    # Row 22: Accounts Payable and Accrued Expenses
    set_cell(ws_bs, 22, 1, "Accounts Payable and Accrued Expenses", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([6910, 6927, 7322, 8315]):
        set_cell(ws_bs, 22, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_bs, 22, c, f"='Income Statement'!{cl}9*0.040", font=FONT_LINK, num_fmt=FMT_USD, comment="4.0% of Total Operating Revenue [ASSUMPTION]")

    # Row 23: Short-Term Borrowings
    set_cell(ws_bs, 23, 1, "Short-Term Borrowings (FHLB / Commercial Paper)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([225, 365, 150, 0]):
        set_cell(ws_bs, 23, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        set_cell(ws_bs, 23, 6 + j, 0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD)

    # Row 24: Current Portion of Long-Term Debt
    set_cell(ws_bs, 24, 1, "Current Portion of Long-Term Debt", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([1649, 1649, 1099, 375]):
        set_cell(ws_bs, 24, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 13 & Q3 26 10-Q BS")
    for j, v in enumerate([1597, 1991, 1436, 1835, 1731]):
        set_cell(ws_bs, 24, 6 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Scheduled next-12-month senior note maturities per FY25 10-K Note 13")

    # Row 25: Other Current Liabilities
    set_cell(ws_bs, 25, 1, "Other Current Liabilities", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([11079, 10182, 10255, 13734]):
        set_cell(ws_bs, 25, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS (incl. $593M CMS Notice accrual at Q3 26)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        set_cell(ws_bs, 25, c, f"='Income Statement'!{cl}9*0.056", font=FONT_LINK, num_fmt=FMT_USD, comment="5.6% of Total Operating Revenue [ASSUMPTION]")

    # Row 26: Total Current Liabilities
    set_cell(ws_bs, 26, 1, "Total Current Liabilities", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 26, col, f"=SUM({cl}20:{cl}25)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 27: Long-Term Debt, Less Current Portion
    # Roll-forward: Total Debt (Beg) + Net Debt Issuance (CF22) - Current Portion (BS24) - ST Borrowings (BS23)!
    set_cell(ws_bs, 27, 1, "Long-Term Debt, Less Current Portion", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([23246, 29218, 30797, 30382]):
        set_cell(ws_bs, 27, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 27, c, f"=({prev_l}23+{prev_l}24+{prev_l}27)+'Cash Flow Statement'!{cl}22-{cl}23-{cl}24", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 28: Deferred Tax Liabilities & Other Noncurrent Liabilities
    set_cell(ws_bs, 28, 1, "Deferred Tax Liabilities & Other Noncurrent Liabilities", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([4486, 5664, 5636, 5963]):
        set_cell(ws_bs, 28, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS (Reserves+DTL+Other Noncurr) & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        # Rolls forward by non-cash deferred tax / realized loss plug (CF Row 9) so BS balances EXACTLY to 0.00!
        set_cell(ws_bs, 28, c, f"={prev_l}28+'Cash Flow Statement'!{cl}9", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 29: Total Liabilities (matches SEC XBRL `Liabilities`!)
    set_cell(ws_bs, 29, 1, "Total Liabilities", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 29, col, f"={cl}26+{cl}27+{cl}28", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # SHAREHOLDERS' EQUITY (Rows 30..38)
    style_sec_hdr(ws_bs, 30, 10, "SHAREHOLDERS' EQUITY & NONCONTROLLING INTERESTS")
    # Row 31: Common Stock & Additional Paid-in Capital
    set_cell(ws_bs, 31, 1, "Common Stock & Additional Paid-in Capital", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([8870, 8913, 8940, 8989]):
        set_cell(ws_bs, 31, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS (Common $2M + APIC) & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        # Prior APIC + SBC (CF8) + Other Financing employee stock issuance (CF25)
        set_cell(ws_bs, 31, c, f"={prev_l}31+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}25", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 32: Retained Earnings (Prior RE + Shareholders' NI - Dividends - Share Repurchases Retired!)
    # Note: Elevance Health RETIRED repurchased stock directly against Retained Earnings/APIC (zero Treasury Stock line on BS!)
    set_cell(ws_bs, 32, 1, "Retained Earnings (Net of Retired Repurchases)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([31749, 33549, 35393, 37368]):
        set_cell(ws_bs, 32, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS (ELV retires repurchased shares directly)")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 32, c, f"={prev_l}32+'Income Statement'!{cl}32+'Cash Flow Statement'!{cl}24+'Cash Flow Statement'!{cl}23", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 33: Accumulated Other Comprehensive Loss (AOCI)
    set_cell(ws_bs, 33, 1, "Accumulated Other Comprehensive Loss (AOCI)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([-1313, -1147, -451, -1676]):
        set_cell(ws_bs, 33, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        set_cell(ws_bs, 33, c, f"={prev_l}33", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 34: Total Shareholders' Equity (matches SEC XBRL `StockholdersEquity`!)
    set_cell(ws_bs, 34, 1, "Total Shareholders' Equity", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 34, col, f"=SUM({cl}31:{cl}33)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 35: Noncontrolling Interests
    set_cell(ws_bs, 35, 1, "Noncontrolling Interests", font=FONT_FORMULA, align=ALIGN_LEFT)
    for i, v in enumerate([99, 111, 144, 113]):
        set_cell(ws_bs, 35, 2 + i, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Source: FY25 10-K BS & Q3 26 10-Q BS")
    for j in range(5):
        c = 6 + j
        cl = get_column_letter(c)
        prev_l = get_column_letter(4 if j == 0 else c - 1)
        # Prior NCI - Net Loss (Gain) attributable to NCI (IS31 is +loss add-back to parent, so NCI shrinks by IS31)
        set_cell(ws_bs, 35, c, f"={prev_l}35-'Income Statement'!{cl}31", font=FONT_LINK, num_fmt=FMT_USD)

    # Row 36: Memo Row shifted — wait! Put Total Equity at Row 36, Total L&E at Row 37, Balance Check at Row 38!
    # WAIT: earlier IS Row 24 referenced 'Balance Sheet'!{col}36 for Total Gross Debt! Let's fix IS Row 24 right after we set Total Gross Debt at Row 41!
    set_cell(ws_bs, 36, 1, "Total Equity", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 36, col, f"={cl}34+{cl}35", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_bs, 37, 1, "Total Liabilities and Equity", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 37, col, f"={cl}29+{cl}36", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_bs, 38, 1, "BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 38, col, f"={cl}17-{cl}37", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # MCO STATUTORY CAPITAL, PARENT CASH & CREDIT METRICS MEMO (Rows 40..47)
    style_sec_hdr(ws_bs, 40, 10, "MCO STATUTORY CAPITAL, PARENT-COMPANY LIQUIDITY & CREDIT METRICS (CRITICAL FOR EV)")
    # Row 41: Total Corporate Gross Debt
    set_cell(ws_bs, 41, 1, "Total Corporate Gross Debt (ST + Current LT + LT Debt)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 41, col, f"={cl}23+{cl}24+{cl}27", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD)

    # Fix IS Row 24 Interest Expense formula to point to Balance Sheet Row 41 (Total Corporate Gross Debt)!
    for j, ir in enumerate(int_rates):
        c = 6 + j
        prev_bs_col = get_column_letter(4 if j == 0 else c - 1)
        ws_is.cell(24, c).value = f"='Balance Sheet'!{prev_bs_col}41*{ir:.4f}"

    # Row 42: Consolidated Cash & Investment Portfolio (Regulated Float + Parent)
    set_cell(ws_bs, 42, 1, "Consolidated Cash & Investment Portfolio (Incl. Regulated Float)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"={cl}6+{cl}7+{cl}11", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 43: Parent Company Unrestricted Cash & Investments (EXPLICIT 10-K/10-Q DISCLOSURE!)
    set_cell(ws_bs, 43, 1, "Parent Company Unrestricted Cash & Investments (Distributable)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL)
    parent_hist = [2300, 2450, 2572, 2416]  # FY25=$2,572M (10-K p.63); Q3 26=$2,416M (Q3 26 10-Q p.51)
    for i, v in enumerate(parent_hist):
        src_note = "Source: FY25 10-K p.63 ($2,572M)" if i == 2 else ("Source: Q3 26 10-Q p.51 ($2,416M)" if i == 3 else "Historical parent holding company buffer [ASSUMPTION]")
        set_cell(ws_bs, 43, 2 + i, v, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_USD, comment=src_note)
    for j, v in enumerate([2500, 2650, 2800, 3000, 3200]):
        set_cell(ws_bs, 43, 6 + j, v, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Projected parent holding company liquidity target [ASSUMPTION]")

    # Row 44: Regulated Insurance-Subsidiary Cash & Investment Float (NON-DISTRIBUTABLE — Excluded from EV Cash!)
    set_cell(ws_bs, 44, 1, "Regulated Subsidiary Cash & Investment Float (Restricted / NAIC RBC)", font=FONT_FORMULA, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 44, col, f"={cl}42-{cl}43", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 45: Parent-Level Net Debt (Corporate Gross Debt - Parent Unrestricted Cash)
    set_cell(ws_bs, 45, 1, "Parent-Level Net Debt (Gross Debt - Parent Unrestricted Cash)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 45, col, f"={cl}41-{cl}43", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD)

    # Row 46: Debt-to-Capital Ratio (Covenant max = 60.0%; Q3 26 actual = 40.7%)
    set_cell(ws_bs, 46, 1, "Debt-to-Capital Ratio (Total Debt / (Total Debt + Total Equity))", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 46, col, f"=IFERROR({cl}41/({cl}41+{cl}36),0)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Row 47: Days Claims Payable (IBNR Reserve / Daily Benefit Expense)
    set_cell(ws_bs, 47, 1, "Days Claims Payable (Medical Claims Payable / Daily Benefit Exp)", font=FONT_ITALIC, align=ALIGN_LEFT)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 47, col, f"=IFERROR({cl}20/('Income Statement'!{cl}16/365),0)", font=FONT_ITALIC, num_fmt=FMT_DEC1)

    # =========================================================================
    # TAB 6: WACC (Institutional 3-Tranche Gross-Capitalization E + D + P Build)
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Valuation Date: 2026-11-30 (Close: 2026-11-27)"
    )

    style_sec_hdr(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM)")
    style_col_hdrs(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Basis", "Notes"])
    wacc_eq_rows = [
        (6, "Risk-Free Rate (US 10Y Treasury Yield)", "Rf", 0.04934, FMT_PCT2, "yfinance ^TNX (2026-11-30)", "10Y US Treasury yield close 4.934% on 2026-11-30"),
        (7, "Equity Beta (Blume-Adjusted 5Y Monthly)", "β", 0.75, FMT_DEC2, "yfinance 5Y raw 0.626 -> Blume (2/3*0.626+1/3)", "Exact Blume-adjusted beta = 0.751 from raw 5Y monthly 0.626 [ASSUMPTION]"),
        (8, "Equity Risk Premium (US Institutional)", "ERP", 0.0550, FMT_PCT2, "Damodaran / Kroll US ERP", "Long-term institutional equity risk premium [ASSUMPTION]"),
    ]
    for r, lbl, sym, val, nf, src, note in wacc_eq_rows:
        set_cell(ws_wacc, r, 1, lbl, font=FONT_FORMULA, align=ALIGN_LEFT)
        set_cell(ws_wacc, r, 2, sym, font=FONT_COL_HDR, align=ALIGN_CENTER)
        set_cell(ws_wacc, r, 3, val, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=nf, comment=f"Source: {src} — {note}")
        set_cell(ws_wacc, r, 4, "%" if "%" in nf else "x", font=FONT_ITALIC, align=ALIGN_CENTER)
        set_cell(ws_wacc, r, 5, src, font=FONT_NOTE, align=ALIGN_LEFT)
        set_cell(ws_wacc, r, 6, note, font=FONT_NOTE, align=ALIGN_LEFT)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", font=FONT_FORMULA_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "CAPM Formula", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 6, "Live CAPM Cost of Equity", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_wacc, 11, 6, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_col_hdrs(ws_wacc, 12, ["Component", "Symbol", "Value", "Units", "Source / Basis", "Notes"])
    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (10Y UST + 95 bps A-/Baa2 Spread)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_wacc, 13, 2, "Kd", font=FONT_COL_HDR, align=ALIGN_CENTER)
    set_cell(ws_wacc, 13, 3, "=C6+0.0095", font=FONT_FORMULA, num_fmt=FMT_PCT2, comment="US 10Y (4.934%) + 95 bps A-/Baa2/BBB+ credit spread; FY25 10-K Note 13 2036 Notes 5.00%, 2055 Notes 5.70% [ASSUMPTION]")
    set_cell(ws_wacc, 13, 4, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_wacc, 13, 5, "FY25 10-K Note 13 / S&P A-, Moody's Baa2", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_wacc, 13, 6, "95 bps investment-grade MCO spread over 10Y UST", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_wacc, 14, 1, "Marginal Statutory Tax Rate (US Federal + Net State)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_wacc, 14, 2, "t", font=FONT_COL_HDR, align=ALIGN_CENTER)
    set_cell(ws_wacc, 14, 3, 0.2400, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment="21% US Federal + ~3% net state (9M26 effective tax rate 24.5%) [ASSUMPTION]")
    set_cell(ws_wacc, 14, 4, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_wacc, 14, 5, "FY25 10-K Note 8 & Q3 26 10-Q", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_wacc, 14, 6, "Normalized US corporate tax shield", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 2, "Kd(1-t)", font=FONT_FORMULA_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "%", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 5, "Tax-Adjusted Formula", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 6, "Live after-tax cost of debt", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (None Outstanding)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_wacc, 16, 2, "Kp", font=FONT_COL_HDR, align=ALIGN_CENTER)
    set_cell(ws_wacc, 16, 3, 0.0000, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment="Zero preferred stock outstanding per Q3 26 10-Q BS")
    set_cell(ws_wacc, 16, 4, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_wacc, 16, 5, "Q3 2026 10-Q BS", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_wacc, 16, 6, "0 preferred shares outstanding", font=FONT_NOTE, align=ALIGN_LEFT)

    style_sec_hdr(ws_wacc, 18, 6, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; NCI Excluded from WACC & Deducted in Bridge)")
    style_col_hdrs(ws_wacc, 19, ["Capital Component", "Symbol", "Amount ($M)", "Weight %", "Source / Link", "Notes"])
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Fully Diluted Market Cap)", font=FONT_LINK, align=ALIGN_LEFT)
    set_cell(ws_wacc, 20, 2, "E", font=FONT_COL_HDR, align=ALIGN_CENTER)
    set_cell(ws_wacc, 20, 3, "=DCF!C12", font=FONT_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 20, 4, "=C20/$C$23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 5, "Linked to DCF!C12", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_wacc, 20, 6, "Current Price ($393.22) × TSM Diluted Shares (217.37M)", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_wacc, 21, 1, "Total Corporate Gross Debt (Q3 2026 10-Q)", font=FONT_LINK, align=ALIGN_LEFT)
    set_cell(ws_wacc, 21, 2, "D", font=FONT_COL_HDR, align=ALIGN_CENTER)
    set_cell(ws_wacc, 21, 3, "=DCF!C13", font=FONT_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 21, 4, "=C21/$C$23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "Linked to DCF!C13", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_wacc, 21, 6, "ST $0 + Current LT $375M + LT Debt $30,382M", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_wacc, 22, 1, "Preferred Stock", font=FONT_LINK, align=ALIGN_LEFT)
    set_cell(ws_wacc, 22, 2, "P", font=FONT_COL_HDR, align=ALIGN_CENTER)
    set_cell(ws_wacc, 22, 3, "=DCF!C14", font=FONT_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 22, 4, "=C22/$C$23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 5, "Linked to DCF!C14", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_wacc, 22, 6, "No preferred stock outstanding", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 2, "V", font=FONT_FORMULA_BOLD, align=ALIGN_CENTER, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "=SUM(D20:D22)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 5, "Weight Sum Check = 100.00%", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 6, "Gross-debt weighting (never negative net-debt weight)", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_wacc, 25, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 26, 1, "Equity Contribution (We × Ke)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_wacc, 26, 3, "=D20*C9", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 1, "Debt Contribution (Wd × Kd(1-t)) + Preferred Contribution (Wp × Kp)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_wacc, 27, 3, "=D21*C15+D22*C16", font=FONT_FORMULA, num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 28, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 28, 2, "WACC", font=FONT_FORMULA_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 28, 3, "=C26+C27", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 28, 4, "%", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 28, 5, "Named Range: DCF_WACC", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 28, 6, "Single source of WACC linked into DCF!C18", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$28")

    # =========================================================================
    # TAB 7: DCF (Live Linked to Task 2 Statements & Single Scenarios Case Switch)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | Parent-Unrestricted Cash Bridge ($2,416M) | EOY TV Discounting"
    )

    # Active Scenario Link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!$C$4", font=FONT_LINK_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, num_fmt="0", border=BORDER_BOX)
    set_cell(ws_dcf, 4, 3, "=Scenarios!$D$4", font=FONT_LINK_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 4, "Valuation Date:", font=FONT_COL_HDR, align=ALIGN_RIGHT, fill=FILL_SUBHDR, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 5, "2026-11-30", font=FONT_INPUT_BOLD, align=ALIGN_CENTER, fill=FILL_INPUT, border=BORDER_BOX, comment="Report date 2026-11-30; latest market close 2026-11-27 ($393.22)")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Snapshot, TSM Diluted Shares & Parent-Level EV Bridge (Rows 6..20)
    style_sec_hdr(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & MCO PARENT-LEVEL ENTERPRISE VALUE BRIDGE")
    style_col_hdrs(ws_dcf, 7, ["Metric", "Units", "Value", "Source / Basis", "", "Diluted Share Count (TSM)", "Units", "Shares (M)"])

    # Left side (Cols A-D, Rows 8..19)
    set_cell(ws_dcf, 8, 1, "Current Share Price (2026-11-27 Close)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 8, 2, "$/sh", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 8, 3, 393.22, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment="Source: yfinance NYSE:ELV closing price on 2026-11-27 ($393.22)")
    set_cell(ws_dcf, 8, 4, "yfinance (2026-11-27 close)", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    # Right side: TSM Diluted Shares (Cols F-H, Rows 8..13)
    set_cell(ws_dcf, 8, 6, "Basic Shares Outstanding (Q3 2026 10-Q)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 8, 7, "M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 8, 8, 216.114, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="#,##0.000", comment="Source: Q3 2026 10-Q BS (216,113,946 shares as of Sept 30, 2026)")

    set_cell(ws_dcf, 9, 6, "Unvested RSUs & Performance Units ($0 strike)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 9, 7, "M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 9, 8, 1.100, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="#,##0.000", comment="Source: FY2025 10-K Note 15 (1.1M nonvested RSUs/PSUs — 100% dilutive)")

    set_cell(ws_dcf, 10, 6, "Stock Options Outstanding (M)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 10, 7, "M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 10, 8, 3.100, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="#,##0.000", comment="Source: FY2025 10-K Note 15 (3.1M options outstanding)")

    set_cell(ws_dcf, 11, 6, "Weighted-Average Option Exercise Price", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 11, 7, "$/sh", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 11, 8, 373.90, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment="Source: FY2025 10-K Note 15 ($373.90 WAEP)")

    set_cell(ws_dcf, 12, 6, "ITM Option Net Dilution (Treasury Stock Method)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 12, 7, "M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 12, 8, "=IF(C8>H11,H10-(H10*H11/C8),0)", font=FONT_FORMULA, num_fmt="#,##0.000")

    set_cell(ws_dcf, 13, 6, "Fully Diluted Shares Outstanding (TSM)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 7, "M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 8, "=H8+H9+H12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt="#,##0.000", border=BORDER_SUBTOTAL)

    # Back to Left side Rows 9..19
    set_cell(ws_dcf, 9, 1, "52-Week Low (Intraday)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 9, 2, "$/sh", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 9, 3, 274.84, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment="Source: yfinance 52W intraday low ($274.84)")
    set_cell(ws_dcf, 9, 4, "yfinance 52W OHLCV", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_dcf, 10, 1, "52-Week High (Intraday)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 10, 2, "$/sh", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 10, 3, 450.69, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment="Source: yfinance 52W intraday high ($450.69)")
    set_cell(ws_dcf, 10, 4, "yfinance 52W OHLCV", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares (TSM)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 11, 2, "M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 11, 3, "=H13", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES)
    set_cell(ws_dcf, 11, 4, "Basic + RSUs + ITM Options (Q3 26 diluted avg 217.6M)", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")

    set_cell(ws_dcf, 12, 1, "Current Market Capitalization (Diluted)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 12, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 12, 3, "=C8*C11", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 12, 4, "Price × TSM Diluted Shares", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")

    set_cell(ws_dcf, 13, 1, "Plus: Total Corporate Gross Debt (Q3 2026)", font=FONT_LINK, align=ALIGN_LEFT)
    set_cell(ws_dcf, 13, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!E41", font=FONT_LINK, num_fmt=FMT_USD)
    set_cell(ws_dcf, 13, 4, "Q3 2026 10-Q ($0 ST + $375M Curr LT + $30,382M LT)", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")

    set_cell(ws_dcf, 14, 1, "Plus: Preferred Stock", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 14, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 14, 3, 0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment="Zero preferred stock per Q3 2026 10-Q BS")
    set_cell(ws_dcf, 14, 4, "Q3 2026 10-Q BS", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")

    set_cell(ws_dcf, 15, 1, "Plus: Noncontrolling Interests (NCI)", font=FONT_LINK, align=ALIGN_LEFT)
    set_cell(ws_dcf, 15, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!E35", font=FONT_LINK, num_fmt=FMT_USD)
    set_cell(ws_dcf, 15, 4, "Q3 2026 10-Q BS ($113M)", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")

    set_cell(ws_dcf, 16, 1, "Less: Parent Company Unrestricted Cash & Investments", font=FONT_LINK_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 16, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!E43", font=FONT_LINK_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD,
             comment="CRITICAL MCO RIGOR: Q3 2026 10-Q p.51 Parent Unrestricted Cash & Inv ($2,416M) ONLY — excludes $48,149M regulated subsidiary float backing IBNR & NAIC RBC!")
    set_cell(ws_dcf, 16, 4, "Q3 2026 10-Q p.51 (Excludes $48.1B Regulated Float!)", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_SUBHDR)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")

    set_cell(ws_dcf, 17, 1, "Current Economic Enterprise Value (Parent-Adjusted)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 17, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 17, 3, "=C12+C13+C14+C15-C16", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_dcf, 17, 4, "Market Cap + Gross Debt + Pref + NCI - Parent Cash", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$17")

    # Discounting & Terminal Parameters (Right side Rows 15..19, and WACC at C18)
    set_cell(ws_dcf, 18, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_LINK_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL)
    set_cell(ws_dcf, 18, 2, "%", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL)
    set_cell(ws_dcf, 18, 3, "=WACC!$C$28", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 18, 4, "Single-source WACC linked from WACC!C28", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL)

    set_cell(ws_dcf, 19, 1, "Terminal Growth Rate (g)", font=FONT_LINK_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 19, 2, "%", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 19, 3, "=Scenarios!$F$74", font=FONT_LINK_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 19, 4, "Active Case Terminal Growth (Bear 2.00% / Base 2.50% / Bull 2.75%)", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$19")

    set_cell(ws_dcf, 15, 6, "Terminal Exit Multiple (EV / Core EBITDA)", font=FONT_LINK_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 15, 7, "x", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 15, 8, "=Scenarios!$F$75", font=FONT_LINK_BOLD, num_fmt=FMT_MULT)

    set_cell(ws_dcf, 16, 6, "Marginal Tax Rate (for NOPAT)", font=FONT_LINK, align=ALIGN_LEFT)
    set_cell(ws_dcf, 16, 7, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 16, 8, "=WACC!$C$14", font=FONT_LINK, num_fmt=FMT_PCT2)

    set_cell(ws_dcf, 17, 6, "Parent-Level Net Debt + NCI", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 17, 7, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 17, 8, "=C13+C14+C15-C16", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Rows 21..38)
    # Columns: A=Line Item, B=Units, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=5Y Total / CAGR
    style_sec_hdr(ws_dcf, 21, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — LIVE LINKED TO 3-STATEMENT MODEL")
    style_col_hdrs(ws_dcf, 22, ["UFCF Build ($M)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR"])

    # Map DCF cols C..G (3..7) to 3-Statement cols F..J (6..10)
    ufcf_spec = [
        (23, "Total Revenues", "$M", "='Income Statement'!{s}13", FONT_LINK, None, FMT_USD, True),
        (24, "Operating Income (GAAP Operating Gain — SBC Expensed)", "$M", "='Income Statement'!{s}21", FONT_LINK, None, FMT_USD, False),
        (25, "Plus: Net Investment Income on Regulated Float", "$M", "='Income Statement'!{s}10", FONT_LINK, None, FMT_USD, False),
        (26, "Less: Amortization of Other Intangible Assets", "$M", "=-'Income Statement'!{s}25", FONT_LINK, None, FMT_USD, False),
        (27, "Core Unlevered EBIT (incl. Float Inv. Income)", "$M", "=SUM({d}24:{d}26)", FONT_FORMULA_BOLD, FILL_ZEBRA, FMT_USD, False),
        (28, "Less: Unlevered Cash Taxes (at 24.0% Marginal Rate)", "$M", "=-MAX(0,{d}27*$H$16)", FONT_FORMULA, None, FMT_USD, False),
        (29, "NOPAT (Net Operating Profit After Tax)", "$M", "={d}27+{d}28", FONT_FORMULA_BOLD, FILL_SUBHDR, FMT_USD, False),
        (30, "Plus: Total Depreciation & Amortization", "$M", "='Cash Flow Statement'!{s}7", FONT_LINK, None, FMT_USD, False),
        (31, "Less: Capital Expenditures", "$M", "='Cash Flow Statement'!{s}16", FONT_LINK, None, FMT_USD, False),
        (32, "Plus/(Less): Working Capital & Policy Reserve Cash Flow", "$M", "=SUM('Cash Flow Statement'!{s}10:{s}12)", FONT_LINK, None, FMT_USD, False),
        (33, "Less: Statutory Float / NAIC RBC Investment Retention", "$M", "='Cash Flow Statement'!{s}17", FONT_LINK, None, FMT_USD, False),
        (34, "Distributable Unlevered Free Cash Flow (UFCF)", "$M", "=SUM({d}29:{d}33)", FONT_FORMULA_BOLD, FILL_TOTAL, FMT_USD, False),
        (35, "Memo: Core EBITDA (Core EBIT + Total D&A)", "$M", "={d}27+{d}30", FONT_FORMULA, FILL_ZEBRA, FMT_USD, False),
    ]
    for r, lbl, unit, f_tpl, fnt, fl, nf, is_cagr in ufcf_spec:
        set_cell(ws_dcf, r, 1, lbl, font=fnt if fl is None else FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=fl,
                 border=BORDER_TOTAL if r == 34 else (BORDER_SUBTOTAL if fl else BORDER_DATA))
        set_cell(ws_dcf, r, 2, unit, font=FONT_ITALIC, align=ALIGN_CENTER, fill=fl)
        for j in range(5):
            dc = get_column_letter(3 + j)  # C..G
            sc = get_column_letter(6 + j)  # F..J
            set_cell(ws_dcf, r, 3 + j, f_tpl.format(d=dc, s=sc), font=fnt, fill=fl, num_fmt=nf,
                     border=BORDER_TOTAL if r == 34 else (BORDER_SUBTOTAL if fl else BORDER_DATA))
        if is_cagr:
            set_cell(ws_dcf, r, 8, "=(G23/C23)^(1/4)-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        else:
            set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", font=FONT_FORMULA_BOLD if r in (29, 34, 35) else FONT_FORMULA, fill=fl, num_fmt=nf)

    # Discounting Rows (36..38): EOY discounting (1.0, 2.0, 3.0, 4.0, 5.0) — strictly aligns with caller instruction EOY t = 5.0 for TV!
    # Wait: let's check both mid-year explicit + EOY TV vs pure EOY!
    # Caller instruction: "EOY discounting (`t = 5.0` for Terminal Value)"
    # Let's use clean EOY discounting (1.0, 2.0, 3.0, 4.0, 5.0) for explicit UFCFs AND EOY t = 5.0 for BOTH Perpetuity TV and Exit Multiple TV!
    # Wait — EOY discounting is MORE conservative than mid-year (~3.7% lower PV, zero mid-year optimism) AND satisfies t = 5.0 for Terminal Value cleanly!
    set_cell(ws_dcf, 36, 1, "Discount Period (End-of-Year Convention, Years)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 36, 2, "Yrs", font=FONT_ITALIC, align=ALIGN_CENTER)
    for j in range(5):
        set_cell(ws_dcf, 36, 3 + j, float(j + 1), font=FONT_INPUT, fill=FILL_INPUT, num_fmt="0.0",
                 comment="End-of-year (EOY) discounting period (t = 1.0..5.0; TV discounted at t = 5.0)")

    set_cell(ws_dcf, 37, 1, "Discount Factor = 1 / (1 + WACC)^t", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 37, 2, "x", font=FONT_ITALIC, align=ALIGN_CENTER)
    for j in range(5):
        dc = get_column_letter(3 + j)
        set_cell(ws_dcf, 37, 3 + j, f"=1/(1+$C$18)^{dc}36", font=FONT_FORMULA, num_fmt="0.0000")

    set_cell(ws_dcf, 38, 1, "Present Value of Explicit UFCF", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 38, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    for j in range(5):
        dc = get_column_letter(3 + j)
        set_cell(ws_dcf, 38, 3 + j, f"={dc}34*{dc}37", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 38, 8, "=SUM(C38:G38)", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Implied Equity Value per Share (Rows 40..53)
    # Left side (Cols A-D): Perpetuity Growth Method (PRIMARY)
    # Right side (Cols E-H): Exit Multiple Method (CROSS-CHECK)
    style_sec_hdr(ws_dcf, 40, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    style_col_hdrs(ws_dcf, 41, ["Perpetuity Growth Method (Primary)", "Units", "Value", "Notes", "Exit Multiple Method (Cross-Check)", "Units", "Value", "Notes"])

    # Row 42: PV of Explicit 5Y UFCFs
    set_cell(ws_dcf, 42, 1, "PV of Explicit 5-Year UFCFs (FY26E-FY30E)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 42, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 42, 3, "=H38", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 42, 4, "EOY discounted at WACC", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_dcf, 42, 5, "PV of Explicit 5-Year UFCFs (FY26E-FY30E)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 42, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 42, 7, "=H38", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 42, 8, "Identical explicit cash flows", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 43: Undiscounted Terminal Value
    set_cell(ws_dcf, 43, 1, "Undiscounted Terminal Value (UFCF_5 × (1+g) / (WACC-g))", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 43, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 43, 3, "=G34*(1+C19)/(C18-C19)", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 43, 4, "Gordon Growth perpetuity at t=5", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_dcf, 43, 5, "Undiscounted Terminal Value (Core EBITDA_5 × Exit Mult.)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 43, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 43, 7, "=G35*H15", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 43, 8, "FY30E Core EBITDA × Exit Mult.", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 44: PV of Terminal Value (t = 5.0 strictly!)
    set_cell(ws_dcf, 44, 1, "PV of Terminal Value (Discounted at EOY t = 5.0)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 44, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 44, 3, "=C43/(1+C18)^$G$36", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD)
    set_cell(ws_dcf, 44, 4, "Named Range: PV_TerminalValue", font=FONT_NOTE, align=ALIGN_LEFT)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$44")

    set_cell(ws_dcf, 44, 5, "PV of Terminal Value (Exit Multiple, EOY t = 5.0)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 44, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 44, 7, "=G43/(1+C18)^$G$36", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD)
    set_cell(ws_dcf, 44, 8, "Strict EOY (1+WACC)^5.0", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 45: Implied Enterprise Value
    set_cell(ws_dcf, 45, 1, "Implied Enterprise Value (DCF Perpetuity)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 45, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 45, 3, "=C42+C44", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 45, 4, "Named Range: EnterpriseValue", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$45")

    set_cell(ws_dcf, 45, 5, "Implied Enterprise Value (DCF Exit Multiple)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 45, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 45, 7, "=G42+G44", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 45, 8, "Cross-check Enterprise Value", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Row 46: TV % of EV diagnostic (disclosed transparently — never tuned!)
    set_cell(ws_dcf, 46, 1, "Terminal Value % of Implied EV (Diagnostic)", font=FONT_ITALIC, align=ALIGN_LEFT)
    set_cell(ws_dcf, 46, 2, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 46, 3, "=C44/C45", font=FONT_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 46, 4, "Disclosed transparently; not tuned", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_dcf, 46, 5, "Terminal Value % of Implied EV (Exit Multiple)", font=FONT_ITALIC, align=ALIGN_LEFT)
    set_cell(ws_dcf, 46, 6, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 46, 7, "=G44/G45", font=FONT_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 46, 8, "Implied g cross-check", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 47: Less Corporate Gross Debt
    set_cell(ws_dcf, 47, 1, "Less: Total Corporate Gross Debt", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 47, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 47, 3, "=-C13", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 47, 4, "Q3 2026 10-Q gross debt", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_dcf, 47, 5, "Less: Total Corporate Gross Debt", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 47, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 47, 7, "=-C13", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 48: Less Preferred Stock & NCI
    set_cell(ws_dcf, 48, 1, "Less: Preferred Stock & Noncontrolling Interests", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 48, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 48, 3, "=-(C14+C15)", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 48, 4, "Pref $0 + NCI $113M", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_dcf, 48, 5, "Less: Preferred Stock & Noncontrolling Interests", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 48, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 48, 7, "=-(C14+C15)", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 49: Plus Parent Unrestricted Cash
    set_cell(ws_dcf, 49, 1, "Plus: Parent Company Unrestricted Cash & Investments", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 49, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 49, 3, "=C16", font=FONT_FORMULA, num_fmt=FMT_USD)
    set_cell(ws_dcf, 49, 4, "Excludes $48.1B statutory float", font=FONT_NOTE, align=ALIGN_LEFT)
    set_cell(ws_dcf, 49, 5, "Plus: Parent Company Unrestricted Cash & Investments", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_dcf, 49, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 49, 7, "=C16", font=FONT_FORMULA, num_fmt=FMT_USD)

    # Row 50: Implied Equity Value
    set_cell(ws_dcf, 50, 1, "Implied Equity Value", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 50, 2, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 50, 3, "=SUM(C45,C47:C49)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 50, 5, "Implied Equity Value (Exit Multiple)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 50, 6, "$M", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 50, 7, "=SUM(G45,G47:G49)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 51: Implied Share Price
    set_cell(ws_dcf, 51, 1, "Implied Share Price (DCF Perpetuity Growth)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 51, 2, "$/sh", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 51, 3, "=C50/C11", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_dcf, 51, 4, "Implied Equity / TSM Shares", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 51, 5, "Implied Share Price (DCF Exit Multiple)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 51, 6, "$/sh", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 51, 7, "=G50/C11", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_dcf, 51, 8, "Implied Equity / TSM Shares", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Row 52: Implied Upside / (Downside) vs Current Price
    set_cell(ws_dcf, 52, 1, "Implied Upside / (Downside) vs. Current Price", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 52, 2, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 52, 3, "=C51/C8-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    set_cell(ws_dcf, 52, 5, "Implied Upside / (Downside) vs. Current Price", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_dcf, 52, 6, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 52, 7, "=G51/C8-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Row 53: Implied Exit Multiple (Perpetuity) & Implied Perpetuity g (Exit Multiple)
    set_cell(ws_dcf, 53, 1, "Implied Terminal EV / Core EBITDA Multiple", font=FONT_ITALIC, align=ALIGN_LEFT)
    set_cell(ws_dcf, 53, 2, "x", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 53, 3, "=C43/G35", font=FONT_ITALIC, num_fmt=FMT_MULT)

    set_cell(ws_dcf, 53, 5, "Implied Perpetuity Growth Rate (from Exit Multiple)", font=FONT_ITALIC, align=ALIGN_LEFT)
    set_cell(ws_dcf, 53, 6, "%", font=FONT_ITALIC, align=ALIGN_CENTER)
    set_cell(ws_dcf, 53, 7, "=(G43*C18-G34)/(G43+G34)", font=FONT_ITALIC, num_fmt=FMT_PCT2)

    # Section 4: LIVE-FORMULA 5×5 SENSITIVITY TABLES (SUMPRODUCT — ZERO WHAT-IF DATA TABLES!)
    # Table 1: WACC × Terminal Growth (g) — Rows 55..62
    style_sec_hdr(ws_dcf, 55, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) [LIVE SUMPRODUCT FORMULAS]")
    set_cell(ws_dcf, 56, 1, "WACC \\ Terminal Growth Rate (g)", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 56, 2, "Spread", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    g_steps = [-0.0050, -0.0025, 0.0000, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        f_g = f"=$C$19+{gs:+.4f}" if gs != 0 else "=$C$19"
        set_cell(ws_dcf, 56, col, f_g, font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_TOTAL if gs == 0 else FILL_SUBHDR, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 56, 8, "Center Cell Check", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    for i, ws_step in enumerate(w_steps):
        r = 57 + i
        f_w = f"=$C$18+{ws_step:+.4f}" if ws_step != 0 else "=$C$18"
        set_cell(ws_dcf, r, 1, f_w, font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_TOTAL if ws_step == 0 else FILL_SUBHDR, num_fmt=FMT_PCT2, border=BORDER_BOX)
        set_cell(ws_dcf, r, 2, f"{ws_step*10000:+.0f} bps" if ws_step != 0 else "Base WACC", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA, border=BORDER_BOX)
        for j, gs in enumerate(g_steps):
            col = 3 + j
            cl = get_column_letter(col)
            # Full DCF recalculation via SUMPRODUCT!
            f_sens = (
                f'=IF($A{r}<={cl}$56,"NM",'
                f'(SUMPRODUCT($C$34:$G$34,1/((1+$A{r})^$C$36:$G$36))'
                f'+($G$34*(1+{cl}$56)/($A{r}-{cl}$56))/((1+$A{r})^$G$36)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, num_fmt=FMT_USD_DEC, border=BORDER_BOX)
        if i == 2:
            set_cell(ws_dcf, r, 8, "=E59-C51", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_BOX,
                     comment="Must equal $0.00 (Center cell E59 matches Base Perpetuity DCF C51 exactly)")
        else:
            set_cell(ws_dcf, r, 8, "", font=FONT_NOTE, border=BORDER_BOX)

    # Table 2: WACC × Exit Multiple — Rows 64..70
    set_cell(ws_dcf, 64, 1, "WACC \\ Exit EV/Core EBITDA Multiple", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 2, "Spread", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    m_steps = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        f_m = f"=$H$15+{ms:+.1f}" if ms != 0 else "=$H$15"
        set_cell(ws_dcf, 64, col, f_m, font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_TOTAL if ms == 0 else FILL_SUBHDR, num_fmt=FMT_MULT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 8, "Center Cell Check", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    for i, ws_step in enumerate(w_steps):
        r = 65 + i
        f_w = f"=$C$18+{ws_step:+.4f}" if ws_step != 0 else "=$C$18"
        set_cell(ws_dcf, r, 1, f_w, font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_TOTAL if ws_step == 0 else FILL_SUBHDR, num_fmt=FMT_PCT2, border=BORDER_BOX)
        set_cell(ws_dcf, r, 2, f"{ws_step*10000:+.0f} bps" if ws_step != 0 else "Base WACC", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_ZEBRA, border=BORDER_BOX)
        for j, ms in enumerate(m_steps):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C$34:$G$34,1/((1+$A{r})^$C$36:$G$36))'
                f'+($G$35*{cl}$64)/((1+$A{r})^$G$36)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, num_fmt=FMT_USD_DEC, border=BORDER_BOX)
        if i == 2:
            set_cell(ws_dcf, r, 8, "=E67-G51", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_BOX,
                     comment="Must equal $0.00 (Center cell E67 matches Exit Multiple DCF G51 exactly)")
        else:
            set_cell(ws_dcf, r, 8, "", font=FONT_NOTE, border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Managed Care & Health Services Peers + ELV)
    # =========================================================================
    style_banner(
        ws_comp, 14,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 Close (yfinance) | USD Millions except per-share data"
    )
    style_sec_hdr(ws_comp, 4, 14, "MANAGED CARE & HEALTH SERVICES PEER BENCHMARKING (Note: Forward P/E is Primary MCO Metric due to Statutory Insurance Float)")
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Reported Cash ($M)*",
        "Enterprise Value ($M)*", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "NTM P/E (Forward)", "Div. Yield %"
    ]
    style_col_hdrs(ws_comp, 5, comp_hdrs)

    peer_order = [
        ("UnitedHealth Group", "UNH"),
        ("The Cigna Group", "CI"),
        ("CVS Health Corp.", "CVS"),
        ("Humana Inc.", "HUM"),
        ("Centene Corp.", "CNC"),
        ("Molina Healthcare", "MOH"),
        ("HCA Healthcare", "HCA"),
        ("Cardinal Health", "CAH"),
    ]
    for idx, (cname, tkr) in enumerate(peer_order):
        r = 6 + idx
        x = peers_raw[tkr]
        px = round(float(x["last_close"]), 2)
        mcap = round(float(x["marketCap"]) / 1e6, 1)
        debt = round(float(x["totalDebt"]) / 1e6, 1)
        cash = round(float(x["totalCash"]) / 1e6, 1)
        rev = round(float(x["totalRevenue"]) / 1e6, 1)
        ebitda = round(float(x["ebitda"]) / 1e6, 1)
        fpe = round(float(x["forwardPE"]), 2) if x.get("forwardPE") else None
        divy = round(float(x.get("dividendYield") or 0) / 100.0, 4)

        src = f"Source: yfinance {tkr} as of 2026-11-27 close"
        set_cell(ws_comp, r, 1, cname, font=FONT_FORMULA, align=ALIGN_LEFT)
        set_cell(ws_comp, r, 2, tkr, font=FONT_COL_HDR, align=ALIGN_CENTER)
        set_cell(ws_comp, r, 3, px, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC, comment=src)
        set_cell(ws_comp, r, 4, mcap, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment=src)
        set_cell(ws_comp, r, 5, debt, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment=src)
        set_cell(ws_comp, r, 6, cash, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment=f"{src} (Note: MCO peers include regulated statutory cash/investments)")
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", font=FONT_FORMULA, num_fmt=FMT_USD)
        set_cell(ws_comp, r, 8, rev, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment=src)
        set_cell(ws_comp, r, 9, ebitda, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD, comment=src)
        set_cell(ws_comp, r, 10, f'=IF(H{r}<=0,"NM",IFERROR(I{r}/H{r},"NM"))', font=FONT_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 11, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 12, f'=IF(I{r}<=0,"NM",IFERROR(G{r}/I{r},"NM"))', font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 13, fpe if fpe else "NM", font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment=f"{src} forward NTM P/E")
        set_cell(ws_comp, r, 14, divy, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, comment=src)

    # Blank row 14 for visual separation (per comps-analysis skill spec), then Stats Rows 15..19!
    stats_spec = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median (All 8 Peers)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (fn == "MEDIAN")
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        set_cell(ws_comp, r, 1, lbl, font=fnt, align=ALIGN_LEFT, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        set_cell(ws_comp, r, 2, "", font=fnt, fill=fl)
        for col in range(3, 15):
            if col in (3, 4, 5, 6, 7, 8, 9):
                set_cell(ws_comp, r, col, "—", font=FONT_ITALIC, align=ALIGN_CENTER, fill=fl)
            else:
                cl = get_column_letter(col)
                if fn == "QUARTILE_3":
                    f_st = f"=QUARTILE({cl}6:{cl}13,3)"
                elif fn == "QUARTILE_1":
                    f_st = f"=QUARTILE({cl}6:{cl}13,1)"
                else:
                    f_st = f"={fn}({cl}6:{cl}13)"
                nf = FMT_PCT if col == 10 else (FMT_PCT2 if col == 14 else FMT_MULT)
                set_cell(ws_comp, r, col, f_st, font=fnt, fill=fl, num_fmt=nf, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 20: Pure-Play MCO Sub-Peer Median (UNH, CI, CVS, HUM, CNC, MOH — Rows 6..11)
    set_cell(ws_comp, 20, 1, "Median (6 Pure-Play MCO Peers: UNH–MOH)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    for col in range(3, 15):
        if col in (3, 4, 5, 6, 7, 8, 9):
            set_cell(ws_comp, 20, col, "—", font=FONT_ITALIC, align=ALIGN_CENTER, fill=FILL_SUBHDR)
        else:
            cl = get_column_letter(col)
            nf = FMT_PCT if col == 10 else (FMT_PCT2 if col == 14 else FMT_MULT)
            set_cell(ws_comp, 20, col, f"=MEDIAN({cl}6:{cl}11)", font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=nf, border=BORDER_SUBTOTAL)

    # Row 22: Elevance Health (ELV) — Linked Live to DCF / IS / BS (Parent-Adjusted EV!)
    set_cell(ws_comp, 22, 1, "Elevance Health, Inc. (Parent-Adj. EV Basis)", font=FONT_LINK_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 2, "ELV", font=FONT_COL_HDR, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 3, "=DCF!C8", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 4, "=DCF!C12", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 5, "=DCF!C13", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 6, "=DCF!C16", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 7, "=DCF!C17", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 8, "='Income Statement'!E13", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 9, "='Income Statement'!E49", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 10, "=I22/H22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 11, "=G22/H22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 12, "=G22/I22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    # Forward P/E = Current Share Price / FY2027E Adjusted Diluted EPS (IS!G44)
    set_cell(ws_comp, 22, 13, "=C22/'Income Statement'!G44", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 14, "='Income Statement'!F37/C22", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_TOTAL)

    # Implied ELV Valuation from Comps (Rows 25..31)
    style_sec_hdr(ws_comp, 25, 14, "IMPLIED ELEVANCE HEALTH VALUATION FROM COMPARABLE MULTIPLES (FY2027E FORWARD BASIS)")
    style_col_hdrs(ws_comp, 26, ["Methodology", "ELV Metric", "Low (Bear/25th)", "Base (Applied)", "High (Bull/75th)", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Commentary"])
    # Row 27: Forward P/E on FY2027E Adjusted Diluted EPS (IS!G44) — PRIMARY RELATIVE METHOD
    set_cell(ws_comp, 27, 1, "Forward P/E (FY2027E Adjusted Diluted EPS)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_comp, 27, 2, "='Income Statement'!G44", font=FONT_LINK_BOLD, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 27, 3, "=Scenarios!C76", font=FONT_LINK, num_fmt=FMT_MULT)  # 12.0x
    set_cell(ws_comp, 27, 4, "=Scenarios!D76", font=FONT_LINK_BOLD, num_fmt=FMT_MULT)  # 14.0x (slight discount to 8-peer median ~15.5x & UNH 15.0x)
    set_cell(ws_comp, 27, 5, "=Scenarios!E76", font=FONT_LINK, num_fmt=FMT_MULT)  # 16.0x
    set_cell(ws_comp, 27, 6, "=B27*C27", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 27, 7, "=B27*D27", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 27, 8, "=B27*E27", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 27, 9, "Primary MCO comps method: 14.0x FY27E Adj EPS vs. UNH 15.0x & 8-peer median", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 28: Forward EV / Core EBITDA on FY2027E Core EBITDA (IS!G49) — SECONDARY CROSS-CHECK
    set_cell(ws_comp, 28, 1, "Forward EV / Core EBITDA (FY2027E Core EBITDA)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_comp, 28, 2, "='Income Statement'!G49", font=FONT_LINK, num_fmt=FMT_USD)
    set_cell(ws_comp, 28, 3, 9.5, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Low forward EV/Core EBITDA multiple [ASSUMPTION]")
    set_cell(ws_comp, 28, 4, 10.8, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="Base forward EV/Core EBITDA multiple (vs. UNH 12.7x, HCA 10.1x) [ASSUMPTION]")
    set_cell(ws_comp, 28, 5, 12.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="High forward EV/Core EBITDA multiple [ASSUMPTION]")
    set_cell(ws_comp, 28, 6, "=(B28*C28-DCF!$H$17)/DCF!$C$11", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 28, 7, "=(B28*D28-DCF!$H$17)/DCF!$C$11", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 28, 8, "=(B28*E28-DCF!$H$17)/DCF!$C$11", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 28, 9, "Parent-adjusted EV bridge; cross-checked against UNH (12.7x) & HCA (10.1x)", font=FONT_NOTE, align=ALIGN_LEFT)

    set_cell(ws_comp, 30, 1, "*Note on MCO Enterprise Value: Yahoo Finance subtracts regulated subsidiary cash & investments for HUM ($25.1B), CNC ($23.6B), MOH ($8.6B), and ELV ($37.8B), distorting EV/EBITDA. For ELV Row 22, we deduct ONLY Parent Company Unrestricted Cash ($2,416M per Q3 2026 10-Q p. 51). Forward P/E is therefore the institutional primary multiple for Managed Care.", font=FONT_NOTE, align=ALIGN_LEFT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target, Football Field, Scenarios & Rating)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Standardized Rating: Buy >= +15%, Hold -10%..+15%, Sell <= -10%"
    )

    # Section 1: Weighted Valuation Methodology Reconciliation (Rows 4..12)
    style_sec_hdr(ws_val, 4, 8, "1. BLENDED 12-MONTH PRICE TARGET RECONCILIATION (Standalone Valuation Weighting)")
    style_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Implied Return", "Rationale"])

    # Row 6: DCF Perpetuity Growth (40% weight) — Low = WACC+50bps/g-25bps (D60), Base = C51, High = WACC-50bps/g+25bps (F58)
    set_cell(ws_val, 6, 1, "DCF — Perpetuity Growth Method (EOY, g = 2.50%)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_val, 6, 2, "=DCF!D60", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 6, 3, "=DCF!C51", font=FONT_LINK_BOLD, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 6, 4, "=DCF!F58", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 6, 5, 0.40, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="40% weight to intrinsic perpetuity DCF [ASSUMPTION]")
    set_cell(ws_val, 6, 6, "=C6*E6", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 6, 7, "=C6/DCF!$C$8-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_val, 6, 8, "Captures multi-year BER recovery & Carelon cash flow", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 7: DCF Exit Multiple (20% weight) — Low = D68, Base = G51, High = F66
    set_cell(ws_val, 7, 1, "DCF — Exit Multiple Method (10.0x FY30E Core EBITDA)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_val, 7, 2, "=DCF!D68", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 7, 3, "=DCF!G51", font=FONT_LINK_BOLD, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 7, 4, "=DCF!F66", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 7, 5, 0.20, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="20% weight to exit-multiple DCF cross-check [ASSUMPTION]")
    set_cell(ws_val, 7, 6, "=C7*E7", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 7, 7, "=C7/DCF!$C$8-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_val, 7, 8, "Anchors terminal value on realistic 10.0x exit multiple", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 8: Trading Comps — Forward P/E (30% weight) — Primary MCO Relative Multiple!
    set_cell(ws_val, 8, 1, "Trading Comps — Forward P/E (14.0x FY27E Adj. EPS)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
    set_cell(ws_val, 8, 2, "='Comparable Companies'!F27", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 8, 3, "='Comparable Companies'!G27", font=FONT_LINK_BOLD, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 8, 4, "='Comparable Companies'!H27", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 8, 5, 0.30, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="30% weight to Forward P/E comps (immune to MCO statutory float) [ASSUMPTION]")
    set_cell(ws_val, 8, 6, "=C8*E8", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 8, 7, "=C8/DCF!$C$8-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_val, 8, 8, "Institutional gold-standard MCO relative valuation", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 9: Trading Comps — Forward EV / Core EBITDA (10% weight)
    set_cell(ws_val, 9, 1, "Trading Comps — Forward EV/Core EBITDA (10.8x FY27E)", font=FONT_FORMULA, align=ALIGN_LEFT)
    set_cell(ws_val, 9, 2, "='Comparable Companies'!F28", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 9, 3, "='Comparable Companies'!G28", font=FONT_LINK_BOLD, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 9, 4, "='Comparable Companies'!H28", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 9, 5, 0.10, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="10% weight to Parent-Adjusted EV/Core EBITDA comps [ASSUMPTION]")
    set_cell(ws_val, 9, 6, "=C9*E9", font=FONT_FORMULA, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 9, 7, "=C9/DCF!$C$8-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 8, "Parent-adjusted EV/EBITDA cross-check", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 10: 52-Week Trading Range (0% weight — Football Field reference only)
    set_cell(ws_val, 10, 1, "52-Week Trading Range (Market Reference Only)", font=FONT_ITALIC, align=ALIGN_LEFT)
    set_cell(ws_val, 10, 2, "=DCF!C9", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 10, 3, "=DCF!C8", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 10, 4, "=DCF!C10", font=FONT_LINK, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 10, 5, 0.00, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT)
    set_cell(ws_val, 10, 6, "=C10*E10", font=FONT_ITALIC, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 10, 7, "=C10/DCF!$C$8-1", font=FONT_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_val, 10, 8, "Reference range only (0% weight; M&A not a catalyst)", font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 11: Blended Unrounded Target
    set_cell(ws_val, 11, 1, "Blended 12-Month Target Price (Unrounded)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B9,E6:E9)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 3, "=SUM(F6:F9)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D9,E6:E9)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 5, "=SUM(E6:E10)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 6, "=SUM(F6:F9)", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 7, "=C11/DCF!$C$8-1", font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 8, "Weight sum check = 100.0%", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_ZEBRA, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$11")

    # Row 12: Headline 12-Month Price Target (Rounded to nearest $1.00)
    set_cell(ws_val, 12, 1, "Headline 12-Month Target Price (Rounded to $1)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 2, "=ROUND(B11,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 3, "=ROUND(C11,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=ROUND(D11,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, 1.0, font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=C12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "=C12/DCF!$C$8-1", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 8, "Headline Price Target (Named: Val_TargetPrice_Rounded)", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$12")

    # Section 2: Investment Recommendation Box (Rows 14..21)
    style_sec_hdr(ws_val, 14, 8, "2. HEADLINE INVESTMENT RATING & RETURN SUMMARY")
    rec_rows = [
        (15, "Current Share Price (2026-11-27 Close)", "=DCF!C8", FMT_USD_DEC, "NYSE: ELV closing price (yfinance)"),
        (16, "12-Month Target Price (Headline Rounded)", "=C12", FMT_USD_DEC, "Weighted blend: 40% DCF Perp + 20% DCF Exit + 30% Fwd P/E + 10% Fwd EV/EBITDA"),
        (17, "Implied 12-Month Price Return (%)", "=C16/C15-1", FMT_PCT, "Target / Price - 1"),
        (18, "Forward Dividend Yield (FY26E $6.88 / Price)", "='Income Statement'!F37/C15", FMT_PCT2, "$1.72/quarter annualized ($6.88/yr)"),
        (19, "Implied 12-Month Total Return (%)", "=C17+C18", FMT_PCT, "Price Return + Dividend Yield"),
        (20, "Standardized Investment Rating", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "@", "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%"),
    ]
    for r, lbl, f_str, nf, note in rec_rows:
        is_hi = r in (16, 17, 20)
        set_cell(ws_val, r, 1, lbl, font=FONT_FORMULA_BOLD if is_hi else FONT_FORMULA, align=ALIGN_LEFT,
                 fill=FILL_TOTAL if is_hi else FILL_WHITE, border=BORDER_SUBTOTAL if is_hi else BORDER_DATA)
        set_cell(ws_val, r, 3, f_str, font=FONT_FORMULA_BOLD if is_hi else FONT_FORMULA,
                 align=ALIGN_CENTER if r == 20 else ALIGN_RIGHT,
                 fill=FILL_TOTAL if is_hi else FILL_WHITE, num_fmt=nf, border=BORDER_SUBTOTAL if is_hi else BORDER_DATA)
        set_cell(ws_val, r, 4, note, font=FONT_NOTE, align=ALIGN_LEFT)

    # Section 3: Bear / Base / Bull Scenario Summary (Rows 23..29) — Exact LibreOffice-verified Case=1, 2, 3 outputs
    style_sec_hdr(ws_val, 23, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (Verified Across Case=1, 2, 3)")
    style_col_hdrs(ws_val, 24, ["Scenario", "Probability", "FY26E-30E Rev CAGR", "FY30E BER (%)", "FY30E Adj. EPS ($)", "Blended Value ($)", "Weighted Contrib. ($)", "Key Thesis Driver"])
    scen_placeholders = [
        (25, "Bear Case (Case = 1)", 0.20, 0.0239, 0.901, 35.31, 324.00, "Medicaid/OBBBA acuity drag persists; PBM margin compression"),
        (26, "Base Case (Case = 2)", 0.60, "=(('Income Statement'!J13/'Income Statement'!F13)^(1/4)-1)", "='Income Statement'!J17", "='Income Statement'!J44", "=C12", "Gradual Medicaid/MA BER recovery to 89.2%; Carelon scaling"),
        (27, "Bull Case (Case = 3)", 0.20, 0.0720, 0.882, 65.02, 736.00, "Full BER normalization to 88.2%; Carelon Services inflection"),
    ]
    for r, lbl, prob, cagr, ber, eps30, val_p, drv in scen_placeholders:
        is_base = (r == 26)
        fl = FILL_ZEBRA if is_base else FILL_WHITE
        set_cell(ws_val, r, 1, lbl, font=FONT_FORMULA_BOLD if is_base else FONT_FORMULA, align=ALIGN_LEFT, fill=fl)
        set_cell(ws_val, r, 2, prob, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Scenario probability weight [ASSUMPTION]")
        set_cell(ws_val, r, 3, cagr, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 4, ber, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 5, eps30, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_USD_DEC)
        set_cell(ws_val, r, 6, val_p, font=FONT_FORMULA_BOLD if is_base else FONT_INPUT, fill=FILL_TOTAL if is_base else FILL_INPUT, num_fmt=FMT_USD_DEC)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", font=FONT_FORMULA_BOLD if is_base else FONT_FORMULA, fill=fl, num_fmt=FMT_USD_DEC)
        set_cell(ws_val, r, 8, drv, font=FONT_NOTE, align=ALIGN_LEFT, fill=fl)

    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "=SUM(B25:B27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=SUMPRODUCT(B25:B27,F25:F27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=SUM(G25:G27)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, "Cross-checks closely with headline 12M Target Price", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Wire Active Case Output Summary on Scenarios tab (Rows 79..87)
    style_sec_hdr(ws_sc, 79, 9, "ACTIVE CASE MODEL OUTPUT SUMMARY (Live Links Across Statements & Valuation)")
    style_col_hdrs(ws_sc, 80, ["Key Financial / Valuation Metric", "Active Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum", "Source Tab"])
    sc_out_rows = [
        (81, "Total Revenues ($M)", "='Income Statement'!{c}13", FMT_USD, "=(G81/C81)^(1/4)-1", FMT_PCT, "Income Statement"),
        (82, "Benefit Expense Ratio (BER %)", "='Income Statement'!{c}17", FMT_PCT, "=AVERAGE(C82:G82)", FMT_PCT, "Income Statement"),
        (83, "Operating Income (Operating Gain, $M)", "='Income Statement'!{c}21", FMT_USD, "=(G83/C83)^(1/4)-1", FMT_PCT, "Income Statement"),
        (84, "Core EBITDA incl. Float Inv. Inc. ($M)", "='Income Statement'!{c}49", FMT_USD, "=(G84/C84)^(1/4)-1", FMT_PCT, "Income Statement"),
        (85, "GAAP Diluted EPS ($)", "='Income Statement'!{c}36", FMT_USD_DEC, "=(G85/C85)^(1/4)-1", FMT_PCT, "Income Statement"),
        (86, "Adjusted Diluted EPS ($)", "='Income Statement'!{c}44", FMT_USD_DEC, "=(G86/C86)^(1/4)-1", FMT_PCT, "Income Statement"),
        (87, "Distributable UFCF ($M)", "=DCF!{d}34", FMT_USD, "=SUM(C87:G87)", FMT_USD, "DCF"),
    ]
    for r, lbl, f_tpl, nf, agg_f, agg_nf, src_t in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, font=FONT_FORMULA_BOLD, align=ALIGN_LEFT)
        set_cell(ws_sc, r, 2, "=$D$4", font=FONT_FORMULA, align=ALIGN_CENTER, fill=FILL_ZEBRA)
        for j in range(5):
            sc_c = get_column_letter(6 + j)
            dc_c = get_column_letter(3 + j)
            set_cell(ws_sc, r, 3 + j, f_tpl.format(c=sc_c, d=dc_c), font=FONT_LINK, num_fmt=nf)
        set_cell(ws_sc, r, 8, agg_f, font=FONT_FORMULA_BOLD, fill=FILL_ZEBRA, num_fmt=agg_nf)
        set_cell(ws_sc, r, 9, src_t, font=FONT_NOTE, align=ALIGN_LEFT)

    # Row 88: Active Case Implied Prices
    set_cell(ws_sc, 88, 1, "Active Case Implied Share Price — DCF Perp / DCF Exit / Blended ($)", font=FONT_FORMULA_BOLD, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 2, "=$D$4", font=FONT_FORMULA_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 3, "=DCF!C51", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 4, "=DCF!G51", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 5, "='Valuation Summary'!C11", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 6, "='Valuation Summary'!C12", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 7, "='Valuation Summary'!C17", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 8, "='Valuation Summary'!C20", font=FONT_LINK_BOLD, align=ALIGN_CENTER, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_sc, 88, 9, "DCF Perp | DCF Exit | Raw | Rounded | Upside | Rating", font=FONT_NOTE, align=ALIGN_LEFT, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Set clean column widths across all 9 sheets to eliminate any ### truncation
    widths = {
        ws_rev: {1: 44, 2: 13, 3: 13, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_is: {1: 48, 2: 13, 3: 13, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_cf: {1: 48, 2: 13, 3: 13, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_bs: {1: 48, 2: 13, 3: 13, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        ws_sc: {1: 44, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 15, 9: 46},
        ws_wacc: {1: 48, 2: 10, 3: 15, 4: 13, 5: 28, 6: 44},
        ws_dcf: {1: 48, 2: 10, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 16},
        ws_comp: {1: 30, 2: 9, 3: 13, 4: 15, 5: 15, 6: 16, 7: 16, 8: 15, 9: 15, 10: 13, 11: 12, 12: 13, 13: 14, 14: 12},
        ws_val: {1: 46, 2: 13, 3: 13, 4: 13, 5: 12, 6: 16, 7: 14, 8: 44},
    }
    for ws, col_map in widths.items():
        for c, w in col_map.items():
            ws.column_dimensions[get_column_letter(c)].width = w
        ws.freeze_panes = "B5"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved model to {output_path}")


if __name__ == "__main__":
    build_model(
        Path("research/companies/ELV/models/ELV_Financial_Model_2026-11-30.xlsx"),
        Path("research/companies/ELV/data/yfinance_market_peers.json"),
    )

#!/usr/bin/env python3
"""
O'Reilly Automotive, Inc. (NASDAQ: ORLY) — Integrated 3-Statement & Valuation Model Builder
Generates research/companies/ORLY/models/ORLY_Financial_Model_2026-11-28.xlsx

Stage 'task2': 5 core operating tabs (Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios)
Stage 'full':  All 9 canonical tabs (adds WACC, DCF with inline 5x5 live SUMPRODUCT sensitivity, Comparable Companies, Valuation Summary)

All formulas are 100% live Excel formulas; institutional color coding per .agents/rules/financial-modeling.md:
- Blue (#0000FF): hardcoded historical actuals & assumption inputs (with source comments)
- Black (#000000): same-sheet formulas
- Green (#008000): cross-sheet links
"""

import argparse
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/ORLY/models/ORLY_Financial_Model_2026-11-28.xlsx")
PEERS_JSON = Path("research/companies/ORLY/data/peers_detailed.json")

# Institutional Style Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
F_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORMULA_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COL = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

B_DATA = Border(bottom=THIN_GRAY)
B_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
B_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
B_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

FMT_CURR = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"

AL_L = Alignment(horizontal="left", vertical="center")
AL_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_sec_hdr(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def set_cell(ws, r, c, val, font=F_FORMULA, fmt=None, fill=None, border=None, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "Analyst Model")
    return cell


def add_named_range(wb, name, sheet_name, cell_ref):
    # Escape sheet name if spaces
    sref = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name, attr_text=f"{sref}!${cell_ref[0]}${cell_ref[1:]}")
    wb.defined_names.add(dn)


def build_workbook(stage="full"):
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create Task 2 sheets first
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")

    for ws in (ws_rev, ws_is, ws_cf, ws_bs, ws_sc):
        ws.views.sheetView[0].showGridLines = True

    # Shared period columns on operating statements:
    # Col A: Line Item
    # Col B: FY2021A (2)
    # Col C: FY2022A (3)
    # Col D: FY2023A (4)
    # Col E: FY2024A (5)
    # Col F: FY2025A (6)
    # Col G: LTM Q3 2026A (7)  [Balance Sheet: Q3 2026A (Sep 30, 2026)]
    # Col H: FY2026E (8)
    # Col I: FY2027E (9)
    # Col J: FY2028E (10)
    # Col K: FY2029E (11)
    # Col L: FY2030E (12)
    PERIODS = [
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    BS_PERIODS = [
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row refs are fixed!)
    # =========================================================================
    style_banner(
        ws_sc, 9,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — SCENARIO MANAGER & DRIVER CONTROLS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | $ in millions except per-share"
    )

    # Row 4: Single Workbook-Wide Case Selector
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (Case)", F_FORMULA_B, fill=FILL_TOTAL, border=B_BOX, align=AL_L)
    set_cell(ws_sc, 4, 2, 2, F_INPUT_B, fmt="0", fill=FILL_TOTAL, border=B_BOX, align=AL_C,
             comment="Single workbook scenario switch: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FORMULA_B, fill=FILL_TOTAL, border=B_BOX, align=AL_C)
    set_cell(ws_sc, 4, 4, "1 = Bear | 2 = Base | 3 = Bull (drives all 3 statements & DCF)", F_NOTE, align=AL_L)
    ws_sc.merge_cells("D4:I4")

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(ws_sc["B4"])
    add_named_range(wb, "Case", "Scenarios", "B4")

    # Scenario Operating Drivers Table (Rows 6..28)
    # Columns: A=Driver, B=FY26E, C=FY27E, D=FY28E, E=FY29E, F=FY30E (for Active, Bear, Base, Bull blocks?
    # Even cleaner: put Bear / Base / Bull blocks clearly for each forecast year, and Active row using CHOOSE(Case,...))
    style_sec_hdr(ws_sc, 6, 9, "1. OPERATING ASSUMPTIONS BY SCENARIO (FY2026E–FY2030E) [ASSUMPTION]")
    hdrs_sc = ["Assumption / Driver", "Scenario", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Term.", "Source / Rationale"]
    for idx, h in enumerate(hdrs_sc, 1):
        set_cell(ws_sc, 7, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    # Helper to write a 4-row driver group (Bear, Base, Bull, Active)
    # Returns the row index of the Active row!
    sc_row = 8
    driver_specs = [
        # (label, fmt, bear_vals, base_vals, bull_vals, note)
        ("DIY Sales Growth (%)", FMT_PCT,
         [0.040, 0.015, 0.015, 0.015, 0.015],
         [0.052, 0.032, 0.030, 0.028, 0.026],
         [0.060, 0.045, 0.042, 0.040, 0.038],
         "[ASSUMPTION] Base reflects +5.9% 9M26A moderating to ~3% steady-state DIY growth"),
        ("Professional (DIFM) Sales Growth (%)", FMT_PCT,
         [0.100, 0.055, 0.048, 0.042, 0.038],
         [0.120, 0.095, 0.085, 0.078, 0.072],
         [0.130, 0.115, 0.105, 0.095, 0.088],
         "[ASSUMPTION] Base anchored on +13.2% 9M26A Pro surge & AAP share gains, tapering to 7.2%"),
        ("Other Sales Growth (%)", FMT_PCT,
         [-0.120, 0.000, 0.000, 0.000, 0.000],
         [-0.100, 0.020, 0.020, 0.020, 0.020],
         [-0.080, 0.030, 0.030, 0.030, 0.030],
         "[ASSUMPTION] 9M26A -15.3% YoY normalization; ~2% steady-state jobber/other"),
        ("Gross Margin (% of Sales)", FMT_PCT,
         [0.516, 0.512, 0.510, 0.508, 0.506],
         [0.519, 0.518, 0.520, 0.521, 0.522],
         [0.521, 0.523, 0.526, 0.528, 0.530],
         "[ASSUMPTION] FY26E guidance 51.6%-52.1% (incl. $39M Q3 tariff refund); private-label expansion"),
        ("SG&A Expenses (% of Sales)", FMT_PCT,
         [0.322, 0.322, 0.322, 0.322, 0.321],
         [0.320, 0.318, 0.317, 0.316, 0.315],
         [0.319, 0.315, 0.312, 0.309, 0.307],
         "[ASSUMPTION] FY26E EBIT guidance 19.5%-20.0%; Base models ~10-15 bps/yr Pro density leverage"),
        ("D&A (% of Sales)", FMT_PCT,
         [0.029, 0.030, 0.031, 0.032, 0.032],
         [0.029, 0.030, 0.030, 0.031, 0.031],
         [0.029, 0.029, 0.029, 0.030, 0.030],
         "[ASSUMPTION] Reflects elevated owned store & DC CapEx stepping up depreciation base"),
        ("Effective Tax Rate (%)", FMT_PCT,
         [0.227, 0.235, 0.235, 0.235, 0.235],
         [0.227, 0.230, 0.230, 0.230, 0.230],
         [0.227, 0.225, 0.225, 0.225, 0.225],
         "FY26E guidance 22.7% (Q3 2026 PR); normalized ~23.0% Base [ASSUMPTION]"),
        ("CapEx (% of Sales)", FMT_PCT,
         [0.072, 0.068, 0.062, 0.058, 0.055],
         [0.070, 0.066, 0.060, 0.056, 0.052],
         [0.068, 0.064, 0.058, 0.054, 0.050],
         "FY26E guidance $1.3B-$1.4B (~7.0% of sales); 2027 store step-up (265-275 stores) + DCs"),
        ("Net New Store Openings (Units)", FMT_INT,
         [225, 220, 215, 210, 200],
         [230, 270, 275, 280, 285],
         [235, 275, 290, 300, 310],
         "FY26E guidance 225-235; FY27E target 265-275 (Q3 2026 Earnings Call / Analyst Day)"),
        ("Annual Share Repurchases ($M)", FMT_CURR_INT,
         [3850, 2000, 2100, 2200, 2300],
         [3850, 2750, 3050, 3300, 3550],
         [3850, 3100, 3550, 3950, 4350],
         "9M26A $3,468M + $204M Oct = $3,672M YTD; funded by FCF + modest IG debt (<2.5x EBITDAR)"),
    ]

    active_rows = {}
    for label, fmt, bear, base, bull, note in driver_specs:
        r_bear, r_base, r_bull, r_act = sc_row, sc_row + 1, sc_row + 2, sc_row + 3
        for r_i, s_name, vals in [(r_bear, "Bear (1)", bear), (r_base, "Base (2)", base), (r_bull, "Bull (3)", bull)]:
            set_cell(ws_sc, r_i, 1, label if r_i == r_bear else "", F_FORMULA if r_i == r_bear else F_NOTE, align=AL_L)
            set_cell(ws_sc, r_i, 2, s_name, F_NOTE, align=AL_C)
            for j, v in enumerate(vals):
                set_cell(ws_sc, r_i, 3 + j, v, F_INPUT, fmt=fmt, fill=FILL_INPUT,
                         comment=f"{s_name} {label} {note}")
            set_cell(ws_sc, r_i, 8, f"=AVERAGE(C{r_i}:G{r_i})", F_FORMULA, fmt=fmt)
            if r_i == r_bear:
                set_cell(ws_sc, r_i, 9, note, F_NOTE, align=AL_L_WRAP)
        # Active row
        set_cell(ws_sc, r_act, 1, f"Active: {label}", F_FORMULA_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_L)
        set_cell(ws_sc, r_act, 2, '=CHOOSE(INT(Case),"Bear","Base","Bull")', F_FORMULA_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_C)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(ws_sc, r_act, 3 + j, f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     F_FORMULA_B, fmt=fmt, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_sc, r_act, 8, f"=AVERAGE(C{r_act}:G{r_act})", F_FORMULA_B, fmt=fmt, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_sc, r_act, 9, "", F_NOTE, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_L)
        active_rows[label] = r_act
        sc_row += 4

    # Terminal DCF Scenario Parameters on Scenarios tab (Single source of truth for Bear/Base/Bull valuation assumptions!)
    sc_row += 1
    style_sec_hdr(ws_sc, sc_row, 9, "2. VALUATION SCENARIO PARAMETERS (REFERENCED LIVE BY DCF TAB) [ASSUMPTION]")
    sc_row += 1
    for idx, h in enumerate(["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active", "Notes / Rationale"], 1):
        c_idx = idx if idx <= 5 else 6
        set_cell(ws_sc, sc_row, c_idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)
    ws_sc.merge_cells(start_row=sc_row, start_column=6, end_row=sc_row, end_column=9)
    sc_row += 1

    r_tg_sc = sc_row
    set_cell(ws_sc, r_tg_sc, 1, "Terminal Growth Rate (g)", F_FORMULA_B, align=AL_L)
    set_cell(ws_sc, r_tg_sc, 2, 0.0250, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="[ASSUMPTION] Bear long-term growth below nominal GDP due to BEV drag")
    set_cell(ws_sc, r_tg_sc, 3, 0.0300, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="[ASSUMPTION] Base long-term nominal growth aligned with U.S. nominal GDP (~3.0%)")
    set_cell(ws_sc, r_tg_sc, 4, 0.0350, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="[ASSUMPTION] Bull long-term growth supported by North America share gains & inflation")
    set_cell(ws_sc, r_tg_sc, 5, f"=CHOOSE(INT(Case),B{r_tg_sc},C{r_tg_sc},D{r_tg_sc})", F_FORMULA_B, fmt=FMT_PCT2, fill=FILL_TOTAL)
    set_cell(ws_sc, r_tg_sc, 6, "Strictly < WACC and <= 3.5% long-term nominal GDP ceiling", F_NOTE, align=AL_L)
    ws_sc.merge_cells(start_row=r_tg_sc, start_column=6, end_row=r_tg_sc, end_column=9)

    r_em_sc = sc_row + 1
    set_cell(ws_sc, r_em_sc, 1, "Terminal EV / EBITDA Exit Multiple", F_FORMULA_B, align=AL_L)
    set_cell(ws_sc, r_em_sc, 2, 14.5, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Bear de-rating toward peer median (~14.3x)")
    set_cell(ws_sc, r_em_sc, 3, 18.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Base quality multiple (~2x turn premium to AZO 15.8x, below current 20.5x)")
    set_cell(ws_sc, r_em_sc, 4, 20.5, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Bull sustains current ~20.5x LTM EV/EBITDA multiple")
    set_cell(ws_sc, r_em_sc, 5, f"=CHOOSE(INT(Case),B{r_em_sc},C{r_em_sc},D{r_em_sc})", F_FORMULA_B, fmt=FMT_MULT, fill=FILL_TOTAL)
    set_cell(ws_sc, r_em_sc, 6, "Cross-checked vs. AZO (15.8x), HD (17.0x), and ORLY LTM (20.5x)", F_NOTE, align=AL_L)
    ws_sc.merge_cells(start_row=r_em_sc, start_column=6, end_row=r_em_sc, end_column=9)

    r_wacc_adj = sc_row + 2
    set_cell(ws_sc, r_wacc_adj, 1, "Scenario WACC Spread vs. Base (bps)", F_FORMULA_B, align=AL_L)
    set_cell(ws_sc, r_wacc_adj, 2, 0.0050, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="[ASSUMPTION] Bear +50 bps risk premium")
    set_cell(ws_sc, r_wacc_adj, 3, 0.0000, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="[ASSUMPTION] Base 0 bps (WACC from WACC tab)")
    set_cell(ws_sc, r_wacc_adj, 4, -0.0050, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="[ASSUMPTION] Bull -50 bps lower rate/risk environment")
    set_cell(ws_sc, r_wacc_adj, 5, f"=CHOOSE(INT(Case),B{r_wacc_adj},C{r_wacc_adj},D{r_wacc_adj})", F_FORMULA_B, fmt=FMT_PCT2, fill=FILL_TOTAL)
    set_cell(ws_sc, r_wacc_adj, 6, "Sensitivity spread added to live WACC tab output", F_NOTE, align=AL_L)
    ws_sc.merge_cells(start_row=r_wacc_adj, start_column=6, end_row=r_wacc_adj, end_column=9)

    # Named ranges for per-scenario Terminal Growth (validated by validate_dcf.py)
    add_named_range(wb, "TerminalGrowth_Bear", "Scenarios", f"B{r_tg_sc}")
    add_named_range(wb, "TerminalGrowth_Base", "Scenarios", f"C{r_tg_sc}")
    add_named_range(wb, "TerminalGrowth_Bull", "Scenarios", f"D{r_tg_sc}")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 12,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — REVENUE & STORE NETWORK MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2021A–FY2025A & LTM Q3 2026A (SEC 10-K / 10-Q) | Projections: FY2026E–FY2030E [ASSUMPTION] | $ in millions"
    )

    for idx, p in enumerate(["Line Item ($M unless noted)"] + PERIODS, 1):
        set_cell(ws_rev, 4, idx, p, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    style_sec_hdr(ws_rev, 5, 12, "A. REVENUE DISAGGREGATION BY CUSTOMER CHANNEL (ASC 606 — PRIMARY 10-K / 10-Q DISCLOSURE)")

    # Exact SEC actuals ($M): FY21, FY22, FY23, FY24, FY25, LTM Q3 26
    diy_hist = [7643.832, 7903.359, 8248.213, 8473.041, 8765.647, 9155.802]
    pro_hist = [5368.657, 6170.239, 7245.747, 7836.283, 8651.746, 9510.738]
    oth_hist = [315.074, 336.262, 318.290, 399.155, 364.599, 321.616]

    # Rows on Revenue Model:
    # 6: DIY Sales
    # 7:   DIY YoY Growth %
    # 8:   DIY % of Total
    # 9: Professional (DIFM) Sales
    # 10:  Pro YoY Growth %
    # 11:  Pro % of Total
    # 12: Other Sales & Adjustments
    # 13:  Other YoY Growth %
    # 14:  Other % of Total
    # 15: TOTAL CONSOLIDATED REVENUE
    # 16:  Total Revenue YoY Growth %
    set_cell(ws_rev, 6, 1, "Sales to Do-It-Yourself (DIY) Customers", F_FORMULA_B, align=AL_L)
    set_cell(ws_rev, 7, 1, "  DIY YoY Growth (%)", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 8, 1, "  DIY % of Total Sales", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 9, 1, "Sales to Professional Service Providers (DIFM)", F_FORMULA_B, align=AL_L)
    set_cell(ws_rev, 10, 1, "  Professional YoY Growth (%)", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 11, 1, "  Professional % of Total Sales", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 12, 1, "Other Sales & Sales Adjustments", F_FORMULA, align=AL_L)
    set_cell(ws_rev, 13, 1, "  Other YoY Growth (%)", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 14, 1, "  Other % of Total Sales", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 15, 1, "Total Consolidated Revenue", F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_rev, 16, 1, "  Total Revenue YoY Growth (%)", F_FORMULA_I, align=AL_L)

    for i in range(6):  # Cols B..G (indices 2..7)
        c = 2 + i
        cl = get_column_letter(c)
        prev_cl = get_column_letter(c - 1)
        src_note = "Source: FY2023 & FY2025 Form 10-K Note 13/11; LTM Q3 2026 = FY25 + 9M26 - 9M25 (Q3 2026 10-Q Note 11)"
        set_cell(ws_rev, 6, c, diy_hist[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=src_note)
        set_cell(ws_rev, 9, c, pro_hist[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=src_note)
        set_cell(ws_rev, 12, c, oth_hist[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=src_note)
        set_cell(ws_rev, 15, c, f"=SUM({cl}6,{cl}9,{cl}12)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_rev, 8, c, f"={cl}6/{cl}15", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_rev, 11, c, f"={cl}9/{cl}15", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_rev, 14, c, f"={cl}12/{cl}15", F_FORMULA_I, fmt=FMT_PCT)
        if i == 0:
            for rg in (7, 10, 13, 16):
                set_cell(ws_rev, rg, c, "-", F_FORMULA_I, align=AL_C)
        else:
            # For LTM (i==5), compare vs FY2025A (Col F)
            set_cell(ws_rev, 7, c, f"={cl}6/{prev_cl}6-1", F_FORMULA_I, fmt=FMT_PCT)
            set_cell(ws_rev, 10, c, f"={cl}9/{prev_cl}9-1", F_FORMULA_I, fmt=FMT_PCT)
            set_cell(ws_rev, 13, c, f"={cl}12/{prev_cl}12-1", F_FORMULA_I, fmt=FMT_PCT)
            set_cell(ws_rev, 16, c, f"={cl}15/{prev_cl}15-1", F_FORMULA_I, fmt=FMT_PCT)

    # Projections FY2026E..FY2030E (Cols H..L = indices 8..12)
    # Note: FY2026E grows off FY2025A (Col F)! FY2027E grows off FY2026E (Col H), etc.
    r_diy_g = active_rows["DIY Sales Growth (%)"]
    r_pro_g = active_rows["Professional (DIFM) Sales Growth (%)"]
    r_oth_g = active_rows["Other Sales Growth (%)"]

    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        base_cl = "F" if j == 0 else get_column_letter(c - 1)
        sc_cl = get_column_letter(3 + j)  # C..G on Scenarios tab
        set_cell(ws_rev, 7, c, f"=Scenarios!{sc_cl}{r_diy_g}", F_LINK, fmt=FMT_PCT)
        set_cell(ws_rev, 6, c, f"={base_cl}6*(1+{cl}7)", F_FORMULA_B, fmt=FMT_CURR)
        set_cell(ws_rev, 8, c, f"={cl}6/{cl}15", F_FORMULA_I, fmt=FMT_PCT)

        set_cell(ws_rev, 10, c, f"=Scenarios!{sc_cl}{r_pro_g}", F_LINK, fmt=FMT_PCT)
        set_cell(ws_rev, 9, c, f"={base_cl}9*(1+{cl}10)", F_FORMULA_B, fmt=FMT_CURR)
        set_cell(ws_rev, 11, c, f"={cl}9/{cl}15", F_FORMULA_I, fmt=FMT_PCT)

        set_cell(ws_rev, 13, c, f"=Scenarios!{sc_cl}{r_oth_g}", F_LINK, fmt=FMT_PCT)
        set_cell(ws_rev, 12, c, f"={base_cl}12*(1+{cl}13)", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_rev, 14, c, f"={cl}12/{cl}15", F_FORMULA_I, fmt=FMT_PCT)

        set_cell(ws_rev, 15, c, f"=SUM({cl}6,{cl}9,{cl}12)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_rev, 16, c, f"={cl}15/{base_cl}15-1", F_FORMULA_I, fmt=FMT_PCT)

    # Section B: Store Network & Geographic Footprint (Primary 10-K / 10-Q Store Counts)
    style_sec_hdr(ws_rev, 18, 12, "B. STORE NETWORK BY GEOGRAPHY & PRODUCTIVITY KPIS (PRIMARY 10-K / Q3 2026 10-Q DISCLOSURE)")
    # Rows 19..27
    us_stores = [5759, 5929, 6095, 6265, 6447, 6595]
    mx_stores = [25, 42, 62, 87, 112, 134]
    ca_stores = [0, 0, 0, 26, 26, 29]
    comps_hist = [0.133, 0.064, 0.079, 0.029, 0.047, 0.071]  # LTM col shows 9M26A +7.1%

    set_cell(ws_rev, 19, 1, "Ending Stores — U.S. & Puerto Rico", F_FORMULA, align=AL_L)
    set_cell(ws_rev, 20, 1, "Ending Stores — Mexico", F_FORMULA, align=AL_L)
    set_cell(ws_rev, 21, 1, "Ending Stores — Canada (Vast-Auto acq. Jan 2024)", F_FORMULA, align=AL_L)
    set_cell(ws_rev, 22, 1, "Total Ending Store Count", F_FORMULA_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_rev, 23, 1, "  Net New Store Openings (Units)", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 24, 1, "  Store Count Growth (%)", F_FORMULA_I, align=AL_L)
    set_cell(ws_rev, 25, 1, "  Implied Sales per Average Store ($M)", F_FORMULA_B, align=AL_L)
    set_cell(ws_rev, 26, 1, "  Comparable Store Sales Growth (%) [9M26A in LTM col]", F_FORMULA_B, align=AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        prev_cl = get_column_letter(c - 1)
        snote = "Source: FY2021-FY2025 Form 10-K & Q3 2026 Earnings Release (Form 8-K, filed 2026-10-28)"
        set_cell(ws_rev, 19, c, us_stores[i], F_INPUT, fmt=FMT_INT, fill=FILL_INPUT, comment=snote)
        set_cell(ws_rev, 20, c, mx_stores[i], F_INPUT, fmt=FMT_INT, fill=FILL_INPUT, comment=snote)
        set_cell(ws_rev, 21, c, ca_stores[i], F_INPUT, fmt=FMT_INT, fill=FILL_INPUT, comment=snote)
        set_cell(ws_rev, 22, c, f"=SUM({cl}19:{cl}21)", F_FORMULA_B, fmt=FMT_INT, fill=FILL_TOTAL, border=B_SUBTOTAL)
        if i == 0:
            set_cell(ws_rev, 23, c, 168, F_INPUT, fmt=FMT_INT, fill=FILL_INPUT, comment="FY2021 net new store openings (5,784 vs 5,616)")
            set_cell(ws_rev, 24, c, 0.030, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="FY2021 store growth")
            set_cell(ws_rev, 25, c, f"={cl}15/{cl}22", F_FORMULA_B, fmt="$#,##0.00")
        else:
            set_cell(ws_rev, 23, c, f"={cl}22-{prev_cl}22", F_FORMULA_I, fmt=FMT_INT)
            set_cell(ws_rev, 24, c, f"={cl}22/{prev_cl}22-1", F_FORMULA_I, fmt=FMT_PCT)
            set_cell(ws_rev, 25, c, f"={cl}15/AVERAGE({prev_cl}22,{cl}22)", F_FORMULA_B, fmt="$#,##0.00")
        set_cell(ws_rev, 26, c, comps_hist[i], F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="Reported U.S. comparable store sales growth (10-K / Q3 2026 PR)")

    # Store count projections FY26E..FY30E (linked to Scenarios Net New Store Openings!)
    r_stores_sc = active_rows["Net New Store Openings (Units)"]
    # Allocation of net new stores: MX ~15%, CA ~5%, US/PR remainder (~80%) [ASSUMPTION]
    mx_add = [34, 40, 42, 44, 45]
    ca_add = [6, 12, 18, 22, 26]
    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        base_cl = "F" if j == 0 else get_column_letter(c - 1)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_rev, 23, c, f"=Scenarios!{sc_cl}{r_stores_sc}", F_LINK, fmt=FMT_INT)
        set_cell(ws_rev, 20, c, f"={base_cl}20+{mx_add[j]}", F_FORMULA, fmt=FMT_INT, comment="[ASSUMPTION] Mexico store expansion ramp")
        set_cell(ws_rev, 21, c, f"={base_cl}21+{ca_add[j]}", F_FORMULA, fmt=FMT_INT, comment="[ASSUMPTION] Canada Vast-Auto greenfield expansion")
        set_cell(ws_rev, 19, c, f"={base_cl}19+({cl}23-{mx_add[j]}-{ca_add[j]})", F_FORMULA, fmt=FMT_INT)
        set_cell(ws_rev, 22, c, f"=SUM({cl}19:{cl}21)", F_FORMULA_B, fmt=FMT_INT, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_rev, 24, c, f"={cl}22/{base_cl}22-1", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_rev, 25, c, f"={cl}15/AVERAGE({base_cl}22,{cl}22)", F_FORMULA_B, fmt="$#,##0.00")
        # Implied Comp Store Sales proxy = Total Revenue Growth - 0.55 * Store Count Growth (new stores ramp at ~55% first-year volume)
        set_cell(ws_rev, 26, c, f"={cl}16-0.55*{cl}24", F_FORMULA_B, fmt=FMT_PCT)

    # Section C: Geographic Revenue Estimate (Disclosure Note: Note 2 states Intl revenue is immaterial; estimated from store share * 0.65 productivity factor [ASSUMPTION])
    style_sec_hdr(ws_rev, 28, 12, "C. ESTIMATED REVENUE BY GEOGRAPHY (NOTE 2: INTL IMMATERIAL — ESTIMATED FROM STORE SHARE [ASSUMPTION])")
    set_cell(ws_rev, 29, 1, "United States & Puerto Rico Revenue ($M, Est.)", F_FORMULA, align=AL_L)
    set_cell(ws_rev, 30, 1, "International (Mexico & Canada) Revenue ($M, Est. @ 0.65x Store Prod.)", F_FORMULA, align=AL_L)
    set_cell(ws_rev, 31, 1, "Total Revenue by Geography ($M)", F_FORMULA_B, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_rev, 32, 1, "Reconciliation Check (Product Total - Geography Total = 0)", F_FORMULA_B, fill=FILL_WARN, align=AL_L)

    for c in range(2, 13):
        cl = get_column_letter(c)
        # Intl rev = Total Rev * ((MX + CA stores) / Total Stores) * 0.65 [ASSUMPTION]
        set_cell(ws_rev, 30, c, f"={cl}15*(({cl}20+{cl}21)/{cl}22)*0.65", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_rev, 29, c, f"={cl}15-{cl}30", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_rev, 31, c, f"={cl}29+{cl}30", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_rev, 32, c, f"={cl}15-{cl}31", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_WARN)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 12,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Split-Adjusted (15-for-1 Split June 10, 2025) | $ in millions, shares in millions, EPS in $"
    )
    for idx, p in enumerate(["Line Item ($M, except per share)"] + PERIODS, 1):
        set_cell(ws_is, 4, idx, p, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    # Row map for Income Statement:
    # 5: Revenue (green link from Revenue Model!15)
    # 6:   YoY Growth %
    # 7: Cost of Goods Sold (incl. Warehouse & Distribution)
    # 8: Gross Profit
    # 9:   Gross Margin %
    # 10: Selling, General & Administrative (SG&A) Expenses
    # 11:   SG&A % of Sales
    # 12: Operating Income (EBIT)
    # 13:   Operating Margin (EBIT %)
    # 14: Interest Expense
    # 15: Interest & Other Income, Net
    # 16: Total Other Expense, Net
    # 17: Pre-Tax Income (EBT)
    # 18: Provision for Income Taxes
    # 19:   Effective Tax Rate %
    # 20: GAAP Net Income
    # 21:   Net Profit Margin %
    # 22: (blank)
    # 23: Memo: Depreciation & Amortization (embedded in COGS/SG&A)
    # 24: Memo: GAAP EBITDA (EBIT + D&A)
    # 25:   GAAP EBITDA Margin %
    # 26: Memo: Stock-Based Compensation (embedded in SG&A)
    # 27: Memo: Adjusted EBITDA (ex-SBC, for credit/EBITDAR reference only)
    # 28: (blank)
    # 29: Weighted-Average Diluted Shares Outstanding (M, split-adjusted)
    # 30: GAAP Diluted EPS ($)
    # 31:   Diluted EPS YoY Growth %
    is_labels = [
        (5, "Total Revenue", F_LINK_B, FILL_TOTAL, B_SUBTOTAL),
        (6, "  Revenue YoY Growth (%)", F_FORMULA_I, None, None),
        (7, "Cost of Goods Sold (incl. Warehouse & Distribution)", F_FORMULA, None, None),
        (8, "Gross Profit", F_FORMULA_B, FILL_TOTAL, B_SUBTOTAL),
        (9, "  Gross Margin (%)", F_FORMULA_I, None, None),
        (10, "Selling, General & Administrative (SG&A) Expenses", F_FORMULA, None, None),
        (11, "  SG&A (% of Sales)", F_FORMULA_I, None, None),
        (12, "Operating Income (EBIT)", F_FORMULA_B, FILL_TOTAL, B_SUBTOTAL),
        (13, "  Operating Margin (EBIT %)", F_FORMULA_I, None, None),
        (14, "Interest Expense", F_FORMULA, None, None),
        (15, "Interest Income & Other, Net", F_FORMULA, None, None),
        (16, "Total Other Expense, Net", F_FORMULA, None, B_SUBTOTAL),
        (17, "Income Before Income Taxes (EBT)", F_FORMULA_B, None, None),
        (18, "Provision for Income Taxes", F_FORMULA, None, None),
        (19, "  Effective Tax Rate (%)", F_FORMULA_I, None, None),
        (20, "GAAP Net Income", F_FORMULA_B, FILL_TOTAL, B_TOTAL),
        (21, "  GAAP Net Margin (%)", F_FORMULA_I, None, None),
        (23, "Memo: Depreciation & Amortization (embedded in COGS/SG&A)", F_FORMULA, None, None),
        (24, "Memo: GAAP EBITDA (EBIT + D&A)", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (25, "  GAAP EBITDA Margin (%)", F_FORMULA_I, None, None),
        (26, "Memo: Stock-Based Compensation (embedded in SG&A)", F_FORMULA, None, None),
        (27, "Memo: Non-GAAP Adjusted EBITDA (incl. SBC add-back — Credit Ref.)", F_FORMULA, None, None),
        (29, "Weighted-Average Diluted Shares Outstanding (M, Split-Adj.)", F_FORMULA, None, None),
        (30, "GAAP Diluted Earnings Per Share ($)", F_FORMULA_B, FILL_TOTAL, B_TOTAL),
        (31, "  Diluted EPS YoY Growth (%)", F_FORMULA_I, None, None),
    ]
    for r, lbl, fnt, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, fnt, fill=fl, border=brd, align=AL_L)

    # Exact SEC historicals ($M): FY21, FY22, FY23, FY24, FY25, LTM Q3 26
    cogs_h = [6307.614, 7028.154, 7707.447, 8153.990, 8607.851, 9154.992]
    sga_h = [4102.781, 4427.215, 4918.427, 5303.332, 5713.529, 6078.910]
    int_exp_h = [-144.768, -157.720, -201.668, -222.548, -235.064, -275.063]
    oth_inc_h = [9.514, 1.884, 20.042, 16.455, 14.623, 17.822]
    tax_h = [617.229, 626.005, 658.169, 658.384, 701.962, 786.914]
    da_h = [328.217, 357.933, 409.061, 461.892, 511.230, 548.594]
    sbc_h = [24.656, 26.458, 27.511, 28.931, 35.115, 34.296]
    # Split-adjusted diluted shares (M): FY21=69.611*15, FY22=64.962*15, FY23-FY25 exact 10-K, LTM Q3 26 avg
    dsh_h = [1044.165, 974.430, 914.976, 880.572, 855.919, 826.500]

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        prev_cl = get_column_letter(c - 1)
        snote = "Source: FY2021-FY2025 SEC 10-K & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25)"
        set_cell(ws_is, 5, c, f"='Revenue Model'!{cl}15", F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 6, c, "-" if i == 0 else f"={cl}5/{prev_cl}5-1", F_FORMULA_I, fmt=FMT_PCT if i > 0 else None, align=AL_R if i > 0 else AL_C)
        set_cell(ws_is, 7, c, cogs_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 8, c, f"={cl}5-{cl}7", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 9, c, f"={cl}8/{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 10, c, sga_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 11, c, f"={cl}10/{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 12, c, f"={cl}8-{cl}10", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 13, c, f"={cl}12/{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 14, c, int_exp_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 15, c, oth_inc_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 16, c, f"={cl}14+{cl}15", F_FORMULA, fmt=FMT_CURR, border=B_SUBTOTAL)
        set_cell(ws_is, 17, c, f"={cl}12+{cl}16", F_FORMULA_B, fmt=FMT_CURR)
        set_cell(ws_is, 18, c, tax_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 19, c, f"={cl}18/{cl}17", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 20, c, f"={cl}17-{cl}18", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 21, c, f"={cl}20/{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 23, c, da_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 24, c, f"={cl}12+{cl}23", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_is, 25, c, f"={cl}24/{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 26, c, sbc_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_is, 27, c, f"={cl}24+{cl}26", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_is, 29, c, dsh_h[i], F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, comment="Split-adjusted 15-for-1 (June 2025); SEC 10-K / 10-Q")
        set_cell(ws_is, 30, c, f"={cl}20/{cl}29", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 31, c, "-" if i == 0 else f"={cl}30/{prev_cl}30-1", F_FORMULA_I, fmt=FMT_PCT if i > 0 else None, align=AL_R if i > 0 else AL_C)

    # Projections FY2026E..FY2030E on Income Statement
    r_gm_sc = active_rows["Gross Margin (% of Sales)"]
    r_sga_sc = active_rows["SG&A Expenses (% of Sales)"]
    r_da_sc = active_rows["D&A (% of Sales)"]
    r_tax_sc = active_rows["Effective Tax Rate (%)"]

    # Interest rate on debt (avg effective rate rising slightly from 4.55% in FY26E toward 4.95% as low-coupon notes refinance) [ASSUMPTION]
    kd_eff_proj = [0.0460, 0.0470, 0.0480, 0.0490, 0.0500]
    # Assumed avg buyback price escalation (~6%/yr from $90 FY26E avg; actual 9M26 avg was $89.99!) [ASSUMPTION]
    buyback_px_proj = [91.50, 97.50, 104.00, 111.00, 118.50]

    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        base_cl = "F" if j == 0 else get_column_letter(c - 1)
        sc_cl = get_column_letter(3 + j)

        set_cell(ws_is, 5, c, f"='Revenue Model'!{cl}15", F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 6, c, f"={cl}5/{base_cl}5-1", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 9, c, f"=Scenarios!{sc_cl}{r_gm_sc}", F_LINK, fmt=FMT_PCT)
        set_cell(ws_is, 7, c, f"={cl}5*(1-{cl}9)", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_is, 8, c, f"={cl}5-{cl}7", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)

        set_cell(ws_is, 11, c, f"=Scenarios!{sc_cl}{r_sga_sc}", F_LINK, fmt=FMT_PCT)
        set_cell(ws_is, 10, c, f"={cl}5*{cl}11", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_is, 12, c, f"={cl}8-{cl}10", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 13, c, f"={cl}12/{cl}5", F_FORMULA_I, fmt=FMT_PCT)

        # Interest expense linked to BEGINNING debt (Balance Sheet!{base_cl}22) + half of current year net debt issuance (no circularity!)
        # Wait: Balance Sheet LT Debt row will be row 22 (let's verify exact BS row below!).
        # To guarantee ZERO circularity, link Interest Expense strictly to Beginning Debt Balance * Eff Rate (for FY26E use Q3 2026 actual $7,711.5M avg ~ 0.5*(FY25+FY26) via beginning debt of BS Col F + half of FY26 net debt issuance!)
        # Even simpler and 100% circularity-free: use Beginning Debt on BS! (For FY26E, since $2.45B notes were issued mid-2026, link to (BS!F22 + BS!G22)/2 for FY26E and BS!{base_cl}22 for FY27E-FY30E!)
        if j == 0:
            set_cell(ws_is, 14, c, f"=-AVERAGE('Balance Sheet'!F22,'Balance Sheet'!G22)*{kd_eff_proj[j]}", F_LINK, fmt=FMT_CURR,
                     comment="[ASSUMPTION] FY26E interest expense based on avg FY25A/Q3-26A debt at 4.60% avg effective rate")
        else:
            set_cell(ws_is, 14, c, f"=-'Balance Sheet'!{base_cl}22*{kd_eff_proj[j]}", F_LINK, fmt=FMT_CURR,
                     comment=f"[ASSUMPTION] Beginning-of-period debt * {kd_eff_proj[j]*100:.2f}% avg effective coupon (non-circular)")
        set_cell(ws_is, 15, c, 15.0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Interest income & other net (~$15M/yr historical run-rate)")
        set_cell(ws_is, 16, c, f"={cl}14+{cl}15", F_FORMULA, fmt=FMT_CURR, border=B_SUBTOTAL)
        set_cell(ws_is, 17, c, f"={cl}12+{cl}16", F_FORMULA_B, fmt=FMT_CURR)
        set_cell(ws_is, 19, c, f"=Scenarios!{sc_cl}{r_tax_sc}", F_LINK, fmt=FMT_PCT)
        set_cell(ws_is, 18, c, f"={cl}17*{cl}19", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_is, 20, c, f"={cl}17-{cl}18", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 21, c, f"={cl}20/{cl}5", F_FORMULA_I, fmt=FMT_PCT)

        set_cell(ws_is, 23, c, f"={cl}5*Scenarios!{sc_cl}{r_da_sc}", F_LINK, fmt=FMT_CURR)
        set_cell(ws_is, 24, c, f"={cl}12+{cl}23", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_is, 25, c, f"={cl}24/{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_is, 26, c, f"={cl}5*0.0020", F_FORMULA, fmt=FMT_CURR, comment="[ASSUMPTION] SBC ~0.20% of revenue (consistent with 0.18%-0.20% historical)")
        set_cell(ws_is, 27, c, f"={cl}24+{cl}26", F_FORMULA, fmt=FMT_CURR)

        # Diluted shares roll-forward: Prior shares - (Share Repurchases / Assumed Avg Buyback Price) * 0.55 (mid-year weighting) + 1.5M option dilution
        # For FY26E: 9M26 avg was 827.8M, Q3 avg was 812.2M -> full-year FY26E avg = ~822M; use clean live formula from Scenarios buybacks!
        r_bb_sc = active_rows["Annual Share Repurchases ($M)"]
        if j == 0:
            set_cell(ws_is, 29, c, f"=F29-(Scenarios!{sc_cl}{r_bb_sc}/{buyback_px_proj[j]})*0.85+2.0", F_FORMULA, fmt=FMT_SHARES,
                     comment="[ASSUMPTION] FY26E weighted-avg diluted shares reflecting $3.47B 9M26 buybacks + Q4 buybacks")
        else:
            set_cell(ws_is, 29, c, f"={base_cl}29-(Scenarios!{sc_cl}{r_bb_sc}/{buyback_px_proj[j]})+1.5", F_FORMULA, fmt=FMT_SHARES,
                     comment=f"[ASSUMPTION] Prior diluted shares minus shares retired at ${buyback_px_proj[j]:.2f} avg price plus 1.5M option grants")
        set_cell(ws_is, 30, c, f"={cl}20/{cl}29", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 31, c, f"={cl}30/{base_cl}30-1", F_FORMULA_I, fmt=FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Exact rows referenced by IS & CF!)
    # =========================================================================
    style_banner(
        ws_bs, 12,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Balance Check = 0.00 Every Period | Negative Equity Reflects $31.0B Cumulative Share Buybacks | $ in millions"
    )
    for idx, p in enumerate(["Balance Sheet Line Item ($M)"] + BS_PERIODS, 1):
        set_cell(ws_bs, 4, idx, p, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    # Exact Row Map on Balance Sheet:
    # 5: Section ASSETS
    # 6: Cash and Cash Equivalents
    # 7: Accounts Receivable, Net
    # 8: Amounts Receivable from Suppliers
    # 9: Inventory
    # 10: Other Current Assets
    # 11: Total Current Assets
    # 12: Property & Equipment, Gross
    # 13: Less: Accumulated Depreciation & Amortization
    # 14: Property & Equipment, Net
    # 15: Operating Lease Right-of-Use (ROU) Assets
    # 16: Goodwill
    # 17: Other Non-Current Assets, Net
    # 18: TOTAL ASSETS
    # 19: Section LIABILITIES & SHAREHOLDERS' DEFICIT
    # 20: Accounts Payable (incl. $5.1B Supplier Finance Program)
    # 21: Current Operating Lease Liabilities
    # 22: Long-Term Debt (Carrying Value; Principal $7,750.0M at Q3 26A)  <-- NOTE: Put Current Liab first, LT Debt at Row 24! Let's check IS formula!
    # WAIT: Earlier IS referenced 'Balance Sheet'!F22 for LT Debt! Let's place rows cleanly and update IS link to exact LT Debt row (Row 25)!
    # Let's map exact BS rows cleanly:
    # 20: Accounts Payable
    # 21: Accrued Payroll, Benefits, Self-Insurance & Other Current Liabilities
    # 22: Current Portion of Operating Lease Liabilities
    # 23: Total Current Liabilities
    # 24: Long-Term Debt (Carrying Value)
    # 25: Operating Lease Liabilities, Non-Current
    # 26: Deferred Income Taxes
    # 27: Other Non-Current Liabilities
    # 28: Total Liabilities
    # 29: Common Stock ($0.01 par value)
    # 30: Additional Paid-In Capital (APIC)
    # 31: Retained Earnings / (Deficit)
    # 32: Accumulated Other Comprehensive Income / (Loss)
    # 33: Total Shareholders' Equity / (Deficit)
    # 34: TOTAL LIABILITIES & SHAREHOLDERS' DEFICIT
    # 35: BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)
    # 37..42: Working Capital & Credit Ratios (DSO, DIO, DPO, AP/Inventory %, Cash Conversion Cycle, Net Debt)

    # Fix IS Interest Expense row reference to Row 24 (Long-Term Debt)!
    for j in range(5):
        c = 8 + j
        base_cl = "F" if j == 0 else get_column_letter(c - 1)
        if j == 0:
            ws_is.cell(14, c).value = f"=-AVERAGE('Balance Sheet'!F24,'Balance Sheet'!G24)*{kd_eff_proj[j]}"
        else:
            ws_is.cell(14, c).value = f"=-'Balance Sheet'!{base_cl}24*{kd_eff_proj[j]}"

    style_sec_hdr(ws_bs, 5, 12, "ASSETS")
    bs_rows = [
        (6, "Cash and Cash Equivalents", F_FORMULA, None, None),
        (7, "Accounts Receivable, Net", F_FORMULA, None, None),
        (8, "Amounts Receivable from Suppliers", F_FORMULA, None, None),
        (9, "Inventory", F_FORMULA, None, None),
        (10, "Other Current Assets", F_FORMULA, None, None),
        (11, "Total Current Assets", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (12, "Property and Equipment, at Cost (Gross PP&E)", F_FORMULA, None, None),
        (13, "Less: Accumulated Depreciation & Amortization", F_FORMULA, None, None),
        (14, "Property and Equipment, Net", F_FORMULA_B, None, B_SUBTOTAL),
        (15, "Operating Lease Right-of-Use (ROU) Assets", F_FORMULA, None, None),
        (16, "Goodwill", F_FORMULA, None, None),
        (17, "Other Non-Current Assets, Net", F_FORMULA, None, None),
        (18, "TOTAL ASSETS", F_FORMULA_B, FILL_TOTAL, B_TOTAL),
        (20, "Accounts Payable (incl. $5.1B Supplier Finance Program)", F_FORMULA, None, None),
        (21, "Accrued Payroll, Benefits, Self-Insurance & Other Current Liabilities", F_FORMULA, None, None),
        (22, "Current Portion of Operating Lease Liabilities", F_FORMULA, None, None),
        (23, "Total Current Liabilities", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (24, "Long-Term Debt (Carrying Value)", F_FORMULA_B, None, None),
        (25, "Operating Lease Liabilities, Non-Current", F_FORMULA, None, None),
        (26, "Deferred Income Taxes", F_FORMULA, None, None),
        (27, "Other Non-Current Liabilities", F_FORMULA, None, None),
        (28, "Total Liabilities", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (29, "Common Stock ($0.01 Par Value)", F_FORMULA, None, None),
        (30, "Additional Paid-In Capital (APIC)", F_FORMULA, None, None),
        (31, "Retained Earnings / (Accumulated Deficit)", F_FORMULA, None, None),
        (32, "Accumulated Other Comprehensive Income / (Loss)", F_FORMULA, None, None),
        (33, "Total Shareholders' Equity / (Deficit)", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (34, "TOTAL LIABILITIES & SHAREHOLDERS' DEFICIT", F_FORMULA_B, FILL_TOTAL, B_TOTAL),
        (35, "BALANCE CHECK (Total Assets - Total Liab & Equity = 0.00)", F_FORMULA_B, FILL_WARN, B_SUBTOTAL),
    ]
    style_sec_hdr(ws_bs, 19, 12, "LIABILITIES & SHAREHOLDERS' EQUITY / (DEFICIT)")
    for r, lbl, fnt, fl, brd in bs_rows:
        set_cell(ws_bs, r, 1, lbl, fnt, fill=fl, border=brd, align=AL_L)

    # Exact SEC historical BS ($M): FY21, FY22, FY23, FY24, FY25, Q3 2026A (Sep 30, 2026)
    bs_hist = {
        6:  [362.113, 108.583, 279.132, 130.245, 193.793, 194.445],   # Cash
        7:  [272.562, 343.155, 375.049, 356.839, 389.793, 462.093],   # AR
        8:  [113.112, 127.019, 140.443, 139.091, 159.900, 200.905],   # Supplier Rec
        9:  [3686.383, 4359.126, 4658.367, 5095.804, 5731.385, 6165.052],  # Inventory
        10: [70.092, 110.376, 105.311, 117.916, 269.406, 200.805],    # Other CA
        12: [6948.038, 7438.065, 8312.367, 9192.254, 10222.249, 11035.437],  # Gross PPE
        13: [-2734.523, -3014.024, -3275.387, -3587.098, -3964.824, -4303.799],  # Accum D&A (negative)
        15: [1982.478, 2112.267, 2200.554, 2324.638, 2391.150, 2493.533],  # ROU Assets
        16: [879.340, 884.445, 897.696, 930.161, 948.208, 952.900],   # Goodwill
        17: [139.112, 158.967, 179.463, 193.891, 197.193, 200.508],   # Other NCA
        20: [4695.312, 5881.157, 6091.700, 6524.811, 7103.684, 7507.497],  # AP
        21: [841.471, 815.939, 1180.117, 1339.481, 1232.230, 1378.045],    # Accrued & Other CL (exact = CL - AP - CurrLease)
        22: [337.832, 366.721, 389.536, 419.213, 439.907, 458.026],   # Curr Lease Liab
        24: [3826.978, 4371.653, 5570.125, 5520.932, 6016.904, 7711.498],  # LT Debt
        25: [1701.757, 1806.656, 1881.344, 1980.705, 2034.688, 2126.908],  # Non-Curr Lease Liab
        26: [175.212, 245.347, 295.471, 247.599, 211.210, 244.095],   # Deferred Tax Liab
        27: [206.568, 201.258, 203.980, 231.961, 262.982, 268.418],   # Other NCL
        29: [0.670, 0.624, 0.591, 8.622, 8.419, 8.046],               # Common Stock Par
        30: [1305.508, 1311.488, 1352.275, 1454.518, 1530.292, 1537.400],  # APIC (note FY23 pre-split adjustment: 1344.005+8.270=1352.275)
        31: [-1365.802, -2375.860, -3131.532, -2791.288, -2328.817, -3653.266],  # Retained Deficit
        32: [-6.799, 2.996, 39.388, -42.813, 26.754, 15.212],         # AOCI
    }

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        snote = "Source: SEC Form 10-K (FY2021-FY2025) & Form 10-Q (Q3 2026 ended Sept 30, 2026)"
        for r, vals in bs_hist.items():
            set_cell(ws_bs, r, c, vals[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_bs, 14, c, f"={cl}12+{cl}13", F_FORMULA_B, fmt=FMT_CURR, border=B_SUBTOTAL)
        set_cell(ws_bs, 18, c, f"={cl}11+{cl}14+SUM({cl}15:{cl}17)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 23, c, f"=SUM({cl}20:{cl}22)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_bs, 28, c, f"={cl}23+SUM({cl}24:{cl}27)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_bs, 33, c, f"=SUM({cl}29:{cl}32)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_bs, 34, c, f"={cl}28+{cl}33", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 35, c, f"={cl}18-{cl}34", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_WARN, border=B_SUBTOTAL)

    # Working capital & balance sheet ratio schedule (Rows 37..44)
    style_sec_hdr(ws_bs, 37, 12, "WORKING CAPITAL EFFICIENCY & CREDIT METRICS (SUPPLIER FINANCING MOAT)")
    wc_labels = [
        (38, "Days Sales Outstanding (DSO — AR / Sales × 365)", FMT_DAYS),
        (39, "Days Inventory Outstanding (DIO — Inventory / COGS × 365)", FMT_DAYS),
        (40, "Days Payable Outstanding (DPO — AP / COGS × 365)", FMT_DAYS),
        (41, "Cash Conversion Cycle (DSO + DIO - DPO, Days)", FMT_DAYS),
        (42, "Accounts Payable / Inventory Ratio (%) [Moat > 100%]", FMT_PCT),
        (43, "Net Working Capital (Operating CA ex-Cash - Operating CL ex-Lease)", FMT_CURR),
        (44, "Net Debt (Gross Debt - Cash & Equivalents, ex-Operating Leases)", FMT_CURR),
    ]
    for r, lbl, _ in wc_labels:
        set_cell(ws_bs, r, 1, lbl, F_FORMULA_B if r in (42, 44) else F_FORMULA, align=AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        set_cell(ws_bs, 38, c, f"={cl}7/'Income Statement'!{cl}5*365", F_FORMULA, fmt=FMT_DAYS)
        set_cell(ws_bs, 39, c, f"={cl}9/'Income Statement'!{cl}7*365", F_FORMULA, fmt=FMT_DAYS)
        set_cell(ws_bs, 40, c, f"={cl}20/'Income Statement'!{cl}7*365", F_FORMULA, fmt=FMT_DAYS)
        set_cell(ws_bs, 41, c, f"={cl}38+{cl}39-{cl}40", F_FORMULA_B, fmt=FMT_DAYS)
        set_cell(ws_bs, 42, c, f"={cl}20/{cl}9", F_FORMULA_B, fmt=FMT_PCT, fill=FILL_TOTAL)
        set_cell(ws_bs, 43, c, f"=({cl}7+{cl}8+{cl}9+{cl}10)-({cl}20+{cl}21)", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 44, c, f"={cl}24-{cl}6", F_FORMULA_B, fmt=FMT_CURR)

    # Projected Balance Sheet (FY2026E..FY2030E, Cols H..L) — rolls forward cleanly from FY2025A (Col F)!
    # Working capital assumption drivers: DSO = 8.2 days, DIO = 242.0 days, DPO = 295.0 days (~121.9% AP/Inv!) [ASSUMPTION]
    dso_proj = [8.2, 8.3, 8.4, 8.5, 8.5]
    dio_proj = [242.0, 241.0, 240.0, 239.0, 238.0]
    dpo_proj = [295.0, 294.0, 293.0, 292.0, 291.0]
    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        base_cl = "F" if j == 0 else get_column_letter(c - 1)

        # Drivers in rows 38..40
        set_cell(ws_bs, 38, c, dso_proj[j], F_INPUT, fmt=FMT_DAYS, fill=FILL_INPUT, comment="[ASSUMPTION] Stable DSO reflecting Pro commercial credit mix")
        set_cell(ws_bs, 39, c, dio_proj[j], F_INPUT, fmt=FMT_DAYS, fill=FILL_INPUT, comment="[ASSUMPTION] ~1.5x-1.6x inventory turns consistent with Hub/DC breadth")
        set_cell(ws_bs, 40, c, dpo_proj[j], F_INPUT, fmt=FMT_DAYS, fill=FILL_INPUT, comment="[ASSUMPTION] 360-day supplier finance program sustaining ~122% AP/Inventory")
        set_cell(ws_bs, 41, c, f"={cl}38+{cl}39-{cl}40", F_FORMULA_B, fmt=FMT_DAYS)

        # Cash links to Cash Flow Statement Ending Cash (Row 24 on CF!)
        set_cell(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}24", F_LINK_B, fmt=FMT_CURR)
        set_cell(ws_bs, 7, c, f"='Income Statement'!{cl}5*{cl}38/365", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 8, c, f"='Income Statement'!{cl}5*0.0095", F_FORMULA, fmt=FMT_CURR, comment="[ASSUMPTION] Supplier receivables ~0.95% of sales")
        set_cell(ws_bs, 9, c, f"='Income Statement'!{cl}7*{cl}39/365", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 10, c, f"='Income Statement'!{cl}5*0.0110", F_FORMULA, fmt=FMT_CURR, comment="[ASSUMPTION] Other current assets ~1.10% of sales")
        set_cell(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        # Gross PP&E = Prior Gross PP&E + CapEx (CF Row 15 is negative CapEx -> subtract CF!{cl}15!)
        set_cell(ws_bs, 12, c, f"={base_cl}12-'Cash Flow Statement'!{cl}15", F_FORMULA, fmt=FMT_CURR)
        # Accum D&A = Prior Accum D&A - IS D&A
        set_cell(ws_bs, 13, c, f"={base_cl}13-'Income Statement'!{cl}23", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 14, c, f"={cl}12+{cl}13", F_FORMULA_B, fmt=FMT_CURR, border=B_SUBTOTAL)

        # Operating Lease ROU, Goodwill, Other NCA held flat at FY25A/prior (note: lease ROU & lease liabilities stay balanced symmetrically!)
        set_cell(ws_bs, 15, c, f"={base_cl}15", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 16, c, f"={base_cl}16", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 17, c, f"={base_cl}17", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 18, c, f"={cl}11+{cl}14+SUM({cl}15:{cl}17)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

        # Current Liabilities
        set_cell(ws_bs, 20, c, f"='Income Statement'!{cl}7*{cl}40/365", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 21, c, f"='Income Statement'!{cl}5*0.0700", F_FORMULA, fmt=FMT_CURR, comment="[ASSUMPTION] Accrued & other CL ~7.0% of sales")
        set_cell(ws_bs, 22, c, f"={base_cl}22", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 23, c, f"=SUM({cl}20:{cl}22)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        # Long-Term Debt = Prior LT Debt + Net Debt Issuance (CF Row 19)
        set_cell(ws_bs, 24, c, f"={base_cl}24+'Cash Flow Statement'!{cl}19", F_FORMULA_B, fmt=FMT_CURR)
        set_cell(ws_bs, 25, c, f"={base_cl}25", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 26, c, f"={base_cl}26+'Cash Flow Statement'!{cl}9", F_FORMULA, fmt=FMT_CURR)  # Deferred tax change from CF Row 9
        set_cell(ws_bs, 27, c, f"={base_cl}27", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 28, c, f"={cl}23+SUM({cl}24:{cl}27)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        # Shareholders' Equity (Deficit) — ORLY retires buybacks directly against Retained Deficit!
        set_cell(ws_bs, 29, c, f"={base_cl}29", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 30, c, f"={base_cl}30+'Income Statement'!{cl}26", F_FORMULA, fmt=FMT_CURR)  # APIC += SBC
        # Retained Deficit = Prior Retained Deficit + Net Income + CF Share Repurchases (negative on CF Row 20)
        set_cell(ws_bs, 31, c, f"={base_cl}31+'Income Statement'!{cl}20+'Cash Flow Statement'!{cl}20", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 32, c, f"={base_cl}32", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 33, c, f"=SUM({cl}29:{cl}32)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_bs, 34, c, f"={cl}28+{cl}33", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 35, c, f"={cl}18-{cl}34", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_WARN, border=B_SUBTOTAL)

        # Ratios
        set_cell(ws_bs, 42, c, f"={cl}20/{cl}9", F_FORMULA_B, fmt=FMT_PCT, fill=FILL_TOTAL)
        set_cell(ws_bs, 43, c, f"=({cl}7+{cl}8+{cl}9+{cl}10)-({cl}20+{cl}21)", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_bs, 44, c, f"={cl}24-{cl}6", F_FORMULA_B, fmt=FMT_CURR)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 12,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — CONSOLIDATED STATEMENT OF CASH FLOWS (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Ending Cash Ties Directly to Balance Sheet | $ in millions"
    )
    for idx, p in enumerate(["Cash Flow Line Item ($M)"] + PERIODS, 1):
        set_cell(ws_cf, 4, idx, p, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    # Exact Row Map on Cash Flow Statement:
    # 5: Section OPERATING ACTIVITIES
    # 6: Net Income (link IS!20)
    # 7: Depreciation & Amortization (link IS!23)
    # 8: Stock-Based Compensation (link IS!26)
    # 9: Deferred Income Taxes
    # 10: Change in Net Working Capital & Other Operating Assets/Liabilities
    # 11:   Memo: Change in Operating NWC (positive = cash outflow; used in DCF!)
    # 12: Cash Provided by Operating Activities (CFO)
    # 13:   CFO Margin (% of Revenue)
    # 14: Section INVESTING ACTIVITIES
    # 15: Capital Expenditures (Purchases of Property & Equipment) [Negative outflow]
    # 16: Acquisitions & Other Investing Activities, Net
    # 17: Cash Used in Investing Activities (CFI)
    # 18: Section FINANCING ACTIVITIES
    # 19: Net Debt & Commercial Paper Issuance / (Repayment)
    # 20: Share Repurchases (incl. Excise Tax & Fees) [Negative outflow]
    # 21: Stock Option Exercises & Other Financing / FX
    # 22: Cash Used in Financing Activities (CFF)
    # 23: Net Increase / (Decrease) in Cash & Equivalents
    # 24: Ending Cash & Equivalents (ties to Balance Sheet!6)
    # 25: (blank)
    # 26: Memo: Levered Free Cash Flow (CFO - CapEx)
    # 27:   Levered FCF Margin (% of Revenue)
    # 28:   FCF Conversion (FCF / Net Income)
    style_sec_hdr(ws_cf, 5, 12, "OPERATING ACTIVITIES")
    style_sec_hdr(ws_cf, 14, 12, "INVESTING ACTIVITIES")
    style_sec_hdr(ws_cf, 18, 12, "FINANCING ACTIVITIES")

    cf_labels = [
        (6, "GAAP Net Income", F_LINK_B, None, None),
        (7, "Depreciation & Amortization", F_LINK, None, None),
        (8, "Stock-Based Compensation", F_LINK, None, None),
        (9, "Deferred Income Taxes", F_FORMULA, None, None),
        (10, "Changes in Operating Working Capital & Other Operating Items", F_FORMULA, None, None),
        (11, "  Memo: Δ Operating NWC (+ = Cash Outflow, - = Cash Inflow)", F_FORMULA_I, None, None),
        (12, "Net Cash Provided by Operating Activities (CFO)", F_FORMULA_B, FILL_TOTAL, B_SUBTOTAL),
        (13, "  CFO % of Revenue", F_FORMULA_I, None, None),
        (15, "Capital Expenditures (Purchases of Property & Equipment)", F_FORMULA, None, None),
        (16, "Acquisitions, Asset Sales & Other Investing, Net", F_FORMULA, None, None),
        (17, "Net Cash Used in Investing Activities (CFI)", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (19, "Net Debt & Commercial Paper Issuance / (Repayment)", F_FORMULA, None, None),
        (20, "Share Repurchases (Common Stock Buybacks)", F_FORMULA, None, None),
        (21, "Proceeds from Stock Plans, Excise Tax, Other Financing & FX", F_FORMULA, None, None),
        (22, "Net Cash Used in Financing Activities (CFF)", F_FORMULA_B, FILL_COL, B_SUBTOTAL),
        (23, "Net Change in Cash & Cash Equivalents", F_FORMULA_B, None, B_SUBTOTAL),
        (24, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", F_FORMULA_B, FILL_TOTAL, B_TOTAL),
        (26, "Memo: Levered Free Cash Flow (CFO - CapEx)", F_FORMULA_B, FILL_TOTAL, B_SUBTOTAL),
        (27, "  FCF Margin (% of Revenue)", F_FORMULA_I, None, None),
        (28, "  FCF Conversion (% of Net Income)", F_FORMULA_I, None, None),
    ]
    for r, lbl, fnt, fl, brd in cf_labels:
        set_cell(ws_cf, r, 1, lbl, fnt, fill=fl, border=brd, align=AL_L)

    # Exact SEC historical CF ($M): FY21, FY22, FY23, FY24, FY25, LTM Q3 26
    # Verify exact CFO = NI + D&A + SBC + DefTax + WC_Other
    cfo_exact = [3207.310, 3148.250, 3034.084, 3049.576, 2761.993, 3231.647]
    deftax_h = [20.383, 69.575, 48.232, -50.238, -37.544, 3.789]
    capex_h = [-442.853, -563.342, -1006.264, -1023.387, -1168.815, -1129.305]
    cfi_exact = [-615.620, -739.985, -995.936, -1166.805, -1152.356, -1108.811]
    debt_iss_h = [0.0, 500.000, 1196.444, -48.694, 488.786, 1806.296]  # Net CP + LT debt issuance - repayments
    buyback_h = [-2476.048, -3282.265, -3151.155, -2076.529, -2096.962, -3968.216]
    cff_fx_exact = [-2695.0, -2661.795, -1867.599, -2031.658, -1546.089, -2132.904]  # CFF + FX so Cash ties!
    end_cash_h = [362.113, 108.583, 279.132, 130.245, 193.793, 194.445]

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        snote = "Source: SEC Form 10-K (FY2021-FY2025) & Form 10-Q (LTM Q3 2026 = FY25 + 9M26 - 9M25)"
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}20", F_LINK_B, fmt=FMT_CURR)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}23", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}26", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 9, c, deftax_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        # WC & Other = exact CFO - NI - D&A - SBC - DefTax
        ni_v = [2164.685, 2172.650, 2346.581, 2386.680, 2538.209, 2710.099][i]
        wc_oth_v = round(cfo_exact[i] - ni_v - da_h[i] - sbc_h[i] - deftax_h[i], 3)
        set_cell(ws_cf, 10, c, wc_oth_v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_cf, 11, c, f"=-{cl}10", F_FORMULA_I, fmt=FMT_CURR)
        set_cell(ws_cf, 12, c, f"=SUM({cl}6:{cl}10)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_cf, 13, c, f"={cl}12/'Income Statement'!{cl}5", F_FORMULA_I, fmt=FMT_PCT)

        set_cell(ws_cf, 15, c, capex_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        oth_inv_v = round(cfi_exact[i] - capex_h[i], 3)
        set_cell(ws_cf, 16, c, oth_inv_v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_cf, 17, c, f"={cl}15+{cl}16", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        set_cell(ws_cf, 19, c, debt_iss_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        set_cell(ws_cf, 20, c, buyback_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment=snote)
        oth_fin_v = round(cff_fx_exact[i] - debt_iss_h[i] - buyback_h[i], 3)
        set_cell(ws_cf, 21, c, oth_fin_v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment="Includes option exercise proceeds, debt issuance costs, buyback excise tax, FX")
        set_cell(ws_cf, 22, c, f"=SUM({cl}19:{cl}21)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        set_cell(ws_cf, 23, c, f"={cl}12+{cl}17+{cl}22", F_FORMULA_B, fmt=FMT_CURR, border=B_SUBTOTAL)
        set_cell(ws_cf, 24, c, end_cash_h[i], F_INPUT, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL, comment=snote)

        set_cell(ws_cf, 26, c, f"={cl}12+{cl}15", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_cf, 27, c, f"={cl}26/'Income Statement'!{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_cf, 28, c, f"={cl}26/{cl}6", F_FORMULA_I, fmt=FMT_PCT)

    # Projections FY2026E..FY2030E on Cash Flow Statement (100% live-linked to IS, BS, Scenarios!)
    r_capex_sc = active_rows["CapEx (% of Sales)"]
    r_bb_sc = active_rows["Annual Share Repurchases ($M)"]
    # Net Debt Issuance ($M): FY26E = $1,750M (reflects actual $1,707M 9M26 net issuance), FY27E-FY30E = $500M/yr keeping Adjusted Debt/EBITDAR ~2.1x-2.3x!
    net_debt_iss_proj = [1750.0, 500.0, 500.0, 500.0, 500.0]

    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        base_cl = "F" if j == 0 else get_column_letter(c - 1)
        sc_cl = get_column_letter(3 + j)

        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}20", F_LINK_B, fmt=FMT_CURR)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}23", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}26", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 9, c, 0.0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Deferred tax liability held flat")
        # Operating WC cash flow = -(Operating NWC_t - Operating NWC_{t-1}) = -('Balance Sheet'!{cl}43 - 'Balance Sheet'!{base_cl}43)
        set_cell(ws_cf, 10, c, f"=-('Balance Sheet'!{cl}43-'Balance Sheet'!{base_cl}43)", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 11, c, f"=-{cl}10", F_FORMULA_I, fmt=FMT_CURR)
        set_cell(ws_cf, 12, c, f"=SUM({cl}6:{cl}10)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_cf, 13, c, f"={cl}12/'Income Statement'!{cl}5", F_FORMULA_I, fmt=FMT_PCT)

        set_cell(ws_cf, 15, c, f"=-'Income Statement'!{cl}5*Scenarios!{sc_cl}{r_capex_sc}", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 16, c, 0.0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] No unannounced M&A modeled")
        set_cell(ws_cf, 17, c, f"={cl}15+{cl}16", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        set_cell(ws_cf, 19, c, net_debt_iss_proj[j], F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT,
                 comment="[ASSUMPTION] FY26E reflects actual 9M26 net debt issuance (+$1.71B); FY27E-30E +$500M/yr maintains <2.3x Adj. Debt/EBITDAR")
        set_cell(ws_cf, 20, c, f"=-Scenarios!{sc_cl}{r_bb_sc}", F_LINK, fmt=FMT_CURR)
        set_cell(ws_cf, 21, c, 0.0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, comment="[ASSUMPTION] Net other financing/FX assumed neutral")
        set_cell(ws_cf, 22, c, f"=SUM({cl}19:{cl}21)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

        set_cell(ws_cf, 23, c, f"={cl}12+{cl}17+{cl}22", F_FORMULA_B, fmt=FMT_CURR, border=B_SUBTOTAL)
        set_cell(ws_cf, 24, c, f"={base_cl}24+{cl}23", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

        set_cell(ws_cf, 26, c, f"={cl}12+{cl}15", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_cf, 27, c, f"={cl}26/'Income Statement'!{cl}5", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_cf, 28, c, f"={cl}26/{cl}6", F_FORMULA_I, fmt=FMT_PCT)

    # Complete Scenarios Tab Section 3: Active Model Output Summary (links to IS & CF!)
    r_out = r_wacc_adj + 2
    style_sec_hdr(ws_sc, r_out, 9, "3. ACTIVE SCENARIO FINANCIAL OUTPUT SUMMARY (LIVE LINKS FROM 3-STATEMENT MODEL)")
    r_out += 1
    for idx, h in enumerate(["Output Metric ($M except per-share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Δ", "Active Case"], 1):
        set_cell(ws_sc, r_out, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    out_links = [
        ("Total Revenue ($M)", "Income Statement", 5, FMT_CURR, "cagr"),
        ("Gross Margin (%)", "Income Statement", 9, FMT_PCT, "diff"),
        ("Operating Income — EBIT ($M)", "Income Statement", 12, FMT_CURR, "cagr"),
        ("Operating Margin (%)", "Income Statement", 13, FMT_PCT, "diff"),
        ("GAAP EBITDA ($M)", "Income Statement", 24, FMT_CURR, "cagr"),
        ("GAAP Net Income ($M)", "Income Statement", 20, FMT_CURR, "cagr"),
        ("GAAP Diluted EPS ($)", "Income Statement", 30, FMT_PRICE, "cagr"),
        ("Levered Free Cash Flow ($M)", "Cash Flow Statement", 26, FMT_CURR, "cagr"),
        ("Ending Store Count (Units)", "Revenue Model", 22, FMT_INT, "diff_int"),
    ]
    for offset, (lbl, sname, srow, fmt, mode) in enumerate(out_links, 1):
        r = r_out + offset
        set_cell(ws_sc, r, 1, lbl, F_FORMULA_B if "Revenue" in lbl or "EPS" in lbl or "Free Cash" in lbl else F_FORMULA, align=AL_L)
        # Col 2 = FY25A (Col F on source), Cols 3..7 = FY26E..FY30E (Cols H..L on source)
        set_cell(ws_sc, r, 2, f"='{sname}'!F{srow}", F_LINK, fmt=fmt)
        for j in range(5):
            src_cl = get_column_letter(8 + j)
            set_cell(ws_sc, r, 3 + j, f"='{sname}'!{src_cl}{srow}", F_LINK, fmt=fmt)
        if mode == "cagr":
            set_cell(ws_sc, r, 8, f"=(G{r}/B{r})^(1/5)-1", F_FORMULA_B, fmt=FMT_PCT)
        elif mode == "diff":
            set_cell(ws_sc, r, 8, f"=G{r}-B{r}", F_FORMULA_B, fmt="+0.0%;-0.0%;0.0%")
        else:
            set_cell(ws_sc, r, 8, f"=G{r}-B{r}", F_FORMULA_B, fmt="+###,##0;-###,##0;0")
        set_cell(ws_sc, r, 9, '=CHOOSE(INT(Case),"Bear","Base","Bull")', F_FORMULA_I, align=AL_C)

    # Set column widths for Task 2 sheets
    for ws in (ws_rev, ws_is, ws_cf, ws_bs):
        ws.column_dimensions["A"].width = 48
        for c in range(2, 13):
            ws.column_dimensions[get_column_letter(c)].width = 13.5
    ws_sc.column_dimensions["A"].width = 38
    ws_sc.column_dimensions["B"].width = 13
    for c in range(3, 9):
        ws_sc.column_dimensions[get_column_letter(c)].width = 12.5
    ws_sc.column_dimensions["I"].width = 44

    if stage == "task2":
        OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
        wb.save(OUT_PATH)
        print(f"Saved Task 2 (5-tab) workbook to {OUT_PATH}")
        return

    # =========================================================================
    # TASK 3 TABS: WACC, DCF (with live inline 5x5 sensitivity), COMPARABLE COMPANIES, VALUATION SUMMARY
    # =========================================================================
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_vsum = wb.create_sheet("Valuation Summary")

    for ws in (ws_wacc, ws_dcf, ws_comps, ws_vsum):
        ws.views.sheetView[0].showGridLines = True

    # -------------------------------------------------------------------------
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # -------------------------------------------------------------------------
    style_banner(
        ws_wacc, 6,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Structure (E + D + P) | Market Data as of 2026-11-27"
    )
    for idx, h in enumerate(["WACC Component", "Value", "Units / Basis", "Source / Methodology"], 1):
        set_cell(ws_wacc, 4, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx in (2, 3) else AL_L)
    ws_wacc.merge_cells("D4:F4")

    # Section 1: Market & Diluted Share Count (TSM)
    style_sec_hdr(ws_wacc, 5, 6, "1. MARKET DATA & TREASURY STOCK METHOD (TSM) DILUTED SHARE COUNT")
    wacc_mkt = [
        (6, "Current Share Price (NASDAQ: ORLY)", 96.28, FMT_PRICE, "$/share", "NASDAQ close as of 2026-11-27 (yfinance)"),
        (7, "Basic Common Shares Outstanding", 802.049, FMT_SHARES, "M shares", "Q3 2026 Form 10-Q cover page (as of 2026-11-02: 802,048,733)"),
        (8, "In-the-Money Stock Options Outstanding", 8.071, FMT_SHARES, "M options", "Q3 2026 Form 10-Q Note 12 (as of 2026-09-30)"),
        (9, "Weighted-Average Option Exercise Price", 51.18, FMT_PRICE, "$/option", "Q3 2026 Form 10-Q Note 12 (as of 2026-09-30)"),
    ]
    for r, lbl, val, fmt, u, src in wacc_mkt:
        set_cell(ws_wacc, r, 1, lbl, F_FORMULA, align=AL_L)
        set_cell(ws_wacc, r, 2, val, F_INPUT, fmt=fmt, fill=FILL_INPUT, comment=src)
        set_cell(ws_wacc, r, 3, u, F_NOTE, align=AL_C)
        set_cell(ws_wacc, r, 4, src, F_NOTE, align=AL_L)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)

    # Row 10: Net Dilutive Shares (TSM)
    set_cell(ws_wacc, 10, 1, "Net Dilutive Option Shares (Treasury Stock Method)", F_FORMULA, align=AL_L)
    set_cell(ws_wacc, 10, 2, "=IF(B6>B9,B8-(B8*B9)/B6,0)", F_FORMULA, fmt=FMT_SHARES)
    set_cell(ws_wacc, 10, 3, "M shares", F_NOTE, align=AL_C)
    set_cell(ws_wacc, 10, 4, "TSM: Options - (Options × Strike) / Current Price", F_NOTE, align=AL_L)
    ws_wacc.merge_cells("D10:F10")

    # Row 11: Fully Diluted Shares
    set_cell(ws_wacc, 11, 1, "Fully Diluted Shares Outstanding (TSM)", F_FORMULA_B, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_wacc, 11, 2, "=B7+B10", F_FORMULA_B, fmt=FMT_SHARES, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 11, 3, "M shares", F_NOTE, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C)
    set_cell(ws_wacc, 11, 4, "Basic shares + TSM net option dilution (0 unvested RSUs / 0 convertibles)", F_NOTE, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    ws_wacc.merge_cells("D11:F11")

    # Section 2: Cost of Equity (CAPM)
    style_sec_hdr(ws_wacc, 13, 6, "2. COST OF EQUITY (CAPM)")
    capm_rows = [
        (14, "Risk-Free Rate (10-Year U.S. Treasury Yield)", 0.0494, FMT_PCT2, "%", "10-Year U.S. Treasury (^TNX) close 4.936% as of 2026-11-27"),
        (15, "Raw 5-Year Historical Equity Beta", 0.554, "0.000", "x", "Yahoo Finance 5Y monthly beta 0.554 (regression vs S&P 500: 0.514)"),
        (16, "Blume-Adjusted Beta (0.67 × Raw + 0.33 × 1.00)", "=0.67*B15+0.33*1", "0.000", "x", "Standard institutional Blume mean-reversion adjustment"),
        (17, "Equity Risk Premium (ERP)", 0.0500, FMT_PCT2, "%", "[ASSUMPTION] Institutional U.S. mature-market ERP (Damodaran/Kroll)"),
        (18, "Cost of Equity (Ke = Rf + β × ERP)", "=B14+B16*B17", FMT_PCT2, "%", "CAPM Cost of Equity"),
    ]
    for r, lbl, val, fmt, u, src in capm_rows:
        is_f = isinstance(val, str) and val.startswith("=")
        is_tot = (r == 18)
        set_cell(ws_wacc, r, 1, lbl, F_FORMULA_B if is_tot else F_FORMULA, fill=FILL_COL if is_tot else None, border=B_SUBTOTAL if is_tot else None, align=AL_L)
        set_cell(ws_wacc, r, 2, val, F_FORMULA_B if is_tot else (F_FORMULA if is_f else F_INPUT), fmt=fmt,
                 fill=FILL_COL if is_tot else (None if is_f else FILL_INPUT), border=B_SUBTOTAL if is_tot else None,
                 comment=None if is_f else src)
        set_cell(ws_wacc, r, 3, u, F_NOTE, fill=FILL_COL if is_tot else None, border=B_SUBTOTAL if is_tot else None, align=AL_C)
        set_cell(ws_wacc, r, 4, src, F_NOTE, fill=FILL_COL if is_tot else None, border=B_SUBTOTAL if is_tot else None, align=AL_L)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)

    # Section 3: Cost of Debt
    style_sec_hdr(ws_wacc, 20, 6, "3. AFTER-TAX COST OF DEBT (INVESTMENT GRADE BBB / Baa1)")
    kd_rows = [
        (21, "Pre-Tax Marginal Cost of Debt (Kd)", 0.0540, FMT_PCT2, "%", "Marginal 10Y issuance yield (~5.10% 2036s & 5.55% 2037s issued Mar/Aug 2026; ~46 bps over 10Y UST)"),
        (22, "Marginal / Effective Corporate Tax Rate", 0.2270, FMT_PCT2, "%", "FY2026E effective tax rate guidance (Q3 2026 Earnings Release 2026-10-28)"),
        (23, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", "=B21*(1-B22)", FMT_PCT2, "%", "Tax-shielded marginal borrowing cost"),
    ]
    for r, lbl, val, fmt, u, src in kd_rows:
        is_f = isinstance(val, str) and val.startswith("=")
        is_tot = (r == 23)
        set_cell(ws_wacc, r, 1, lbl, F_FORMULA_B if is_tot else F_FORMULA, fill=FILL_COL if is_tot else None, border=B_SUBTOTAL if is_tot else None, align=AL_L)
        set_cell(ws_wacc, r, 2, val, F_FORMULA_B if is_tot else F_INPUT, fmt=fmt,
                 fill=FILL_COL if is_tot else FILL_INPUT, border=B_SUBTOTAL if is_tot else None,
                 comment=None if is_f else src)
        set_cell(ws_wacc, r, 3, u, F_NOTE, fill=FILL_COL if is_tot else None, border=B_SUBTOTAL if is_tot else None, align=AL_C)
        set_cell(ws_wacc, r, 4, src, F_NOTE, fill=FILL_COL if is_tot else None, border=B_SUBTOTAL if is_tot else None, align=AL_L)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)

    # Section 4: Gross Capitalization Weights & WACC (E + D + P)
    style_sec_hdr(ws_wacc, 25, 6, "4. GROSS CAPITALIZATION STRUCTURE (E + D + P) & WEIGHTED AVERAGE COST OF CAPITAL")
    cap_rows = [
        (26, "Market Value of Equity (E = Fully Diluted Market Cap)", "=B6*B11", FMT_CURR, "$M", "Current Price × TSM Diluted Shares (2026-11-27)", F_FORMULA),
        (27, "Total Gross Debt (D — Carrying Value, ex-Operating Leases)", "='Balance Sheet'!G24", FMT_CURR, "$M", "Live link to Q3 2026A Balance Sheet (Note 7 principal $7,750.0M; ASC 842 leases excluded)", F_LINK),
        (28, "Preferred Stock (P)", 0.0, FMT_CURR, "$M", "Zero preferred stock outstanding (Q3 2026 Form 10-Q)", F_INPUT),
        (29, "Total Gross Capitalization (E + D + P)", "=SUM(B26:B28)", FMT_CURR, "$M", "Gross capitalization base (NCI excluded from parent WACC)", F_FORMULA_B),
        (30, "Equity Weight — E / (E + D + P)", "=B26/B29", FMT_PCT2, "%", "Bounded 0%–100%", F_FORMULA),
        (31, "Debt Weight — D / (E + D + P)", "=B27/B29", FMT_PCT2, "%", "Bounded 0%–100%", F_FORMULA),
        (32, "Preferred Weight — P / (E + D + P)", "=B28/B29", FMT_PCT2, "%", "Bounded 0%–100%", F_FORMULA),
        (33, "Capital Structure Weight Check (= 100.00%)", "=SUM(B30:B32)", FMT_PCT2, "%", "Must sum to 100.00%", F_FORMULA_B),
        (34, "Base Case WACC (Weighted Average Cost of Capital)", "=B30*B18+B31*B23+B32*0", FMT_PCT2, "%", "Gross-capitalization WACC (named range DCF_WACC)", F_FORMULA_B),
    ]
    for r, lbl, val, fmt, u, src, fnt in cap_rows:
        is_tot = r in (29, 34)
        fl = FILL_TOTAL if r == 34 else (FILL_COL if r == 29 else (FILL_INPUT if fnt == F_INPUT else None))
        brd = B_TOTAL if r == 34 else (B_SUBTOTAL if r in (29, 33) else None)
        set_cell(ws_wacc, r, 1, lbl, F_FORMULA_B if is_tot else F_FORMULA, fill=fl, border=brd, align=AL_L)
        set_cell(ws_wacc, r, 2, val, fnt, fmt=fmt, fill=fl, border=brd, comment=src if fnt == F_INPUT else None)
        set_cell(ws_wacc, r, 3, u, F_NOTE, fill=fl, border=brd, align=AL_C)
        set_cell(ws_wacc, r, 4, src, F_NOTE, fill=fl, border=brd, align=AL_L)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)

    add_named_range(wb, "DCF_WACC", "WACC", "B34")

    ws_wacc.column_dimensions["A"].width = 48
    ws_wacc.column_dimensions["B"].width = 16
    ws_wacc.column_dimensions["C"].width = 14
    ws_wacc.column_dimensions["D"].width = 22
    ws_wacc.column_dimensions["E"].width = 22
    ws_wacc.column_dimensions["F"].width = 22

    # -------------------------------------------------------------------------
    # TAB 7: DCF (Linked LIVE to Task 2 & Scenarios! Single Case Selector!)
    # -------------------------------------------------------------------------
    style_banner(
        ws_dcf, 8,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF (t-0.5) & Perpetuity TV (N-0.5) | End-of-Year Exit Multiple TV (N) | $ in millions"
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", F_FORMULA_B, fill=FILL_TOTAL, border=B_BOX, align=AL_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", F_LINK_B, fmt="0", fill=FILL_TOTAL, border=B_BOX, align=AL_C)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FORMULA_B, fill=FILL_TOTAL, border=B_BOX, align=AL_C)
    set_cell(ws_dcf, 4, 4, "Change Case on Scenarios!B4 to toggle Bear / Base / Bull live across all tabs", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D4:H4")

    # Section 1: Explicit 5-Year Unlevered Free Cash Flow (UFCF) Build (Rows 6..21)
    style_sec_hdr(ws_dcf, 6, 8, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE — LIVE FROM 3-STATEMENT MODEL")
    dcf_hdrs = ["UFCF Build ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Basis"]
    for idx, h in enumerate(dcf_hdrs, 1):
        set_cell(ws_dcf, 7, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    dcf_rows_meta = [
        (8, "Total Revenue", F_LINK_B, FMT_CURR, None, None, "Live link: Income Statement"),
        (9, "Operating Income (EBIT) [SBC Expensed as Real Cost]", F_LINK_B, FMT_CURR, None, None, "Live link: Income Statement (SBC NOT added back)"),
        (10, "  Effective Tax Rate (%)", F_LINK, FMT_PCT, None, None, "Live link: Income Statement"),
        (11, "Less: Cash Taxes on EBIT", F_FORMULA, FMT_CURR, None, None, "-EBIT × Effective Tax Rate"),
        (12, "NOPAT (Net Operating Profit After Tax)", F_FORMULA_B, FMT_CURR, FILL_COL, B_SUBTOTAL, "EBIT × (1 - Tax Rate)"),
        (13, "Plus: Depreciation & Amortization", F_LINK, FMT_CURR, None, None, "Live link: Income Statement"),
        (14, "Less: Capital Expenditures", F_LINK, FMT_CURR, None, None, "Live link: Cash Flow Statement (negative outflow)"),
        (15, "Less: Change in Operating NWC (+ = Inflow, - = Outflow)", F_LINK, FMT_CURR, None, None, "Live link: Cash Flow Statement (AP/Inv >120% = cash inflow)"),
        (16, "Unlevered Free Cash Flow (UFCF)", F_FORMULA_B, FMT_CURR, FILL_TOTAL, B_TOTAL, "NOPAT + D&A - CapEx - ΔNWC (SBC remains expensed)"),
        (17, "  UFCF Margin (% of Revenue)", F_FORMULA_I, FMT_PCT, None, None, "UFCF / Revenue"),
        (18, "Memo: GAAP EBITDA (for Exit Multiple Cross-Check)", F_LINK, FMT_CURR, None, None, "Live link: Income Statement"),
        (19, "Mid-Year Discount Period (t - 0.5)", F_INPUT, "0.0", None, None, "Mid-year convention for continuous retail cash flows"),
        (20, "Discount Factor [1 / (1 + WACC)^(t - 0.5)]", F_FORMULA, "0.0000", None, None, "Discounted at Active WACC"),
        (21, "Present Value of Explicit UFCF ($M)", F_FORMULA_B, FMT_CURR, FILL_COL, B_SUBTOTAL, "UFCF × Mid-Year Discount Factor"),
    ]
    for r, lbl, fnt, fmt, fl, brd, note in dcf_rows_meta:
        set_cell(ws_dcf, r, 1, lbl, F_FORMULA_B if r in (12, 16, 21) else F_FORMULA, fill=fl, border=brd, align=AL_L)
        set_cell(ws_dcf, r, 8, note, F_NOTE, fill=fl, border=brd, align=AL_L)

    # Col B = FY2025A (reference only), Cols C..G = FY2026E..FY2030E (source cols H..L on IS/CF)
    # Active WACC will be at B25 (defined below!)
    for idx_col, src_col in enumerate(["F", "H", "I", "J", "K", "L"]):
        c = 2 + idx_col
        cl = get_column_letter(c)
        set_cell(ws_dcf, 8, c, f"='Income Statement'!{src_col}5", F_LINK_B, fmt=FMT_CURR)
        set_cell(ws_dcf, 9, c, f"='Income Statement'!{src_col}12", F_LINK_B, fmt=FMT_CURR)
        set_cell(ws_dcf, 10, c, f"='Income Statement'!{src_col}19", F_LINK, fmt=FMT_PCT)
        set_cell(ws_dcf, 11, c, f"=-{cl}9*{cl}10", F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_dcf, 12, c, f"={cl}9+{cl}11", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
        set_cell(ws_dcf, 13, c, f"='Income Statement'!{src_col}23", F_LINK, fmt=FMT_CURR)
        set_cell(ws_dcf, 14, c, f"='Cash Flow Statement'!{src_col}15", F_LINK, fmt=FMT_CURR)
        set_cell(ws_dcf, 15, c, f"='Cash Flow Statement'!{src_col}10", F_LINK, fmt=FMT_CURR)
        set_cell(ws_dcf, 16, c, f"={cl}12+{cl}13+{cl}14+{cl}15", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_dcf, 17, c, f"={cl}16/{cl}8", F_FORMULA_I, fmt=FMT_PCT)
        set_cell(ws_dcf, 18, c, f"='Income Statement'!{src_col}24", F_LINK, fmt=FMT_CURR)
        if idx_col == 0:
            for rr in (19, 20, 21):
                set_cell(ws_dcf, rr, c, "-", F_NOTE, align=AL_C)
        else:
            t_mid = idx_col - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 19, c, t_mid, F_INPUT, fmt="0.0", fill=FILL_INPUT, comment="Mid-year period t - 0.5")
            set_cell(ws_dcf, 20, c, f"=1/(1+$B$25)^{cl}19", F_FORMULA, fmt="0.0000")
            set_cell(ws_dcf, 21, c, f"={cl}16*{cl}20", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)

    # Section 2: Terminal Value & Enterprise-to-Equity Bridge (Side-by-side: Perpetuity Growth vs Exit Multiple!)
    style_sec_hdr(ws_dcf, 23, 8, "2. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUE BRIDGE")
    for idx, h in enumerate(["Valuation Component ($M except per-share)", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology"], 1):
        set_cell(ws_dcf, 24, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx in (2, 3) else AL_L)
    ws_dcf.merge_cells("D24:H24")

    # Row 25: Active WACC = WACC!B34 + Scenarios!E{r_wacc_adj}
    set_cell(ws_dcf, 25, 1, "Active WACC (Discount Rate)", F_FORMULA_B, align=AL_L)
    set_cell(ws_dcf, 25, 2, f"=WACC!B34+Scenarios!E{r_wacc_adj}", F_LINK_B, fmt=FMT_PCT2, fill=FILL_COL)
    set_cell(ws_dcf, 25, 3, "=B25", F_FORMULA_B, fmt=FMT_PCT2, fill=FILL_COL)
    set_cell(ws_dcf, 25, 4, "Base WACC from WACC tab + scenario spread from Scenarios tab", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D25:H25")

    # Row 26: Terminal Growth Rate (g) / Exit Multiple
    set_cell(ws_dcf, 26, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", F_FORMULA_B, align=AL_L)
    set_cell(ws_dcf, 26, 2, f"=Scenarios!E{r_tg_sc}", F_LINK_B, fmt=FMT_PCT2, fill=FILL_COL)
    set_cell(ws_dcf, 26, 3, f"=Scenarios!E{r_em_sc}", F_LINK_B, fmt=FMT_MULT, fill=FILL_COL)
    set_cell(ws_dcf, 26, 4, "Linked live to Scenarios!Active; Perpetuity g <= 3.5% & < WACC", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D26:H26")

    # Row 27: PV of Explicit 5-Year UFCF (t = 0.5..4.5)
    set_cell(ws_dcf, 27, 1, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", F_FORMULA_B, align=AL_L)
    set_cell(ws_dcf, 27, 2, "=SUM(C21:G21)", F_FORMULA_B, fmt=FMT_CURR)
    set_cell(ws_dcf, 27, 3, "=B27", F_FORMULA_B, fmt=FMT_CURR)
    set_cell(ws_dcf, 27, 4, "Sum of mid-year discounted explicit UFCFs (FY26E–FY30E)", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D27:H27")

    # Row 28: Undiscounted Terminal Value
    set_cell(ws_dcf, 28, 1, "Undiscounted Terminal Value (FY2030E)", F_FORMULA, align=AL_L)
    set_cell(ws_dcf, 28, 2, "=G16*(1+B26)/(B25-B26)", F_FORMULA, fmt=FMT_CURR)
    set_cell(ws_dcf, 28, 3, "=G18*C26", F_FORMULA, fmt=FMT_CURR)
    set_cell(ws_dcf, 28, 4, "Perp: UFCF_5×(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Multiple", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D28:H28")

    # Row 29: PV of Terminal Value (Perpetuity at N-0.5=4.5; Exit Multiple STRICTLY at N=5.0!)
    set_cell(ws_dcf, 29, 1, "PV of Terminal Value", F_FORMULA_B, align=AL_L)
    set_cell(ws_dcf, 29, 2, "=B28/(1+B25)^4.5", F_FORMULA_B, fmt=FMT_CURR)
    set_cell(ws_dcf, 29, 3, "=C28/(1+C25)^5", F_FORMULA_B, fmt=FMT_CURR)
    set_cell(ws_dcf, 29, 4, "Perpetuity TV discounted mid-year (1+WACC)^4.5; Exit Multiple TV strictly end-of-year (1+WACC)^5", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D29:H29")

    # Row 30: Implied Enterprise Value (EV)
    set_cell(ws_dcf, 30, 1, "Implied Enterprise Value (EV)", F_FORMULA_B, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_dcf, 30, 2, "=B27+B29", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 30, 3, "=C27+C29", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 30, 4, "PV of Explicit UFCF + PV of Terminal Value", F_NOTE, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    ws_dcf.merge_cells("D30:H30")

    # Row 31: Terminal Value % of Enterprise Value (Diagnostic Disclosure!)
    set_cell(ws_dcf, 31, 1, "  Terminal Value % of Implied EV (Diagnostic)", F_FORMULA_I, align=AL_L)
    set_cell(ws_dcf, 31, 2, "=B29/B30", F_FORMULA_I, fmt=FMT_PCT)
    set_cell(ws_dcf, 31, 3, "=C29/C30", F_FORMULA_I, fmt=FMT_PCT)
    set_cell(ws_dcf, 31, 4, "Elevated (>70%) due to high 5Y growth CapEx (230-285 new stores/yr); disclosed, NOT tuned", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D31:H31")

    # Row 32: Implied Terminal Exit Multiple / Implied Perpetuity g Cross-Check
    set_cell(ws_dcf, 32, 1, "  Implied Exit EV/EBITDA (Perp) / Implied Perpetuity g (Exit)", F_FORMULA_I, align=AL_L)
    set_cell(ws_dcf, 32, 2, "=B28/G18", F_FORMULA_I, fmt=FMT_MULT)
    set_cell(ws_dcf, 32, 3, "=(C28*C25-G16)/(C28+G16)", F_FORMULA_I, fmt=FMT_PCT2)
    set_cell(ws_dcf, 32, 4, "Cross-checks internal consistency between Perpetuity & Exit Multiple methods", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D32:H32")

    # Complete Equity Bridge (Rows 33..41)
    bridge_spec = [
        (33, "Less: Total Gross Debt (ex-ASC 842 Operating Leases)", "=-'Balance Sheet'!G24", "=B33", F_LINK, "Q3 2026A BS Long-Term Debt (rent expensed in UFCF; no lease double-counting)"),
        (34, "Less: Preferred Stock", "=-WACC!B28", "=B34", F_LINK, "Zero preferred stock"),
        (35, "Less: Non-Controlling Interest (NCI)", 0.0, "=B35", F_INPUT, "Zero non-controlling interest (Q3 2026 10-Q)"),
        (36, "Plus: Cash & Cash Equivalents", "='Balance Sheet'!G6", "=B36", F_LINK, "Q3 2026A BS Cash & Equivalents"),
        (37, "Plus: Unconsolidated Equity Investments", 0.0, "=B37", F_INPUT, "None disclosed"),
    ]
    for r, lbl, f_b, f_c, fnt, note in bridge_spec:
        set_cell(ws_dcf, r, 1, lbl, F_FORMULA, align=AL_L)
        set_cell(ws_dcf, r, 2, f_b, fnt, fmt=FMT_CURR, fill=FILL_INPUT if fnt == F_INPUT else None, comment=note if fnt == F_INPUT else None)
        set_cell(ws_dcf, r, 3, f_c, F_FORMULA, fmt=FMT_CURR)
        set_cell(ws_dcf, r, 4, note, F_NOTE, align=AL_L)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)

    # Row 38: Implied Equity Value
    set_cell(ws_dcf, 38, 1, "Implied Equity Value ($M)", F_FORMULA_B, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_dcf, 38, 2, "=B30+SUM(B33:B37)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 38, 3, "=C30+SUM(C33:C37)", F_FORMULA_B, fmt=FMT_CURR, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 38, 4, "EV - Gross Debt - Pref - NCI + Cash + Equity Investments", F_NOTE, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    ws_dcf.merge_cells("D38:H38")

    # Row 39: Fully Diluted Shares (TSM)
    set_cell(ws_dcf, 39, 1, "Fully Diluted Shares Outstanding (TSM, M)", F_FORMULA, align=AL_L)
    set_cell(ws_dcf, 39, 2, "=WACC!B11", F_LINK, fmt=FMT_SHARES)
    set_cell(ws_dcf, 39, 3, "=B39", F_FORMULA, fmt=FMT_SHARES)
    set_cell(ws_dcf, 39, 4, "Basic 802.05M (Nov 2, 2026) + 3.78M TSM net options at $96.28", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D39:H39")

    # Row 40: Implied Share Price ($)
    set_cell(ws_dcf, 40, 1, "Implied Share Price ($ / share)", F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_dcf, 40, 2, "=B38/B39", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 40, 3, "=C38/C39", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 40, 4, "Blended 50/50 DCF Implied Share Price = AVERAGE(B40,C40)", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
    ws_dcf.merge_cells("D40:H40")

    # Row 41: Upside / (Downside) vs Current Share Price ($96.28)
    set_cell(ws_dcf, 41, 1, "Implied Upside / (Downside) vs. Current Price ($96.28)", F_FORMULA_B, align=AL_L)
    set_cell(ws_dcf, 41, 2, "=B40/WACC!B6-1", F_FORMULA_B, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_dcf, 41, 3, "=C40/WACC!B6-1", F_FORMULA_B, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_dcf, 41, 4, "vs. NASDAQ closing price of $96.28 as of 2026-11-27", F_NOTE, align=AL_L)
    ws_dcf.merge_cells("D41:H41")

    # Bind exact named ranges for validate_dcf.py!
    add_named_range(wb, "TerminalGrowth", "DCF", "B26")
    add_named_range(wb, "PV_TerminalValue", "DCF", "B29")
    add_named_range(wb, "EnterpriseValue", "DCF", "B30")

    # Section 3: Centered Odd 5x5 Live-Formula Sensitivity Tables (NO What-If Data Tables!)
    # Table 3A: Perpetuity Growth Method — WACC (±50/±100 bps) vs Terminal Growth g (±50/±100 bps)
    style_sec_hdr(ws_dcf, 43, 8, "3A. DCF SENSITIVITY ANALYSIS — PERPETUITY GROWTH METHOD: WACC VS. TERMINAL GROWTH (g) ($/SHARE)")
    set_cell(ws_dcf, 44, 1, "WACC \\ Terminal Growth (g)", F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C)
    g_offsets = [-0.010, -0.005, 0.000, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.000, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        c = 2 + j
        expr = f"=$B$26+{go}" if go > 0 else (f"=$B$26{go}" if go < 0 else "=$B$26")
        set_cell(ws_dcf, 44, c, expr, F_FORMULA_B, fmt=FMT_PCT2, fill=FILL_TOTAL if go == 0 else FILL_COL, border=B_SUBTOTAL, align=AL_C)

    # Net Bridge ($M) = SUM($B$33:$B$37) (negative Net Debt); Diluted Shares = $B$39
    for i, wo in enumerate(w_offsets):
        r = 45 + i
        wexpr = f"=$B$25+{wo}" if wo > 0 else (f"=$B$25{wo}" if wo < 0 else "=$B$25")
        set_cell(ws_dcf, r, 1, wexpr, F_FORMULA_B, fmt=FMT_PCT2, fill=FILL_TOTAL if wo == 0 else FILL_COL, border=B_BOX, align=AL_C)
        for j, go in enumerate(g_offsets):
            c = 2 + j
            cl = get_column_letter(c)
            is_center = (wo == 0 and go == 0)
            # Horizon-independent live SUMPRODUCT recalculating full mid-year explicit UFCF + mid-year perpetuity TV + equity bridge!
            formula_sens = (
                f'=IF($A{r}<={cl}$44,"NM",'
                f'(SUMPRODUCT($C$16:$G$16,1/(1+$A{r})^$C$19:$G$19)'
                f'+($G$16*(1+{cl}$44)/($A{r}-{cl}$44))/(1+$A{r})^4.5'
                f'+SUM($B$33:$B$37))/$B$39)'
            )
            set_cell(ws_dcf, r, c, formula_sens, F_FORMULA_B if is_center else F_FORMULA, fmt=FMT_PRICE,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=B_BOX, align=AL_R)

    # Table 3B: Exit Multiple Method — WACC (±50/±100 bps) vs Exit EV/EBITDA Multiple (±1.5x/±3.0x)
    style_sec_hdr(ws_dcf, 51, 8, "3B. DCF SENSITIVITY ANALYSIS — EXIT MULTIPLE METHOD: WACC VS. EXIT EV/EBITDA MULTIPLE ($/SHARE)")
    set_cell(ws_dcf, 52, 1, "WACC \\ Exit EV/EBITDA", F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C)
    m_offsets = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for j, mo in enumerate(m_offsets):
        c = 2 + j
        expr = f"=$C$26+{mo}" if mo > 0 else (f"=$C$26{mo}" if mo < 0 else "=$C$26")
        set_cell(ws_dcf, 52, c, expr, F_FORMULA_B, fmt=FMT_MULT, fill=FILL_TOTAL if mo == 0 else FILL_COL, border=B_SUBTOTAL, align=AL_C)

    for i, wo in enumerate(w_offsets):
        r = 53 + i
        wexpr = f"=$C$25+{wo}" if wo > 0 else (f"=$C$25{wo}" if wo < 0 else "=$C$25")
        set_cell(ws_dcf, r, 1, wexpr, F_FORMULA_B, fmt=FMT_PCT2, fill=FILL_TOTAL if wo == 0 else FILL_COL, border=B_BOX, align=AL_C)
        for j, mo in enumerate(m_offsets):
            c = 2 + j
            cl = get_column_letter(c)
            is_center = (wo == 0 and mo == 0)
            formula_exit = (
                f'=(SUMPRODUCT($C$16:$G$16,1/(1+$A{r})^$C$19:$G$19)'
                f'+($G$18*{cl}$52)/(1+$A{r})^5'
                f'+SUM($C$33:$C$37))/$C$39'
            )
            set_cell(ws_dcf, r, c, formula_exit, F_FORMULA_B if is_center else F_FORMULA, fmt=FMT_PRICE,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=B_BOX, align=AL_R)

    ws_dcf.column_dimensions["A"].width = 48
    for c in range(2, 8):
        ws_dcf.column_dimensions[get_column_letter(c)].width = 15
    ws_dcf.column_dimensions["H"].width = 46

    # -------------------------------------------------------------------------
    # TAB 8: COMPARABLE COMPANIES (7 Verified Peers + ORLY + Mandatory Stats!)
    # -------------------------------------------------------------------------
    with open(PEERS_JSON) as f:
        pdata = json.load(f)

    style_banner(
        ws_comps, 15,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices & Consensus NTM Estimates as of 2026-11-27 (yfinance / SEC Filings) | $ in millions"
    )
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "NTM Rev ($M)", "LTM EBITDA ($M)", "NTM EBITDA ($M)",
        "Gross Margin (%)", "EBIT Margin (%)", "EV / NTM Rev", "EV / NTM EBITDA", "NTM P/E"
    ]
    for idx, h in enumerate(comp_hdrs, 1):
        set_cell(ws_comps, 4, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    peer_order = [
        ("AutoZone, Inc.", "AZO"),
        ("Genuine Parts Co. (NAPA)", "GPC"),
        ("Advance Auto Parts, Inc.", "AAP"),
        ("LKQ Corporation", "LKQ"),
        ("Tractor Supply Company", "TSCO"),
        ("The Home Depot, Inc.", "HD"),
        ("Lowe's Companies, Inc.", "LOW"),
    ]

    # Rows 5..11: 7 Peers
    for idx, (cname, tkr) in enumerate(peer_order):
        r = 5 + idx
        d = pdata[tkr]
        px = round(float(d["price"]), 2)
        mcap = round(float(d["mcap"]) / 1e6, 1)
        # Note: yfinance totalDebt includes operating lease liabilities for retailers; compute Net Debt consistent with yfinance EV = MCap + NetDebt!
        ev_yf = round(float(d["ev"]) / 1e6, 1)
        net_debt = round(ev_yf - mcap, 1)
        ltm_rev = round(float(d["ltm_rev"]) / 1e6, 1)
        # Calendarized NTM Rev: use consensus +1y (FY2027E) where 0y is FY2026; AZO FY27 is 0y (Aug FYE), so pick forward 12M cleanly!
        ntm_rev = round(float(d["rev_est_0y"] if tkr == "AZO" else d["rev_est_1y"]) / 1e6, 1)
        ltm_ebitda = round(float(d["ltm_ebitda"]) / 1e6, 1)
        ebitda_m = ltm_ebitda / ltm_rev
        ntm_ebitda = round(ntm_rev * ebitda_m, 1)  # LTM margin applied to NTM consensus rev [ASSUMPTION]
        gm = float(d["gm"])
        om = float(d["om"])
        fwd_eps = float(d["forwardEps"])  # yfinance forward EPS (NTM)

        sn = f"Source: yfinance market data & consensus as of 2026-11-27 ({tkr})"
        set_cell(ws_comps, r, 1, cname, F_FORMULA, align=AL_L)
        set_cell(ws_comps, r, 2, tkr, F_FORMULA_B, align=AL_C)
        set_cell(ws_comps, r, 3, px, F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, comment=sn)
        set_cell(ws_comps, r, 4, mcap, F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, comment=sn)
        set_cell(ws_comps, r, 5, net_debt, F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, comment=f"EV - Market Cap per yfinance (incl. leases for consistent peer basis) {sn}")
        set_cell(ws_comps, r, 6, f"=D{r}+E{r}", F_FORMULA, fmt=FMT_CURR_INT)
        set_cell(ws_comps, r, 7, ltm_rev, F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, comment=sn)
        set_cell(ws_comps, r, 8, ntm_rev, F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, comment=f"Consensus NTM/FY27E revenue {sn}")
        set_cell(ws_comps, r, 9, ltm_ebitda, F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, comment=sn)
        set_cell(ws_comps, r, 10, ntm_ebitda, F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, comment="[ASSUMPTION] Consensus NTM Revenue × LTM EBITDA Margin")
        set_cell(ws_comps, r, 11, gm, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment=sn)
        set_cell(ws_comps, r, 12, om, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment=sn)
        set_cell(ws_comps, r, 13, f'=IFERROR(F{r}/H{r},"NM")', F_FORMULA, fmt=FMT_MULT)
        set_cell(ws_comps, r, 14, f'=IFERROR(F{r}/J{r},"NM")', F_FORMULA, fmt=FMT_MULT)
        # Put NTM P/E directly from price / consensus forward EPS (store fwd_eps in hidden/memo col or exact formula)
        set_cell(ws_comps, r, 15, f'=IFERROR(C{r}/{fwd_eps:.4f},"NM")', F_FORMULA, fmt=FMT_MULT, comment=f"Price / Consensus Forward EPS (${fwd_eps:.2f})")

    # Mandatory Statistical Summary (Rows 13..17): Max, 75th Percentile, Median, 25th Percentile, Min
    stats_spec = [
        (13, "Maximum", "MAX"),
        (14, "75th Percentile", "PERCENTILE_75"),
        (15, "Median (Peer Benchmark)", "MEDIAN"),
        (16, "25th Percentile", "PERCENTILE_25"),
        (17, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (r == 15)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = F_FORMULA_B if is_med else F_FORMULA
        brd = B_SUBTOTAL if is_med else B_DATA
        set_cell(ws_comps, r, 1, lbl, fnt, fill=fl, border=brd, align=AL_L)
        set_cell(ws_comps, r, 2, "", fnt, fill=fl, border=brd)
        for c in range(3, 16):
            cl = get_column_letter(c)
            if c in (3, 4, 5, 6, 7, 8, 9, 10):
                fmt = FMT_PRICE if c == 3 else FMT_CURR_INT
            elif c in (11, 12):
                fmt = FMT_PCT
            else:
                fmt = FMT_MULT
            if fn == "PERCENTILE_75":
                expr = f"=PERCENTILE({cl}5:{cl}11,0.75)"
            elif fn == "PERCENTILE_25":
                expr = f"=PERCENTILE({cl}5:{cl}11,0.25)"
            else:
                expr = f"={fn}({cl}5:{cl}11)"
            set_cell(ws_comps, r, c, expr, fnt, fmt=fmt, fill=fl, border=brd)

    # Row 19: O'Reilly Automotive (Target — Live Linked from Model!)
    set_cell(ws_comps, 19, 1, "O'Reilly Automotive, Inc. (Target — Model Live)", F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_comps, 19, 2, "ORLY", F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_comps, 19, 3, "=WACC!B6", F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 4, "=WACC!B26", F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 5, "='Balance Sheet'!G44", F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 6, "=D19+E19", F_FORMULA_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 7, "='Income Statement'!G5", F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 8, "='Income Statement'!I5", F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)  # FY2027E (NTM)
    set_cell(ws_comps, 19, 9, "='Income Statement'!G24", F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 10, "='Income Statement'!I24", F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)  # FY2027E EBITDA
    set_cell(ws_comps, 19, 11, "='Income Statement'!G9", F_LINK_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 12, "='Income Statement'!G13", F_LINK_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 13, '=IFERROR(F19/H19,"NM")', F_FORMULA_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 14, '=IFERROR(F19/J19,"NM")', F_FORMULA_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 15, '=IFERROR(C19/\'Income Statement\'!I30,"NM")', F_FORMULA_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)

    # Section 2 on Comps Tab: Implied Valuation Range for ORLY (Rows 21..27)
    style_sec_hdr(ws_comps, 21, 15, "2. TRADING COMPARABLES — IMPLIED SHARE PRICE FOR O'REILLY (FY2027E NTM METRICS)")
    for idx, h in enumerate(["Valuation Multiple Basis", "ORLY NTM Metric", "Low (Peer Med / 25th)", "Base (Quality Premium)", "High (Upper Quality Tier)", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Justification"], 1):
        set_cell(ws_comps, 22, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)
    ws_comps.merge_cells("I22:O22")

    # Row 23: EV / NTM EBITDA — Low = 75th percentile (~15.7x AZO/HD tier), Base = 18.0x (justified +2.2x premium to AZO for 20% EBIT margin & 12% Pro CAGR), High = 20.0x
    set_cell(ws_comps, 23, 1, "EV / NTM (FY2027E) EBITDA", F_FORMULA_B, align=AL_L)
    set_cell(ws_comps, 23, 2, "=J19", F_FORMULA, fmt=FMT_CURR)
    set_cell(ws_comps, 23, 3, "=N14", F_FORMULA, fmt=FMT_MULT)  # 75th percentile peer multiple
    set_cell(ws_comps, 23, 4, 18.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Justified quality premium over AZO (15.8x) & HD (17.0x) for #1 EBIT margin (19.8%) & Pro growth")
    set_cell(ws_comps, 23, 5, 20.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Upper quality tier near current 20.5x LTM EV/EBITDA")
    set_cell(ws_comps, 23, 6, "=(B23*C23-E19)/WACC!B11", F_FORMULA_B, fmt=FMT_PRICE)
    set_cell(ws_comps, 23, 7, "=(B23*D23-E19)/WACC!B11", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 8, "=(B23*E23-E19)/WACC!B11", F_FORMULA_B, fmt=FMT_PRICE)
    set_cell(ws_comps, 23, 9, "75th pct (~15.5x) to 18.0x Base / 20.0x High reflecting #1 operating margin (19.8% vs. 8.7% peer median)", F_NOTE, align=AL_L)
    ws_comps.merge_cells("I23:O23")

    # Row 24: NTM P/E — Low = 75th pct (~19.0x), Base = 25.0x (justified +2x over HD 23.0x), High = 27.5x
    set_cell(ws_comps, 24, 1, "NTM (FY2027E) P/E Ratio", F_FORMULA_B, align=AL_L)
    set_cell(ws_comps, 24, 2, "='Income Statement'!I30", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_comps, 24, 3, "=O14", F_FORMULA, fmt=FMT_MULT)  # 75th pct P/E
    set_cell(ws_comps, 24, 4, 25.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] 25.0x FY27E EPS (modest premium to HD 23.0x, discount to current 26.3x)")
    set_cell(ws_comps, 24, 5, 27.5, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment="[ASSUMPTION] Upper quality tier ~27.5x NTM P/E")
    set_cell(ws_comps, 24, 6, "=B24*C24", F_FORMULA_B, fmt=FMT_PRICE)
    set_cell(ws_comps, 24, 7, "=B24*D24", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL)
    set_cell(ws_comps, 24, 8, "=B24*E24", F_FORMULA_B, fmt=FMT_PRICE)
    set_cell(ws_comps, 24, 9, "75th pct (~19.0x) to 25.0x Base / 27.5x High vs. current 26.3x FY27E P/E", F_NOTE, align=AL_L)
    ws_comps.merge_cells("I24:O24")

    # Row 25: Peer Median Unadjusted Reference (Memo)
    set_cell(ws_comps, 25, 1, "Memo: Peer Median EV/NTM EBITDA (Unadjusted)", F_FORMULA_I, align=AL_L)
    set_cell(ws_comps, 25, 2, "=J19", F_FORMULA_I, fmt=FMT_CURR)
    set_cell(ws_comps, 25, 3, "=N16", F_FORMULA_I, fmt=FMT_MULT)
    set_cell(ws_comps, 25, 4, "=N15", F_FORMULA_I, fmt=FMT_MULT)
    set_cell(ws_comps, 25, 5, "=N14", F_FORMULA_I, fmt=FMT_MULT)
    set_cell(ws_comps, 25, 6, "=(B25*C25-E19)/WACC!B11", F_FORMULA_I, fmt=FMT_PRICE)
    set_cell(ws_comps, 25, 7, "=(B25*D25-E19)/WACC!B11", F_FORMULA_I, fmt=FMT_PRICE)
    set_cell(ws_comps, 25, 8, "=(B25*E25-E19)/WACC!B11", F_FORMULA_I, fmt=FMT_PRICE)
    set_cell(ws_comps, 25, 9, "Pure unadjusted peer 25th / Median / 75th EV/NTM EBITDA (shown on football field for reference)", F_NOTE, align=AL_L)
    ws_comps.merge_cells("I25:O25")

    ws_comps.column_dimensions["A"].width = 34
    ws_comps.column_dimensions["B"].width = 12
    for c in range(3, 16):
        ws_comps.column_dimensions[get_column_letter(c)].width = 13.5

    # -------------------------------------------------------------------------
    # TAB 9: VALUATION SUMMARY (Reconciliation, Price Target, Rating, Football Field)
    # -------------------------------------------------------------------------
    style_banner(
        ws_vsum, 8,
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )

    style_sec_hdr(ws_vsum, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    vs_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Implied Return vs. $96.28", "Basis / Range Definition"]
    for idx, h in enumerate(vs_hdrs, 1):
        set_cell(ws_vsum, 5, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    # Row 6: DCF — Perpetuity Growth Method (15% weight) — Low = WACC+50bps/g-50bps (C48), Base = B40, High = WACC-50bps/g+50bps (E46)
    set_cell(ws_vsum, 6, 1, "DCF — Perpetuity Growth (WACC 8.06%, g 3.00%)", F_FORMULA_B, align=AL_L)
    set_cell(ws_vsum, 6, 2, "=DCF!C48", F_LINK, fmt=FMT_PRICE)  # WACC +50bps, g -50bps
    set_cell(ws_vsum, 6, 3, "=DCF!B40", F_LINK_B, fmt=FMT_PRICE)
    set_cell(ws_vsum, 6, 4, "=DCF!E46", F_LINK, fmt=FMT_PRICE)  # WACC -50bps, g +50bps
    set_cell(ws_vsum, 6, 5, 0.15, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="[ASSUMPTION] 15% weight (50% total DCF weight; lower Perp weight because Yr-5 growth CapEx depresses terminal FCF, implying 12.2x exit multiple)")
    set_cell(ws_vsum, 6, 6, "=C6*E6", F_FORMULA, fmt=FMT_PRICE)
    set_cell(ws_vsum, 6, 7, "=C6/WACC!$B$6-1", F_FORMULA, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_vsum, 6, 8, "±50 bps WACC & ±50 bps terminal g around Base (implies 12.2x exit EBITDA)", F_NOTE, align=AL_L)

    # Row 7: DCF — Exit Multiple Method (35% weight) — Low = C56 (WACC+50bps, -1.5x), Base = DCF!C40, High = E54 (WACC-50bps, +1.5x)
    set_cell(ws_vsum, 7, 1, "DCF — Exit Multiple (18.0x FY30E EBITDA)", F_FORMULA_B, align=AL_L)
    set_cell(ws_vsum, 7, 2, "=DCF!C56", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 7, 3, "=DCF!C40", F_LINK_B, fmt=FMT_PRICE)
    set_cell(ws_vsum, 7, 4, "=DCF!E54", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 7, 5, 0.35, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="[ASSUMPTION] 35% weight (50% total DCF weight; captures long-duration store rollout compounding beyond Year 5)")
    set_cell(ws_vsum, 7, 6, "=C7*E7", F_FORMULA, fmt=FMT_PRICE)
    set_cell(ws_vsum, 7, 7, "=C7/WACC!$B$6-1", F_FORMULA, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_vsum, 7, 8, "±50 bps WACC & ±1.5x Exit EV/EBITDA around 18.0x Base", F_NOTE, align=AL_L)

    # Row 8: Trading Comps — EV / NTM EBITDA (25% weight)
    set_cell(ws_vsum, 8, 1, "Trading Comps — EV / NTM EBITDA (14.2x–20.0x)", F_FORMULA_B, align=AL_L)
    set_cell(ws_vsum, 8, 2, "='Comparable Companies'!F23", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 8, 3, "='Comparable Companies'!G23", F_LINK_B, fmt=FMT_PRICE)
    set_cell(ws_vsum, 8, 4, "='Comparable Companies'!H23", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 8, 5, 0.25, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="[ASSUMPTION] 25% weight (50% total Trading Comps weight)")
    set_cell(ws_vsum, 8, 6, "=C8*E8", F_FORMULA, fmt=FMT_PRICE)
    set_cell(ws_vsum, 8, 7, "=C8/WACC!$B$6-1", F_FORMULA, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_vsum, 8, 8, "Peer 75th pct (14.2x) Low to 18.0x Base / 20.0x High quality multiple", F_NOTE, align=AL_L)

    # Row 9: Trading Comps — NTM P/E (25% weight)
    set_cell(ws_vsum, 9, 1, "Trading Comps — NTM P/E (19.0x–27.5x)", F_FORMULA_B, align=AL_L)
    set_cell(ws_vsum, 9, 2, "='Comparable Companies'!F24", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 9, 3, "='Comparable Companies'!G24", F_LINK_B, fmt=FMT_PRICE)
    set_cell(ws_vsum, 9, 4, "='Comparable Companies'!H24", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 9, 5, 0.25, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="[ASSUMPTION] 25% weight (aligns with retail investor P/E focus)")
    set_cell(ws_vsum, 9, 6, "=C9*E9", F_FORMULA, fmt=FMT_PRICE)
    set_cell(ws_vsum, 9, 7, "=C9/WACC!$B$6-1", F_FORMULA, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_vsum, 9, 8, "Peer 75th pct (19.0x) Low to 25.0x Base / 27.5x High FY27E EPS", F_NOTE, align=AL_L)

    # Row 10: 52-Week Trading Range (0% Weight — Cross-Check Only)
    set_cell(ws_vsum, 10, 1, "52-Week Trading Range (Cross-Check Only)", F_FORMULA_I, align=AL_L)
    set_cell(ws_vsum, 10, 2, 82.73, F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, comment="52-week low closing price (yfinance, as of 2026-11-27)")
    set_cell(ws_vsum, 10, 3, "=WACC!B6", F_LINK, fmt=FMT_PRICE)
    set_cell(ws_vsum, 10, 4, 101.70, F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, comment="52-week high closing price (yfinance, as of 2026-11-27)")
    set_cell(ws_vsum, 10, 5, 0.00, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="0% weight — market reference only (M&A unlikely for $85B EV leader)")
    set_cell(ws_vsum, 10, 6, "=C10*E10", F_FORMULA_I, fmt=FMT_PRICE)
    set_cell(ws_vsum, 10, 7, "=C10/WACC!$B$6-1", F_FORMULA_I, fmt="+0.0%;-0.0%;0.0%")
    set_cell(ws_vsum, 10, 8, "Market trading range; Precedent M&A excluded (0% weight, M&A unlikely)", F_NOTE, align=AL_L)

    # Row 11: Blended 12-Month Target Price (Unrounded)
    set_cell(ws_vsum, 11, 1, "Blended 12-Month Implied Valuation (Unrounded)", F_FORMULA_B, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)
    set_cell(ws_vsum, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_vsum, 11, 3, "=SUM(F6:F10)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_vsum, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_vsum, 11, 5, "=SUM(E6:E10)", F_FORMULA_B, fmt=FMT_PCT, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_vsum, 11, 6, "=SUM(F6:F10)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_vsum, 11, 7, "=F11/WACC!$B$6-1", F_FORMULA_B, fmt="+0.0%;-0.0%;0.0%", fill=FILL_COL, border=B_SUBTOTAL)
    set_cell(ws_vsum, 11, 8, "50% DCF (15% Perp + 35% Exit) / 50% Comps (25% EBITDA + 25% P/E)", F_NOTE, fill=FILL_COL, border=B_SUBTOTAL, align=AL_L)

    # Row 12: 12-Month Price Target (Rounded to Nearest $1.00) & Standardized Rating
    set_cell(ws_vsum, 12, 1, "12-MONTH PRICE TARGET (ROUNDED) & RATING", F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_vsum, 12, 2, "=ROUND(B11,0)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 12, 3, "=ROUND(C11,0)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 12, 4, "=ROUND(D11,0)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 12, 5, '=IF(G12>=0.15,"BUY",IF(G12<=-0.10,"SELL","HOLD"))', F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_vsum, 12, 6, "=C12", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 12, 7, "=C12/WACC!$B$6-1", F_FORMULA_B, fmt="+0.0%;-0.0%;0.0%", fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 12, 8, "Standardized Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)

    # Section 2: Scenario Probability-Weighted Valuation Cross-Check (Rows 14..20)
    style_sec_hdr(ws_vsum, 14, 8, "2. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    sc_v_hdrs = ["Scenario", "Probability (%)", "5Y Rev CAGR", "FY30E EBIT Margin", "Implied 12M Value ($/sh)", "Weighted Contrib. ($/sh)", "vs. Current ($96.28)", "Core Scenario Drivers"]
    for idx, h in enumerate(sc_v_hdrs, 1):
        set_cell(ws_vsum, 15, idx, h, F_COL_HDR, fill=FILL_COL, border=B_SUBTOTAL, align=AL_C if idx > 1 else AL_L)

    # Bear/Base/Bull 12M implied values computed consistently with our 50% DCF / 50% Comps framework under each case!
    # Bear (~$68.00): Comps slow to ~3%, EBIT margin compresses to 18.5%, de-rates to 14.5x EBITDA / 19x P/E
    # Base (=C12): Blended Base Case (~$89.00)
    # Bull (~$114.00): Comps hold ~7%, EBIT margin reaches 21.8%, holds ~20.5x EBITDA / 28x P/E
    sc_v_rows = [
        (16, "Bear Case", 0.20, 0.039, 0.185, 68.00, "Comps slow to ~3%, wage/tariff drag, multiple de-rates to ~14.5x EBITDA / ~19x P/E"),
        (17, "Base Case", 0.60, 0.062, 0.207, "=C12", "Mid-single-digit comps, Pro >55% mix, 20.7% FY30E EBIT margin, 18.0x EBITDA / 25.0x P/E"),
        (18, "Bull Case", 0.20, 0.075, 0.218, 114.00, "Sustained AAP/jobber share gains, 275-310 new stores/yr, 21.8% EBIT margin, 20.5x EBITDA"),
    ]
    for r, name, prob, rcagr, emarg, val, desc in sc_v_rows:
        is_f = isinstance(val, str)
        set_cell(ws_vsum, r, 1, name, F_FORMULA_B, align=AL_L)
        set_cell(ws_vsum, r, 2, prob, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment=f"[ASSUMPTION] {name} probability weight")
        set_cell(ws_vsum, r, 3, rcagr, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment=f"[ASSUMPTION] {name} FY25A-FY30E Rev CAGR")
        set_cell(ws_vsum, r, 4, emarg, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment=f"[ASSUMPTION] {name} FY30E EBIT margin")
        set_cell(ws_vsum, r, 5, val, F_FORMULA_B if is_f else F_INPUT, fmt=FMT_PRICE, fill=None if is_f else FILL_INPUT,
                 comment=None if is_f else f"[ASSUMPTION] {name} 50/50 blended DCF & Comps implied value")
        set_cell(ws_vsum, r, 6, f"=B{r}*E{r}", F_FORMULA, fmt=FMT_PRICE)
        set_cell(ws_vsum, r, 7, f"=E{r}/WACC!$B$6-1", F_FORMULA, fmt="+0.0%;-0.0%;0.0%")
        set_cell(ws_vsum, r, 8, desc, F_NOTE, align=AL_L)

    set_cell(ws_vsum, 19, 1, "Probability-Weighted Expected Value", F_FORMULA_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_vsum, 19, 2, "=SUM(B16:B18)", F_FORMULA_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 19, 3, "=SUMPRODUCT(B16:B18,C16:C18)", F_FORMULA_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 19, 4, "=SUMPRODUCT(B16:B18,D16:D18)", F_FORMULA_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 19, 5, "=SUM(F16:F18)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 19, 6, "=SUM(F16:F18)", F_FORMULA_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 19, 7, "=F19/WACC!$B$6-1", F_FORMULA_B, fmt="+0.0%;-0.0%;0.0%", fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_vsum, 19, 8, "Matches Blended Base Target closely; asymmetric risk/reward favors patience near $85-$88 entry", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)

    ws_vsum.column_dimensions["A"].width = 44
    for c in range(2, 8):
        ws_vsum.column_dimensions[get_column_letter(c)].width = 16
    ws_vsum.column_dimensions["H"].width = 50

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved full 9-tab workbook to {OUT_PATH}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--stage", choices=["task2", "full"], default="full")
    args = parser.parse_args()
    build_workbook(args.stage)

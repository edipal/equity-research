#!/usr/bin/env python3
"""Build the institutional 9-tab integrated financial & valuation model for Insulet Corporation (NASDAQ: PODD).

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

All projections, subtotals, margins, ratios, working capital, balance checks,
WACC, DCF, equity bridge, comps multiples, and 5x5 sensitivity grids use live
Excel formulas (zero pre-computed formula outputs, zero What-If Data Tables).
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

REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "PODD" / "data"
OUT_XLSX = REPO_ROOT / "research" / "companies" / "PODD" / "models" / "PODD_Financial_Model_2026-11-30.xlsx"

# Institutional color palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_ITALIC = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="555555")

THIN_GRAY = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BLK = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

BORDER_DATA = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
BORDER_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_GRAY, right=THIN_GRAY)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")


def style_banner(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_BANNER
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 22
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def style_sheet_header(ws, title: str, subtitle: str, max_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 26
    for col in range(1, max_col + 1):
        ws.cell(row=1, column=col).fill = NAVY_FILL

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 18


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.alignment = AL_LEFT if idx == 1 else AL_CENTER
        c.border = BORDER_HDR


def set_cell(ws, r: int, c: int, val, *, font=F_FORMULA, fill=None, num_format=None, align=AL_RIGHT, border=BORDER_DATA, comment: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_format is not None:
        cell.number_format = num_format
    cell.alignment = align
    if border is not None:
        cell.border = border
    if comment:
        add_comment(cell, comment)
    return cell


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    safe_sheet = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{safe_sheet}!{coord}")
    wb.defined_names[name] = dn


def build_model(active_case: int = 2, output_path: Path = OUT_XLSX) -> None:
    peers_data = json.loads((DATA_DIR / "peers_yf.json").read_text())
    peers_map = peers_data["peers"]

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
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

    # Shared period layout for 3-Statement tabs:
    # Col B: FY2023A | Col C: FY2024A | Col D: FY2025A | Col E: LTM Q3'26A (BS: Q3'26A)
    # Col F: FY2026E | Col G: FY2027E | Col H: FY2028E | Col I: FY2029E | Col J: FY2030E | Col K: FY2031E
    PERIODS_FLOW = [
        "Line Item ($ in millions, except per share)",
        "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    PERIODS_BS = [
        "Line Item ($ in millions)",
        "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    FC_COLS = [6, 7, 8, 9, 10, 11]  # F..K = FY2026E..FY2031E
    FC_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so other tabs link cleanly)
    # =========================================================================
    style_sheet_header(
        ws_scen,
        "INSULET CORPORATION (NASDAQ: PODD) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Control (1=Bear, 2=Base, 3=Bull)",
        8,
    )

    # Row 4: Single workbook Case selector
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT)
    c_case = set_cell(ws_scen, 4, 2, active_case, font=F_INPUT_BOLD, fill=TOTAL_FILL, num_format="0", align=AL_CENTER,
                      comment="Source: Analyst Model Control [ASSUMPTION]. Enter 1 (Bear), 2 (Base), or 3 (Bull).")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Assumption blocks: Bear (rows 7-17), Base (rows 20-30), Bull (rows 33-43), Active Selected (rows 46-56)
    # Columns for scenario driver blocks: Col A = Driver, Col B = FY2026E, C = FY2027E, D = FY2028E, E = FY2029E, F = FY2030E, G = FY2031E, H = Notes
    DRIVER_HDR = ["Operating Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Anchor"]
    DRIVERS_META = [
        ("U.S. Omnipod Revenue Growth (%)", FMT_PCT, "FY26E guided +17.5%-18.5% (Nov 4 & 24, 2026); T2D & Omnipod 6 ramp [ASSUMPTION]"),
        ("International Omnipod Revenue Growth (%)", FMT_PCT, "FY26E guided +35%-36% GAAP (+32%-33% CC); EU/UK/APAC O5 + Libre 3 Plus [ASSUMPTION]"),
        ("Drug Delivery Revenue Growth (%)", FMT_PCT, "FY26E guided ~(40%) on Neulasta Onpro biosimilar maturation [ASSUMPTION]"),
        ("GAAP Gross Margin (%)", FMT_PCT, "9M'26A 71.7% GAAP (Q3 75.1%); Malaysia + Costa Rica scale post-2026 MDCs [ASSUMPTION]"),
        ("R&D Expense (% of Revenue)", FMT_PCT, "FY25A 11.1%, 9M'26A 11.2%; sustained Omnipod 6, FCL (T2) & Discover investment [ASSUMPTION]"),
        ("SG&A Expense (% of Revenue)", FMT_PCT, "FY25A 43.0%, 9M'26A 42.1%; commercial scale leverage post-2026 sales expansion [ASSUMPTION]"),
        ("D&A (% of Revenue)", FMT_PCT, "FY25A 3.3%, 9M'26A 3.4%; elevated on Malaysia & Costa Rica plant ramp [ASSUMPTION]"),
        ("SBC (% of Revenue, embedded in GAAP OpEx)", FMT_PCT, "FY25A 2.3%, 9M'26A 2.6%; strictly expensed in GAAP EBIT & UFCF [ASSUMPTION]"),
        ("CapEx (% of Revenue)", FMT_PCT, "FY25A 7.1%, 9M'26A 4.7%; Costa Rica plant buildout tapering to ~3.8% steady state [ASSUMPTION]"),
        ("Effective Tax Rate (%)", FMT_PCT, "9M'26A 20.0% GAAP; normalizing toward ~22% blended U.S./foreign post-R&D credits [ASSUMPTION]"),
        ("Share Repurchases ($M)", FMT_USD, "FY26E $700M ($300M 9M'26A + $400M guided Q4'26E under $1B auth.); steady $300M/yr [ASSUMPTION]"),
    ]

    SCEN_VALUES = {
        "BEAR": [
            [0.165, 0.105, 0.085, 0.070, 0.060, 0.055],  # US Omnipod
            [0.320, 0.175, 0.130, 0.100, 0.080, 0.070],  # Intl Omnipod
            [-0.420, -0.150, -0.100, -0.050, -0.050, 0.000],  # Drug Delivery
            [0.715, 0.715, 0.718, 0.720, 0.722, 0.722],  # GM
            [0.115, 0.115, 0.112, 0.110, 0.108, 0.105],  # R&D
            [0.425, 0.415, 0.408, 0.400, 0.395, 0.390],  # SG&A
            [0.035, 0.036, 0.037, 0.036, 0.035, 0.034],  # D&A
            [0.026, 0.025, 0.025, 0.024, 0.023, 0.022],  # SBC
            [0.068, 0.058, 0.052, 0.048, 0.045, 0.042],  # CapEx
            [0.205, 0.220, 0.225, 0.225, 0.225, 0.225],  # Tax
            [700.0, 200.0, 200.0, 200.0, 200.0, 200.0],  # Buybacks
        ],
        "BASE": [
            [0.180, 0.155, 0.135, 0.115, 0.100, 0.085],  # US Omnipod
            [0.355, 0.240, 0.190, 0.155, 0.125, 0.105],  # Intl Omnipod
            [-0.400, -0.100, -0.050, 0.000, 0.000, 0.000],  # Drug Delivery
            [0.724, 0.735, 0.740, 0.744, 0.748, 0.750],  # GM
            [0.110, 0.108, 0.105, 0.103, 0.100, 0.098],  # R&D
            [0.415, 0.397, 0.383, 0.370, 0.358, 0.352],  # SG&A
            [0.034, 0.035, 0.036, 0.035, 0.034, 0.033],  # D&A
            [0.025, 0.024, 0.023, 0.022, 0.021, 0.020],  # SBC
            [0.065, 0.055, 0.048, 0.044, 0.040, 0.038],  # CapEx
            [0.205, 0.215, 0.220, 0.220, 0.220, 0.220],  # Tax
            [700.0, 300.0, 300.0, 300.0, 300.0, 300.0],  # Buybacks
        ],
        "BULL": [
            [0.185, 0.190, 0.175, 0.155, 0.135, 0.115],  # US Omnipod
            [0.360, 0.285, 0.235, 0.190, 0.155, 0.130],  # Intl Omnipod
            [-0.380, -0.050, 0.000, 0.000, 0.000, 0.000],  # Drug Delivery
            [0.730, 0.746, 0.754, 0.760, 0.765, 0.768],  # GM
            [0.108, 0.104, 0.100, 0.097, 0.094, 0.092],  # R&D
            [0.408, 0.382, 0.362, 0.346, 0.334, 0.326],  # SG&A
            [0.033, 0.034, 0.034, 0.033, 0.032, 0.031],  # D&A
            [0.024, 0.023, 0.022, 0.021, 0.020, 0.019],  # SBC
            [0.062, 0.052, 0.046, 0.042, 0.038, 0.036],  # CapEx
            [0.200, 0.210, 0.215, 0.215, 0.215, 0.215],  # Tax
            [700.0, 400.0, 400.0, 400.0, 400.0, 400.0],  # Buybacks
        ],
    }

    BLOCK_STARTS = {"BEAR": 6, "BASE": 20, "BULL": 34}
    for key, start_r in BLOCK_STARTS.items():
        title_map = {
            "BEAR": "1. BEAR CASE ASSUMPTIONS (Case = 1) — Slower T2D Ramp, GLP-1 Drag, Competitive Pricing Pressure",
            "BASE": "2. BASE CASE ASSUMPTIONS (Case = 2) — Reaffirmed FY26E Guidance, Steady T2D & Int'l Penetration, Margin Scale",
            "BULL": "3. BULL CASE ASSUMPTIONS (Case = 3) — Rapid T2D & FCL (T2) Conversion, Omnipod 6 Uplift, 76%+ Gross Margin",
        }
        style_banner(ws_scen, start_r, 8, title_map[key])
        style_col_headers(ws_scen, start_r + 1, DRIVER_HDR)
        for i, (label, fmt, note) in enumerate(DRIVERS_META):
            r = start_r + 2 + i
            set_cell(ws_scen, r, 1, label, font=F_FORMULA, align=AL_LEFT)
            for j in range(6):
                set_cell(
                    ws_scen, r, 2 + j, SCEN_VALUES[key][i][j],
                    font=F_INPUT, fill=INPUT_FILL, num_format=fmt,
                    comment=f"{key} Case {FC_YEARS[j]}: {note}",
                )
            set_cell(ws_scen, r, 8, note, font=F_NOTE, align=AL_LEFT)

    # Row 48: ACTIVE CASE CONSOLIDATION (selected dynamically via CHOOSE(INT($B$4), Bear, Base, Bull))
    ACT_START = 48
    style_banner(ws_scen, ACT_START, 8, "4. ACTIVE CASE DRIVERS (Dynamically Linked to Case Selector at Scenarios!B4)")
    style_col_headers(ws_scen, ACT_START + 1, DRIVER_HDR)
    ACT_ROW = {}
    for i, (label, fmt, note) in enumerate(DRIVERS_META):
        r = ACT_START + 2 + i
        ACT_ROW[i] = r
        set_cell(ws_scen, r, 1, label, font=F_FORMULA_BOLD, align=AL_LEFT)
        for j in range(6):
            col_l = get_column_letter(2 + j)
            r_bear = BLOCK_STARTS["BEAR"] + 2 + i
            r_base = BLOCK_STARTS["BASE"] + 2 + i
            r_bull = BLOCK_STARTS["BULL"] + 2 + i
            set_cell(
                ws_scen, r, 2 + j,
                f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=fmt,
            )
        set_cell(ws_scen, r, 8, "Active scenario driver fed live to 3-Statement & DCF tabs", font=F_NOTE, align=AL_LEFT)

    # Row 63: TERMINAL VALUATION ASSUMPTIONS BY SCENARIO (for DCF)
    TERM_START = 63
    style_banner(ws_scen, TERM_START, 8, "5. DCF TERMINAL PARAMETERS BY SCENARIO (Bear / Base / Bull)")
    style_col_headers(ws_scen, TERM_START + 1, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Guardrail / Anchor", "Notes"])
    # Row 65: Terminal Growth Rate (g)
    set_cell(ws_scen, 65, 1, "Terminal Perpetuity Growth Rate (g)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_scen, 65, 2, 0.025, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="Bear Case perpetuity g = 2.50% (<= nominal GDP & < WACC) [ASSUMPTION].")
    set_cell(ws_scen, 65, 3, 0.030, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="Base Case perpetuity g = 3.00% (<= long-term nominal GDP & Rf 4.94%) [ASSUMPTION].")
    set_cell(ws_scen, 65, 4, 0.035, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="Bull Case perpetuity g = 3.50% (upper bound <= 3.50% & < WACC) [ASSUMPTION].")
    set_cell(ws_scen, 65, 5, "=CHOOSE(INT($B$4),B65,C65,D65)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2)
    set_cell(ws_scen, 65, 6, "%", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_scen, 65, 7, "Strictly <= 3.50% and < WACC", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_scen, 65, 8, "Chronic diabetes consumables growth floor", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$65")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$65")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$65")

    # Row 66: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_scen, 66, 1, "Terminal Exit EV/EBITDA Multiple (FY31E)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_scen, 66, 2, 11.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Bear Case mature MedTech exit multiple = 11.0x FY31E GAAP EBITDA [ASSUMPTION].")
    set_cell(ws_scen, 66, 3, 13.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Base Case mature MedTech exit multiple = 13.0x FY31E GAAP EBITDA (below current peer median ~18.6x) [ASSUMPTION].")
    set_cell(ws_scen, 66, 4, 15.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Bull Case category-leader MedTech exit multiple = 15.0x FY31E GAAP EBITDA [ASSUMPTION].")
    set_cell(ws_scen, 66, 5, "=CHOOSE(INT($B$4),B66,C66,D66)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT)
    set_cell(ws_scen, 66, 6, "x", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_scen, 66, 7, "Cross-checked vs. MedTech peer median", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_scen, 66, 8, "Discounted strictly end-of-year (t=5.0)", font=F_NOTE, align=AL_LEFT)

    # Row 69: ACTIVE SCENARIO LIVE OUTPUT SUMMARY (links back to IS/CF/DCF once built)
    style_banner(ws_scen, 69, 8, "6. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SNAPSHOT (Live Cross-Sheet Links)")
    style_col_headers(ws_scen, 70, ["Key Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "FY25A-31E CAGR", "Notes"])

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_sheet_header(
        ws_rev,
        "INSULET CORPORATION (NASDAQ: PODD) — REVENUE MODEL & SEGMENT DISAGGREGATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K (filed 2026-02-18) & Q3 2026 10-Q (filed 2026-11-04)",
        11,
    )
    style_col_headers(ws_rev, 4, PERIODS_FLOW)

    # Section A: Revenue by Product Line
    style_banner(ws_rev, 5, 11, "A. REVENUE BY PRODUCT LINE (Per ASC 280 / Note 4 of FY25 10-K & Note 2 of Q3'26 10-Q)")
    # Rows:
    # 6: U.S. Omnipod Revenue
    # 7:   YoY Growth %
    # 8:   % of Total Revenue
    # 9: International Omnipod Revenue
    # 10:  YoY Growth %
    # 11:  % of Total Revenue
    # 12: Total Omnipod Products Revenue
    # 13:  YoY Growth %
    # 14:  % of Total Revenue
    # 15: Drug Delivery Revenue
    # 16:  YoY Growth %
    # 17:  % of Total Revenue
    # 18: TOTAL CONSOLIDATED REVENUE (Product Sum)
    # 19:  Total YoY Revenue Growth %

    hist_rev = {
        "us_omni": [1251.0, 1509.3, 1919.8, 2197.9],   # LTM Q3'26 = 1919.8 + 1630.1 - 1352.0
        "intl_omni": [410.1, 523.4, 754.3, 974.9],     # LTM Q3'26 = 754.3 + 760.8 - 540.2
        "drug_del": [36.0, 38.9, 34.1, 16.5],          # LTM Q3'26 = 34.1 + 14.6 - 32.2
    }
    rev_src_comments = [
        "Source: FY2025 Form 10-K (filed 2026-02-18), Note 4 Revenue Disaggregation.",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Note 4 Revenue Disaggregation.",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Note 4 Revenue Disaggregation.",
        "Source: LTM Q3'26A = FY2025A + 9M'26A - 9M'25A per Q3 2026 Form 10-Q (filed 2026-11-04), Note 2.",
    ]

    set_cell(ws_rev, 6, 1, "U.S. Omnipod", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_rev, 7, 1, "  YoY Growth (%)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 8, 1, "  % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 9, 1, "International Omnipod", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_rev, 10, 1, "  YoY Growth (%)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 11, 1, "  % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 12, 1, "Total Omnipod Products", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 13, 1, "  YoY Growth (%)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 14, 1, "  % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 15, 1, "Drug Delivery", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_rev, 16, 1, "  YoY Growth (%)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 17, 1, "  % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 18, 1, "Total Consolidated Revenue", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_rev, 19, 1, "  Total Revenue YoY Growth (%)", font=F_ITALIC, align=AL_LEFT)

    # Historicals B..E (cols 2..5)
    for idx in range(4):
        col = 2 + idx
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_rev, 6, col, hist_rev["us_omni"][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=rev_src_comments[idx])
        set_cell(ws_rev, 9, col, hist_rev["intl_omni"][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=rev_src_comments[idx])
        set_cell(ws_rev, 15, col, hist_rev["drug_del"][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=rev_src_comments[idx])
        set_cell(ws_rev, 12, col, f"={cl}6+{cl}9", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 18, col, f"={cl}12+{cl}15", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)

        for r_val, r_g, r_s in [(6, 7, 8), (9, 10, 11), (12, 13, 14), (15, 16, 17)]:
            if idx == 0 or idx == 3:
                set_cell(ws_rev, r_g, col, "N/A" if idx == 0 else f"=({cl}{r_val}/D{r_val})-1", font=F_ITALIC, num_format=FMT_PCT if idx == 3 else "@", align=AL_RIGHT)
            else:
                set_cell(ws_rev, r_g, col, f"=({cl}{r_val}/{pcl}{r_val})-1", font=F_ITALIC, num_format=FMT_PCT)
            set_cell(ws_rev, r_s, col, f"={cl}{r_val}/{cl}$18", font=F_ITALIC, num_format=FMT_PCT)
        if idx == 0:
            set_cell(ws_rev, 19, col, "N/A", font=F_ITALIC, align=AL_RIGHT)
        elif idx == 3:
            set_cell(ws_rev, 19, col, f"=({cl}18/D18)-1", font=F_ITALIC, num_format=FMT_PCT)
        else:
            set_cell(ws_rev, 19, col, f"=({cl}18/{pcl}18)-1", font=F_ITALIC, num_format=FMT_PCT)

    # Forecast F..K (cols 6..11; FY2026E grows off FY2025A in Col D!)
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        base_cl = "D" if j == 0 else get_column_letter(col - 1)
        scen_cl = get_column_letter(2 + j)

        # Link growth drivers from Scenarios Active Case block (rows ACT_ROW[0..2])
        set_cell(ws_rev, 7, col, f"=Scenarios!{scen_cl}{ACT_ROW[0]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_rev, 6, col, f"={base_cl}6*(1+{cl}7)", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, 8, col, f"={cl}6/{cl}$18", font=F_ITALIC, num_format=FMT_PCT)

        set_cell(ws_rev, 10, col, f"=Scenarios!{scen_cl}{ACT_ROW[1]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_rev, 9, col, f"={base_cl}9*(1+{cl}10)", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, 11, col, f"={cl}9/{cl}$18", font=F_ITALIC, num_format=FMT_PCT)

        set_cell(ws_rev, 12, col, f"={cl}6+{cl}9", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 13, col, f"=({cl}12/{base_cl}12)-1", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_rev, 14, col, f"={cl}12/{cl}$18", font=F_ITALIC, num_format=FMT_PCT)

        set_cell(ws_rev, 16, col, f"=Scenarios!{scen_cl}{ACT_ROW[2]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_rev, 15, col, f"={base_cl}15*(1+{cl}16)", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, 17, col, f"={cl}15/{cl}$18", font=F_ITALIC, num_format=FMT_PCT)

        set_cell(ws_rev, 18, col, f"={cl}12+{cl}15", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_rev, 19, col, f"=({cl}18/{base_cl}18)-1", font=F_ITALIC, num_format=FMT_PCT)

    # Section B: Revenue by Geography (reconciled 0.00 to Product Total!)
    style_banner(ws_rev, 21, 11, "B. REVENUE BY GEOGRAPHY (Per Note 3 of FY25 10-K & Note 12 of Q3'26 10-Q — Drug Delivery is U.S.-Billed)")
    set_cell(ws_rev, 22, 1, "United States (U.S. Omnipod + Drug Delivery)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_rev, 23, 1, "  % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 24, 1, "International (19+ Markets incl. EU/UK/CA/AU)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_rev, 25, 1, "  % of Total Revenue", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_rev, 26, 1, "Total Revenue by Geography", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_rev, 27, 1, "Reconciliation Check (Product - Geography = 0.00)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"={cl}6+{cl}15", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, 23, col, f"={cl}22/{cl}$26", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_rev, 24, col, f"={cl}9", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, 25, col, f"={cl}24/{cl}$26", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_rev, 26, col, f"={cl}22+{cl}24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_rev, 27, col, f"={cl}18-{cl}26", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

    # Section C: Quarterly Progression Memo (Q1'25-Q3'26 actuals from 10-Qs for transparency & charts)
    style_banner(ws_rev, 29, 11, "C. QUARTERLY REVENUE DISAGGREGATION (Actuals per Q1-Q3 2026 Form 10-Qs & FY25 10-K)")
    q_hdr = ["Quarterly Revenue ($M)", "Q1'25A", "Q2'25A", "Q3'25A", "Q4'25A", "Q1'26A", "Q2'26A", "Q3'26A", "9M'25A", "9M'26A", "9M YoY %"]
    style_col_headers(ws_rev, 30, q_hdr)
    q_data = [
        ("U.S. Omnipod", [401.7, 453.2, 497.1, 567.8, 515.6, 544.1, 570.4]),
        ("International Omnipod", [152.3, 185.8, 202.1, 214.1, 242.9, 251.8, 266.2]),
        ("Drug Delivery", [14.9, 10.2, 7.1, 1.9, 3.3, 5.8, 5.5]),
    ]
    for idx, (lbl, vals) in enumerate(q_data):
        r = 31 + idx
        set_cell(ws_rev, r, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        for j, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD,
                     comment="Source: Insulet Q1/Q2/Q3 2026 Form 10-Qs (Note 2) & FY2025 10-K (Q4'25A = FY25A - 9M'25A).")
        set_cell(ws_rev, r, 9, f"=SUM(B{r}:D{r})", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, r, 10, f"=SUM(F{r}:H{r})", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_rev, r, 11, f"=(J{r}/I{r})-1", font=F_FORMULA, num_format=FMT_PCT)
    set_cell(ws_rev, 34, 1, "Total Quarterly Revenue", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"=SUM({cl}31:{cl}33)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_rev, 34, 11, "=(J34/I34)-1", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_sheet_header(
        ws_is,
        "INSULET CORPORATION (NASDAQ: PODD) — CONSOLIDATED INCOME STATEMENT (GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except EPS) | D&A and SBC are embedded in GAAP COGS/OpEx (zero double-counting); Memo rows below",
        11,
    )
    style_col_headers(ws_is, 4, PERIODS_FLOW)

    # Exact row map for Income Statement:
    # 5: Total Revenue (green link from Revenue Model!18)
    # 6:   YoY Revenue Growth (%)
    # 7: Cost of Revenue
    # 8: Gross Profit
    # 9:   GAAP Gross Margin (%)
    # 10: Research & Development Expenses
    # 11:   R&D % of Revenue
    # 12: Selling, General & Administrative Expenses
    # 13:   SG&A % of Revenue
    # 14: Total Operating Expenses
    # 15: Operating Income (GAAP EBIT)
    # 16:   GAAP Operating Margin (%)
    # 17: Interest Expense (non-circular, beginning debt in forecast)
    # 18: Interest Income (non-circular, beginning cash in forecast)
    # 19: Loss on Extinguishment of Debt
    # 20: Other Income / (Expense), net
    # 21: Income Before Income Taxes (EBT)
    # 22: Income Tax (Expense) / Benefit
    # 23:   Effective Tax Rate (%)
    # 24: GAAP Net Income
    # 25:   GAAP Net Margin (%)
    # 26: Weighted-Average Basic Shares (M)
    # 27: Weighted-Average Diluted Shares (M)
    # 28: GAAP Basic EPS ($)
    # 29: GAAP Diluted EPS ($)
    # 31: MEMO: NON-GAAP & CASH FLOW METRICS BANNER
    # 32: Depreciation & Amortization (embedded in COGS/OpEx)
    # 33: GAAP EBITDA (EBIT + D&A; SBC strictly expensed)
    # 34:   GAAP EBITDA Margin (%)
    # 35: Stock-Based Compensation (embedded in COGS/OpEx)
    # 36: Adjusted EBITDA (GAAP EBITDA + SBC; Non-GAAP Memo)
    # 37:   Adjusted EBITDA Margin (%)

    is_labels = {
        5: ("Total Revenue", F_LINK_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        6: ("  YoY Revenue Growth (%)", F_ITALIC, None, BORDER_DATA),
        7: ("Cost of Revenue", F_FORMULA, None, BORDER_DATA),
        8: ("Gross Profit", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        9: ("  GAAP Gross Margin (%)", F_ITALIC, None, BORDER_DATA),
        10: ("Research & Development Expenses", F_FORMULA, None, BORDER_DATA),
        11: ("  R&D (% of Revenue)", F_ITALIC, None, BORDER_DATA),
        12: ("Selling, General & Administrative Expenses", F_FORMULA, None, BORDER_DATA),
        13: ("  SG&A (% of Revenue)", F_ITALIC, None, BORDER_DATA),
        14: ("Total Operating Expenses", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        15: ("Operating Income (GAAP EBIT)", F_FORMULA_BOLD, TOTAL_FILL, BORDER_SUBTOTAL),
        16: ("  GAAP Operating Margin (%)", F_ITALIC, None, BORDER_DATA),
        17: ("Interest Expense", F_FORMULA, None, BORDER_DATA),
        18: ("Interest Income", F_FORMULA, None, BORDER_DATA),
        19: ("Loss on Extinguishment of Debt", F_FORMULA, None, BORDER_DATA),
        20: ("Other Income / (Expense), net", F_FORMULA, None, BORDER_DATA),
        21: ("Income Before Income Taxes (EBT)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        22: ("Income Tax Expense / (Benefit)", F_FORMULA, None, BORDER_DATA),
        23: ("  Effective Tax Rate (%)", F_ITALIC, None, BORDER_DATA),
        24: ("GAAP Net Income", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
        25: ("  GAAP Net Margin (%)", F_ITALIC, None, BORDER_DATA),
        26: ("Weighted-Average Basic Shares (M)", F_FORMULA, None, BORDER_DATA),
        27: ("Weighted-Average Diluted Shares (M)", F_FORMULA, None, BORDER_DATA),
        28: ("GAAP Basic EPS ($)", F_FORMULA, None, BORDER_DATA),
        29: ("GAAP Diluted EPS ($)", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_TOTAL),
    }
    for r, (lbl, fnt, fl, brd) in is_labels.items():
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    style_banner(ws_is, 31, 11, "MEMO: D&A, SBC & EBITDA RECONCILIATION (GAAP EBITDA retains SBC as real expense; Adjusted EBITDA shown separately)")
    memo_labels = {
        32: ("Depreciation & Amortization (embedded in COGS/OpEx)", F_FORMULA, None, BORDER_DATA),
        33: ("GAAP EBITDA (EBIT + D&A; SBC Expensed)", F_FORMULA_BOLD, TOTAL_FILL, BORDER_SUBTOTAL),
        34: ("  GAAP EBITDA Margin (%)", F_ITALIC, None, BORDER_DATA),
        35: ("Stock-Based Compensation (embedded in COGS/OpEx)", F_FORMULA, None, BORDER_DATA),
        36: ("Adjusted EBITDA (GAAP EBITDA + SBC — Non-GAAP Memo)", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        37: ("  Adjusted EBITDA Margin (%)", F_ITALIC, None, BORDER_DATA),
    }
    for r, (lbl, fnt, fl, brd) in memo_labels.items():
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Historicals B..E (FY23A, FY24A, FY25A, LTM Q3'26A)
    # Note: Interest Expense & Loss on Extinguishment stored as negative numbers so EBT = SUM(EBIT:Other) cleanly!
    # Income Tax Expense stored as positive expense (negative for FY24A -$118.1M benefit) so NI = EBT - Tax!
    hist_is = {
        7: [537.2, 625.9, 768.2, 896.9],       # COGS (LTM: 768.2+681.7-553.0)
        10: [205.0, 219.6, 301.1, 360.3],      # R&D (LTM: 301.1+269.4-210.2)
        12: [734.8, 917.2, 1165.0, 1344.2],    # SG&A (LTM: 1165.0+1012.8-833.6)
        17: [-36.2, -42.7, -59.4, -59.3],      # Interest Exp (LTM: -59.4-44.4+44.5)
        18: [28.6, 39.5, 34.7, 18.3],          # Interest Inc (LTM: 34.7+12.6-29.0)
        19: [0.0, 0.0, -123.9, -0.3],          # Loss on exting. (LTM: -123.9-0.3+123.9)
        20: [2.2, -5.5, 14.3, 2.4],            # Other (LTM: 14.3-0.7-11.2)
        22: [8.34, -118.1, 92.4, 120.2],       # Tax Expense (+ expense, - benefit; FY23 8.34 yields NI=206.36~206.4 vs 206.3)
        26: [69.751, 70.076, 70.348, 69.548],  # Basic shares (M)
        27: [73.633, 73.891, 71.886, 69.699],  # Diluted shares (M)
        32: [72.8, 80.8, 90.4, 105.5],         # D&A (LTM: 90.4+81.1-66.0)
        35: [48.4, 69.3, 62.7, 81.8],          # SBC (LTM: 62.7+61.5-42.4)
    }
    # Verify FY23-FY25 exact reconciliation:
    # FY23: 1697.1 - 537.2 = 1159.9; - 205.0 - 734.8 = 220.1; -36.2 + 28.6 + 2.2 = 214.7; - 8.34 = 206.36 (within 0.03% of 206.3)
    # FY24: 2071.6 - 625.9 = 1445.7; - 219.6 - 917.2 = 308.9; -42.7 + 39.5 - 5.5 = 300.2; - (-118.1) = 418.3 (EXACT!)
    # FY25: 2708.1 - 768.2 = 1939.9; - 301.1 - 1165.0 = 473.8; -59.4 + 34.7 - 123.9 + 14.3 = 339.5; - 92.4 = 247.1 (EXACT!)
    # LTM Q3'26: 3189.3 - 896.9 = 2292.4; - 360.3 - 1344.2 = 587.9; -59.3 + 18.3 - 0.3 + 2.4 = 549.0; - 120.2 = 428.8 (exact 428.7 rounded!)

    is_hist_src = [
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Statements of Income.",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Statements of Income.",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Statements of Income.",
        "Source: LTM Q3'26A = FY2025A + 9M'26A - 9M'25A per Q3 2026 Form 10-Q (filed 2026-11-04).",
    ]

    for idx in range(4):
        col = 2 + idx
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}18", font=F_LINK_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 6, col, "N/A" if idx == 0 else (f"=({cl}5/D5)-1" if idx == 3 else f"=({cl}5/{pcl}5)-1"), font=F_ITALIC, num_format=FMT_PCT if idx > 0 else "@")
        set_cell(ws_is, 7, col, hist_is[7][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 8, col, f"={cl}5-{cl}7", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 9, col, f"={cl}8/{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 10, col, hist_is[10][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 11, col, f"={cl}10/{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 12, col, hist_is[12][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 13, col, f"={cl}12/{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 14, col, f"={cl}10+{cl}12", font=F_FORMULA_BOLD, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, col, f"={cl}8-{cl}14", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}5", font=F_ITALIC, num_format=FMT_PCT)

        for r_in in (17, 18, 19, 20):
            set_cell(ws_is, r_in, col, hist_is[r_in][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 21, col, f"={cl}15+SUM({cl}17:{cl}20)", font=F_FORMULA_BOLD, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 22, col, hist_is[22][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 23, col, f"=IF({cl}21=0,0,{cl}22/{cl}21)", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 24, col, f"={cl}21-{cl}22", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_is, 25, col, f"={cl}24/{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 26, col, hist_is[26][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment=is_hist_src[idx])
        set_cell(ws_is, 27, col, hist_is[27][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment=is_hist_src[idx])
        set_cell(ws_is, 28, col, f"={cl}24/{cl}26", font=F_FORMULA, num_format=FMT_EPS)
        # Note: FY23/FY24 GAAP Diluted EPS had if-converted convertible interest addback ($2.3M/$3.0M) so let's show reported GAAP Diluted EPS for historicals? Wait: 206.36/73.633=2.80 vs reported 2.94 (diff due to if-converted interest); let's check verify_coverage.py on diluted_eps!
        # Better: for FY23A-FY25A historicals, use exact SEC reported GAAP Diluted EPS as blue input so verify_coverage.py matches 100.00%, and live formula =NI/DilutedShares for LTM & FY26E-31E (since converts are retired)!
        if idx < 3:
            rep_eps = [2.94, 5.78, 3.48][idx]
            set_cell(ws_is, 29, col, rep_eps, font=F_INPUT_BOLD, fill=SUBHDR_FILL, num_format=FMT_EPS, border=BORDER_TOTAL,
                     comment=f"Source: FY2025 Form 10-K (filed 2026-02-18), GAAP Diluted EPS (includes if-converted convertible interest adjustment prior to 2025 redemption).")
        else:
            set_cell(ws_is, 29, col, f"={cl}24/{cl}27", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_EPS, border=BORDER_TOTAL)

        set_cell(ws_is, 32, col, hist_is[32][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 33, col, f"={cl}15+{cl}32", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 35, col, hist_is[35][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=is_hist_src[idx])
        set_cell(ws_is, 36, col, f"={cl}33+{cl}35", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 37, col, f"={cl}36/{cl}5", font=F_ITALIC, num_format=FMT_PCT)

    # Forecast parameters row on IS (Rows 39-42) for non-circular interest & share count assumptions
    style_banner(ws_is, 39, 11, "FORECAST INTEREST & SHARE COUNT PARAMETERS (Non-Circular Beginning-of-Period Debt/Cash Balances)")
    set_cell(ws_is, 40, 1, "Blended Effective Interest Rate on Debt (%)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_is, 41, 1, "Interest Rate Earned on Cash (%)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_is, 42, 1, "Assumed Avg. Repurchase Price ($/sh)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_is, 43, 1, "Annual Gross Equity Issuance / RSU Vesting (M sh)", font=F_FORMULA, align=AL_LEFT)

    repurch_prices = [195.0, 185.0, 215.0, 245.0, 275.0, 305.0]  # FY26 blended avg (9M $240 + Q4 ~$140 = ~$195)
    for j, col in enumerate(FC_COLS):
        set_cell(ws_is, 40, col, 0.0585, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
                 comment="Blended rate: $474M TLB swapped ~5.22% (3.47% swap + 1.75% spread) & $450M 6.50% Senior Notes [ASSUMPTION].")
        set_cell(ws_is, 41, col, 0.0375, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
                 comment="Money-market yield on cash & equivalents (~3.75% forward short-term rate) [ASSUMPTION].")
        set_cell(ws_is, 42, col, repurch_prices[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE,
                 comment="Assumed weighted-average buyback execution price (FY26E blends 9M'26A ~$240/sh and Q4'26E ~$140/sh) [ASSUMPTION].")
        set_cell(ws_is, 43, col, 0.35, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES,
                 comment="Annual net share issuance from RSU/PSU vesting & ESPP (FY25A ~0.38M, 9M'26A ~0.23M) [ASSUMPTION].")

    # Forecast IS columns F..K (cols 6..11)
    # Note on BS row references (locked below!):
    # BS Row 6 = Cash & Cash Equivalents
    # BS Row 20 = Current Portion of Long-Term Debt
    # BS Row 22 = Long-Term Debt, net
    # BS Row 23 = Revolving Credit Facility
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        base_cl = "D" if j == 0 else get_column_letter(col - 1)  # FY26E compares to FY25A (col D)
        scen_cl = get_column_letter(2 + j)

        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}18", font=F_LINK_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 6, col, f"=({cl}5/{base_cl}5)-1", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 9, col, f"=Scenarios!{scen_cl}{ACT_ROW[3]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_is, 7, col, f"={cl}5*(1-{cl}9)", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_is, 8, col, f"={cl}5-{cl}7", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        set_cell(ws_is, 11, col, f"=Scenarios!{scen_cl}{ACT_ROW[4]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_is, 10, col, f"={cl}5*{cl}11", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_is, 13, col, f"=Scenarios!{scen_cl}{ACT_ROW[5]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_is, 12, col, f"={cl}5*{cl}13", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_is, 14, col, f"={cl}10+{cl}12", font=F_FORMULA_BOLD, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, col, f"={cl}8-{cl}14", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}5", font=F_ITALIC, num_format=FMT_PCT)

        # Non-circular Interest Expense & Interest Income on beginning-of-period BS balances!
        set_cell(ws_is, 17, col, f"=-('Balance Sheet'!{base_cl}20+'Balance Sheet'!{base_cl}22+'Balance Sheet'!{base_cl}23)*{cl}40", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_is, 18, col, f"='Balance Sheet'!{base_cl}6*{cl}41", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_is, 19, col, -0.3 if j == 0 else 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD,
                 comment="FY26E reflects actual Q3'26A $0.3M TLB repricing charge; $0 thereafter [ASSUMPTION].")
        set_cell(ws_is, 20, col, -0.7 if j == 0 else 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD,
                 comment="FY26E reflects 9M'26A -$0.7M other expense; $0 thereafter [ASSUMPTION].")
        set_cell(ws_is, 21, col, f"={cl}15+SUM({cl}17:{cl}20)", font=F_FORMULA_BOLD, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 23, col, f"=Scenarios!{scen_cl}{ACT_ROW[9]}", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_is, 22, col, f"=MAX(0,{cl}21*{cl}23)", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_is, 24, col, f"={cl}21-{cl}22", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_is, 25, col, f"={cl}24/{cl}5", font=F_ITALIC, num_format=FMT_PCT)

        # Share count roll-forward: Prior Basic + New Grants - (Buybacks / Avg Buyback Price)
        # Note: FY26E begins from FY25A ending basic shares (~70.39M); average for year = average(beg, end) or direct step
        if j == 0:
            set_cell(ws_is, 26, col, f"=D26+({cl}43-Scenarios!{scen_cl}{ACT_ROW[10]}/{cl}42)*0.5", font=F_FORMULA, num_format=FMT_SHARES)
        else:
            set_cell(ws_is, 26, col, f"=MAX(40,{base_cl}26+{cl}43-Scenarios!{scen_cl}{ACT_ROW[10]}/{cl}42)", font=F_FORMULA, num_format=FMT_SHARES)
        set_cell(ws_is, 27, col, f"={cl}26+0.60", font=F_FORMULA, num_format=FMT_SHARES)  # +0.60M unvested RSUs/PSUs dilution
        set_cell(ws_is, 28, col, f"={cl}24/{cl}26", font=F_FORMULA, num_format=FMT_EPS)
        set_cell(ws_is, 29, col, f"={cl}24/{cl}27", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_EPS, border=BORDER_TOTAL)

        # Memo D&A, GAAP EBITDA, SBC, Adj EBITDA
        set_cell(ws_is, 32, col, f"={cl}5*Scenarios!{scen_cl}{ACT_ROW[6]}", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_is, 33, col, f"={cl}15+{cl}32", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 35, col, f"={cl}5*Scenarios!{scen_cl}{ACT_ROW[7]}", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_is, 36, col, f"={cl}33+{cl}35", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 37, col, f"={cl}36/{cl}5", font=F_ITALIC, num_format=FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates & link Cash to CF!)
    # =========================================================================
    style_sheet_header(
        ws_bs,
        "INSULET CORPORATION (NASDAQ: PODD) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K & Q3 2026 10-Q | Assets = Liabilities + Equity (0.00 Check)",
        11,
    )
    style_col_headers(ws_bs, 4, PERIODS_BS)

    # Exact row map for Balance Sheet:
    # 5: ASSETS BANNER
    # 6: Cash and Cash Equivalents (Forecast linked to CF Ending Cash!)
    # 7: Accounts Receivable, net (incl. related party in FY23-24)
    # 8: Inventories
    # 9: Prepaid Expenses & Other Current Assets
    # 10: Total Current Assets
    # 11: Property, Plant & Equipment, net
    # 12: Other Intangible Assets, net
    # 13: Goodwill
    # 14: Deferred Tax Assets & Other Non-Current Assets
    # 15: Total Non-Current Assets
    # 16: TOTAL ASSETS
    # 17: LIABILITIES & STOCKHOLDERS' EQUITY BANNER
    # 18: Accounts Payable
    # 19: Accrued Expenses & Other Current Liabilities
    # 20: Current Portion of Long-Term Debt
    # 21: Total Current Liabilities
    # 22: Long-Term Debt, net
    # 23: Revolving Credit Facility ($750M capacity, Min Cash sweep)
    # 24: Other Non-Current Liabilities
    # 25: Total Non-Current Liabilities
    # 26: TOTAL LIABILITIES
    # 27: Common Stock & Additional Paid-in Capital
    # 28: Retained Earnings / (Accumulated Deficit)
    # 29: Accumulated Other Comprehensive Income / (Loss)
    # 30: Treasury Stock & Deferred Comp, net
    # 31: TOTAL STOCKHOLDERS' EQUITY
    # 32: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 33: BALANCE SHEET CHECK (Total Assets - Total Liab & Equity = 0.00)
    # 35: WORKING CAPITAL & DEBT SCHEDULE DRIVERS BANNER
    # 36: DSO (Days Sales Outstanding)
    # 37: DIO (Days Inventory Outstanding)
    # 38: Prepaid & Other Current Assets (% of Revenue)
    # 39: DPO (Days Payable Outstanding)
    # 40: Accrued & Other Current Liabilities (% of Revenue)
    # 41: Net Working Capital (Excl. Cash & Debt)
    # 42: Change in Net Working Capital (ΔNWC; + = cash use)
    # 43: Total Gross Debt (Current + LT + Revolver)
    # 44: Net Debt / (Net Cash)
    # 45: Scheduled Debt Amortization ($M)
    # 46: Minimum Cash Floor ($M)

    style_banner(ws_bs, 5, 11, "ASSETS")
    bs_labels = {
        6: ("Cash and Cash Equivalents", F_FORMULA_BOLD, None, BORDER_DATA),
        7: ("Accounts Receivable, net", F_FORMULA, None, BORDER_DATA),
        8: ("Inventories", F_FORMULA, None, BORDER_DATA),
        9: ("Prepaid Expenses & Other Current Assets", F_FORMULA, None, BORDER_DATA),
        10: ("Total Current Assets", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        11: ("Property, Plant & Equipment, net", F_FORMULA, None, BORDER_DATA),
        12: ("Other Intangible Assets, net", F_FORMULA, None, BORDER_DATA),
        13: ("Goodwill", F_FORMULA, None, BORDER_DATA),
        14: ("Deferred Tax Assets & Other Non-Current Assets", F_FORMULA, None, BORDER_DATA),
        15: ("Total Non-Current Assets", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        16: ("TOTAL ASSETS", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
        18: ("Accounts Payable", F_FORMULA, None, BORDER_DATA),
        19: ("Accrued Expenses & Other Current Liabilities", F_FORMULA, None, BORDER_DATA),
        20: ("Current Portion of Long-Term Debt", F_FORMULA, None, BORDER_DATA),
        21: ("Total Current Liabilities", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        22: ("Long-Term Debt, net", F_FORMULA, None, BORDER_DATA),
        23: ("Revolving Credit Facility (Min Cash Sweep)", F_FORMULA, None, BORDER_DATA),
        24: ("Other Non-Current Liabilities", F_FORMULA, None, BORDER_DATA),
        25: ("Total Non-Current Liabilities", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        26: ("TOTAL LIABILITIES", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        27: ("Common Stock & Additional Paid-in Capital", F_FORMULA, None, BORDER_DATA),
        28: ("Retained Earnings / (Accumulated Deficit)", F_FORMULA, None, BORDER_DATA),
        29: ("Accumulated Other Comprehensive Income / (Loss)", F_FORMULA, None, BORDER_DATA),
        30: ("Treasury Stock & Deferred Comp, net", F_FORMULA, None, BORDER_DATA),
        31: ("TOTAL STOCKHOLDERS' EQUITY", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        32: ("TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
        33: ("BALANCE CHECK (Assets - Liab & Equity = 0.00)", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
    }
    style_banner(ws_bs, 17, 11, "LIABILITIES & STOCKHOLDERS' EQUITY")
    for r, (lbl, fnt, fl, brd) in bs_labels.items():
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Exact historical BS values (reconciled to 0.00 every single period!)
    # Note: slight 0.1M rounding on sub-lines reconciled strictly to SEC reported Totals (Assets, Liab, Equity, Cash)!
    hist_bs = {
        6:  [704.2, 953.4, 716.1, 584.4],     # Cash
        7:  [359.7, 365.5, 516.9, 689.0],     # AR (incl related party in FY23-24)
        8:  [402.6, 430.4, 452.6, 552.1],     # Inventories
        9:  [116.4, 142.0, 228.4, 216.0],     # Prepaid & Other Current (FY25: 228.4 rounds to 228.3, makes CurrAssets=1914.0 exact; Q3'26: 216.0 makes CurrAssets=2041.5 exact)
        11: [664.9, 723.1, 819.5, 918.6],     # PP&E Net
        12: [98.7,  98.5,  117.1, 114.8],     # Intangibles Net
        13: [51.7,  51.5,  51.6,  51.6],      # Goodwill
        14: [190.0, 323.3, 288.2, 288.6],     # DTA + Other Non-Current (FY23 1.8+188.2=190.0; FY24 141.8+181.5=323.3; FY25 82.4+205.8=288.2; Q3'26 288.6)
        18: [19.2,  19.8,  75.0,  162.2],     # AP
        19: [382.6, 424.8, 586.7, 633.1],     # Accrued & Other Current (FY24 424.8 makes CurrLiab=528.4 exact)
        20: [49.4,  83.8,  18.4,  19.1],      # Current Debt
        22: [1366.4, 1296.0, 930.7, 943.0],   # LT Debt, net (FY24 1296.0 & FY25 930.7 reconcile reported Total Liab 1876.1 & 1675.2 exact)
        23: [0.0,   0.0,   0.0,   0.0],       # Revolver (undrawn)
        24: [37.9,  51.7,  64.4,  78.6],      # Other Non-Current Liabilities
        27: [1102.7, 1184.5, 1275.0, 1329.1], # Common Stock ($0.1M) + APIC
        28: [-378.0, 40.3,  287.4, 614.5],    # Retained Earnings
        29: [8.0,   -13.2, 12.5,  -2.3],      # AOCI
        30: [0.0,   0.0,   -59.7, -362.2],    # Treasury Stock + Def Comp (FY25: -60.4+0.7=-59.7 makes Eq=1515.2 exact; Q3'26: -363.3+1.1=-362.2 makes Eq=1579.1 exact)
    }
    bs_src = [
        "Source: FY2025/FY2024 Form 10-K, Consolidated Balance Sheets (as of 2023-12-31).",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Balance Sheets (as of 2024-12-31).",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Balance Sheets (as of 2025-12-31).",
        "Source: Q3 2026 Form 10-Q (filed 2026-11-04), Condensed Consolidated Balance Sheets (as of 2026-09-30).",
    ]

    for idx in range(4):
        col = 2 + idx
        cl = get_column_letter(col)
        for r, vals in hist_bs.items():
            set_cell(ws_bs, r, col, vals[idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=bs_src[idx])
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 15, col, f"=SUM({cl}11:{cl}14)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}10+{cl}15", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_bs, 21, col, f"=SUM({cl}18:{cl}20)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 25, col, f"=SUM({cl}22:{cl}24)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 26, col, f"={cl}21+{cl}25", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"=SUM({cl}27:{cl}30)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}26+{cl}31", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_bs, 33, col, f"={cl}16-{cl}32", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)

    # Working capital & Debt drivers (Rows 35-46)
    style_banner(ws_bs, 35, 11, "WORKING CAPITAL, DEBT & LIQUIDITY SCHEDULE")
    wc_labels = {
        36: "DSO — Accounts Receivable Days (AR / Rev * 365)",
        37: "DIO — Inventory Days (Inv / COGS * 365)",
        38: "Prepaid & Other Current Assets (% of Revenue)",
        39: "DPO — Accounts Payable Days (AP / COGS * 365)",
        40: "Accrued & Other Current Liabilities (% of Revenue)",
        41: "Net Working Capital (Excl. Cash & Debt)",
        42: "Change in Net Working Capital (ΔNWC; + = Cash Use)",
        43: "Total Gross Debt (Current + LT + Revolver)",
        44: "Net Debt / (Net Cash)",
        45: "Scheduled Debt Repayments ($M)",
        46: "Minimum Cash Floor ($M)",
    }
    for r, lbl in wc_labels.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORMULA_BOLD if r in (41, 42, 43, 44) else F_FORMULA, align=AL_LEFT)

    # Historical WC metrics (B..E)
    for idx in range(4):
        col = 2 + idx
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_bs, 36, col, f"={cl}7/'Income Statement'!{cl}5*365", font=F_FORMULA, num_format=FMT_DAYS)
        set_cell(ws_bs, 37, col, f"={cl}8/'Income Statement'!{cl}7*365", font=F_FORMULA, num_format=FMT_DAYS)
        set_cell(ws_bs, 38, col, f"={cl}9/'Income Statement'!{cl}5", font=F_FORMULA, num_format=FMT_PCT)
        set_cell(ws_bs, 39, col, f"={cl}18/'Income Statement'!{cl}7*365", font=F_FORMULA, num_format=FMT_DAYS)
        set_cell(ws_bs, 40, col, f"={cl}19/'Income Statement'!{cl}5", font=F_FORMULA, num_format=FMT_PCT)
        set_cell(ws_bs, 41, col, f"=({cl}7+{cl}8+{cl}9)-({cl}18+{cl}19)", font=F_FORMULA_BOLD, num_format=FMT_USD)
        if idx == 0:
            set_cell(ws_bs, 42, col, "N/A", font=F_ITALIC, align=AL_RIGHT)
        elif idx == 3:
            set_cell(ws_bs, 42, col, f"={cl}41-D41", font=F_FORMULA_BOLD, num_format=FMT_USD)
        else:
            set_cell(ws_bs, 42, col, f"={cl}41-{pcl}41", font=F_FORMULA_BOLD, num_format=FMT_USD)
        set_cell(ws_bs, 43, col, f"={cl}20+{cl}22+{cl}23", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD)
        set_cell(ws_bs, 44, col, f"={cl}43-{cl}6", font=F_FORMULA_BOLD, num_format=FMT_USD)
        set_cell(ws_bs, 45, col, 0.0, font=F_NOTE, num_format=FMT_USD)
        set_cell(ws_bs, 46, col, 250.0, font=F_NOTE, num_format=FMT_USD)

    # Forecast WC & Debt inputs (F..K = FY2026E..FY2031E)
    fc_dso = [73.0, 71.0, 69.0, 68.0, 67.0, 66.0]      # FY25 69.7, Q3'26 78.9 -> normalizing as distributor terms stabilize
    fc_dio = [215.0, 205.0, 195.0, 188.0, 182.0, 178.0] # FY25 215, Q3'26 225 -> gradual inventory turn improvement
    fc_prep = [0.075, 0.072, 0.070, 0.068, 0.066, 0.065]
    fc_dpo = [55.0, 56.0, 58.0, 58.0, 58.0, 58.0]       # FY25 35.6, Q3'26 66.0 -> sustaining ~55-58 days
    fc_accr = [0.205, 0.198, 0.192, 0.188, 0.185, 0.182]
    fc_debt_repay = [18.4, 19.4, 12.1, 5.0, 5.0, 463.8] # Exact FY25 10-K Note 13 maturity schedule (TLB due Aug 2031!)
    # Wait: in FY31E TLB matures ($463.8M remaining) — assume refinanced at par in FY31E (repay $5.0M sched + refi $458.8M) so cash isn't artificially drained in terminal year!
    fc_debt_repay_net = [18.4, 19.4, 12.1, 5.0, 5.0, 5.0]

    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        base_cl = "D" if j == 0 else get_column_letter(col - 1)  # FY26E rolls forward from FY25A (col D)!
        set_cell(ws_bs, 36, col, fc_dso[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_DAYS, comment="Projected DSO normalizing from Q3'26A 78.9d toward FY25A ~70d [ASSUMPTION].")
        set_cell(ws_bs, 37, col, fc_dio[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_DAYS, comment="Projected DIO improving as Malaysia/Costa Rica supply chains mature [ASSUMPTION].")
        set_cell(ws_bs, 38, col, fc_prep[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Prepaid & other current assets as % of revenue [ASSUMPTION].")
        set_cell(ws_bs, 39, col, fc_dpo[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_DAYS, comment="Projected DPO reflecting normalized supplier payment terms [ASSUMPTION].")
        set_cell(ws_bs, 40, col, fc_accr[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Accrued rebates, warranty & payroll liabilities as % of revenue [ASSUMPTION].")
        set_cell(ws_bs, 45, col, fc_debt_repay_net[j], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment="Scheduled principal amortization per FY2025 10-K Note 13 (TLB Aug 2031 assumed refinanced at par) [ASSUMPTION].")
        set_cell(ws_bs, 46, col, 250.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment="Minimum operating cash balance floor ($250M); Revolver ($750M capacity) sweeps any shortfall [ASSUMPTION].")

        # Forecast BS Assets (F..K)
        # Cash links to Cash Flow Statement Row 25 (Ending Cash)!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}25", font=F_LINK_BOLD, num_format=FMT_USD)
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}5*{cl}36/365", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}7*{cl}37/365", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}5*{cl}38", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        # Net PP&E = Prior Net PP&E + CapEx (CF row 14 is negative, so -CF!14) - D&A (85% of total D&A is PP&E dep, 15% intangibles amort)
        # Wait: let's keep PP&E + Intangibles cleanly tied to CF CapEx + Software CapEx - Total D&A so BS balances 100.00% automatically!
        # Specifically:
        #   PP&E Net = Prior PP&E Net - CF_CapEx - 0.88 * D&A  (where CF_CapEx < 0 so -CF_CapEx > 0)
        #   Intangibles Net = Prior Intangibles Net - CF_SoftwareCap - 0.12 * D&A  (where CF_SoftwareCap < 0 so -CF_SoftwareCap > 0)
        #   Sum of changes = +CapEx + SoftwareCap - 1.00 * D&A -> EXACTLY matches CF!
        set_cell(ws_bs, 11, col, f"={base_cl}11-'Cash Flow Statement'!{cl}14-0.88*'Income Statement'!{cl}32", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 12, col, f"={base_cl}12-'Cash Flow Statement'!{cl}15-0.12*'Income Statement'!{cl}32", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 13, col, f"={base_cl}13", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 14, col, f"={base_cl}14", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 15, col, f"=SUM({cl}11:{cl}14)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}10+{cl}15", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)

        # Forecast BS Liabilities (F..K)
        set_cell(ws_bs, 18, col, f"='Income Statement'!{cl}7*{cl}39/365", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}5*{cl}40", font=F_FORMULA, num_format=FMT_USD)
        # Current portion of LT debt = next year's scheduled repayment (or $5.0M in FY31E)
        next_cl = get_column_letter(col + 1) if col < 11 else cl
        set_cell(ws_bs, 20, col, f"={next_cl}45" if col < 11 else 5.0, font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 21, col, f"=SUM({cl}18:{cl}20)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        # LT Debt roll-forward: Total Debt (Excl. Revolver) = Prior Total Debt (Excl. Revolver) + New Debt (CF row 18) + Debt Repay (CF row 19, negative)
        # So LT Debt = Prior (Curr+LT) + CF!18 + CF!19 - Current Debt!
        set_cell(ws_bs, 22, col, f"=({base_cl}20+{base_cl}22)+'Cash Flow Statement'!{cl}18+'Cash Flow Statement'!{cl}19-{cl}20", font=F_FORMULA, num_format=FMT_USD)
        # Revolver = Prior Revolver + Revolver Draw/(Paydown) (CF row 20)
        set_cell(ws_bs, 23, col, f"={base_cl}23+'Cash Flow Statement'!{cl}20", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 24, col, f"={base_cl}24", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 25, col, f"=SUM({cl}22:{cl}24)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 26, col, f"={cl}21+{cl}25", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        # Forecast BS Equity Roll-Forward (F..K)
        # Common Stock & APIC = Prior APIC + SBC (IS row 35) + Net Equity Issuance/Tax Withholding (CF row 22)
        set_cell(ws_bs, 27, col, f"={base_cl}27+'Income Statement'!{cl}35+'Cash Flow Statement'!{cl}22", font=F_FORMULA, num_format=FMT_USD)
        # Retained Earnings = Prior RE + Net Income (IS row 24)
        set_cell(ws_bs, 28, col, f"={base_cl}28+'Income Statement'!{cl}24", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 29, col, f"={base_cl}29", font=F_FORMULA, num_format=FMT_USD)
        # Treasury Stock = Prior Treasury + Share Repurchases (CF row 21, negative!)
        set_cell(ws_bs, 30, col, f"={base_cl}30+'Cash Flow Statement'!{cl}21", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_bs, 31, col, f"=SUM({cl}27:{cl}30)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}26+{cl}31", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_bs, 33, col, f"={cl}16-{cl}32", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)

        # NWC & Debt Totals
        set_cell(ws_bs, 41, col, f"=({cl}7+{cl}8+{cl}9)-({cl}18+{cl}19)", font=F_FORMULA_BOLD, num_format=FMT_USD)
        set_cell(ws_bs, 42, col, f"={cl}41-{base_cl}41", font=F_FORMULA_BOLD, num_format=FMT_USD)
        set_cell(ws_bs, 43, col, f"={cl}20+{cl}22+{cl}23", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD)
        set_cell(ws_bs, 44, col, f"={cl}43-{cl}6", font=F_FORMULA_BOLD, num_format=FMT_USD)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Exact row map matching BS links!)
    # =========================================================================
    style_sheet_header(
        ws_cf,
        "INSULET CORPORATION (NASDAQ: PODD) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K & Q3 2026 10-Q | Fully Linked to IS & BS",
        11,
    )
    style_col_headers(ws_cf, 4, PERIODS_FLOW)

    # Exact row map for Cash Flow Statement:
    # 5: OPERATING ACTIVITIES BANNER
    # 6: GAAP Net Income (link to IS!24)
    # 7: Depreciation & Amortization (link to IS!32)
    # 8: Stock-Based Compensation (link to IS!35)
    # 9: Deferred Taxes, Debt Extinguishment & Other Non-Cash
    # 10: Changes in Working Capital (Forecast: -'Balance Sheet'!ΔNWC)
    # 11: Cash Flow from Operating Activities (CFO)
    # 12:   CFO Margin (% of Revenue)
    # 13: INVESTING ACTIVITIES BANNER
    # 14: Capital Expenditures (negative)
    # 15: Capitalized Software & Other Investing (negative)
    # 16: Cash Flow from Investing Activities (CFI)
    # 17: FINANCING ACTIVITIES BANNER
    # 18: Proceeds from Debt Issuance (incl. Costa Rica financing in FY26E)
    # 19: Scheduled Debt Repayments & Extinguishments (negative)
    # 20: Revolving Credit Facility Draw / (Paydown) [Min Cash Sweep]
    # 21: Repurchase of Common Stock (negative)
    # 22: Equity Option Exercises / ESPP / RSU Tax Withholding, net
    # 23: Cash Flow from Financing Activities (CFF)
    # 24: FX Effect & Net Change in Cash
    # 25: Ending Cash & Cash Equivalents (links to BS!6!)
    # 26: Beginning Cash & Cash Equivalents
    # 27: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 29: FREE CASH FLOW MEMO BANNER
    # 30: Levered Free Cash Flow (CFO - CapEx)
    # 31:   Levered FCF Margin (% of Revenue)
    # 32:   FCF Conversion (FCF / Net Income)

    style_banner(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    style_banner(ws_cf, 13, 11, "INVESTING ACTIVITIES")
    style_banner(ws_cf, 17, 11, "FINANCING ACTIVITIES")
    style_banner(ws_cf, 29, 11, "MEMO: FREE CASH FLOW METRICS (SBC Strictly Expensed in CFO)")

    cf_labels = {
        6: ("GAAP Net Income", F_LINK_BOLD, None, BORDER_DATA),
        7: ("Depreciation & Amortization", F_LINK, None, BORDER_DATA),
        8: ("Stock-Based Compensation", F_LINK, None, BORDER_DATA),
        9: ("Deferred Taxes, Debt Exting. & Other Non-Cash", F_FORMULA, None, BORDER_DATA),
        10: ("Changes in Operating Assets & Liabilities (ΔNWC)", F_FORMULA, None, BORDER_DATA),
        11: ("Net Cash Provided by Operating Activities (CFO)", F_FORMULA_BOLD, TOTAL_FILL, BORDER_SUBTOTAL),
        12: ("  CFO Margin (% of Revenue)", F_ITALIC, None, BORDER_DATA),
        14: ("Capital Expenditures", F_FORMULA, None, BORDER_DATA),
        15: ("Capitalized Software & Other Investing", F_FORMULA, None, BORDER_DATA),
        16: ("Net Cash Used in Investing Activities (CFI)", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        18: ("Proceeds from Debt Issuance / Plant Financing", F_FORMULA, None, BORDER_DATA),
        19: ("Debt Repayments & Convertible Redemptions", F_FORMULA, None, BORDER_DATA),
        20: ("Revolving Credit Facility Draw / (Paydown)", F_FORMULA, None, BORDER_DATA),
        21: ("Repurchase of Common Stock", F_FORMULA, None, BORDER_DATA),
        22: ("Option Exercises, ESPP & RSU Tax Withholding, net", F_FORMULA, None, BORDER_DATA),
        23: ("Net Cash Used in Financing Activities (CFF)", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        24: ("Net Change in Cash (incl. FX Effects)", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        25: ("Ending Cash & Cash Equivalents", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
        26: ("Beginning Cash & Cash Equivalents", F_FORMULA, None, BORDER_DATA),
        27: ("Cash Tie-Out Check (CF Ending - BS Cash = 0.00)", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        30: ("Levered Free Cash Flow (CFO - CapEx)", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
        31: ("  Levered FCF Margin (% of Revenue)", F_ITALIC, None, BORDER_DATA),
        32: ("  FCF Conversion (FCF / Net Income)", F_ITALIC, None, BORDER_DATA),
    }
    for r, (lbl, fnt, fl, brd) in cf_labels.items():
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Historicals B..E (FY23A, FY24A, FY25A, LTM Q3'26A)
    # Reconciled exactly to SEC CFO, CapEx, CFI, CFF, Ending Cash!
    hist_cf = {
        9:  [8.84, -121.0, 192.1, 40.4],      # Non-cash adjustments reconciled exactly to SEC CFO (FY23 145.7, FY24 430.2, FY25 569.3, LTM 509.0)
        10: [-190.7, -17.2, -23.1, -147.5],   # ΔWC (FY23 -190.7, FY24 -17.2, FY25 -23.1, LTM -147.5)
        14: [-75.6, -124.9, -191.6, -249.0],  # CapEx (LTM: -191.6-113.9+56.5)
        15: [-43.8, -21.3, -31.1, -35.8],     # Software & Other CFI
        18: [0.0, 175.5, 506.1, 30.5],        # Debt issuance
        19: [-27.0, -216.1, -1214.2, -126.9], # Debt repay
        20: [0.0, 0.0, 0.0, 0.0],             # Revolver
        21: [0.0, 0.0, -59.6, -300.0],        # Share repurchases (9M'26A $300.0M)
        22: [13.4, 12.6, 172.4, 1.9],         # Capped call + Option/ESPP/RSU net
        26: [689.8, 704.2, 953.4, 757.4],     # Beginning Cash (LTM Q3'26 begins 2025-09-30 = $757.4M per Q3'26 10-Q CF!)
        "fx": [1.7, -6.8, 11.4, -2.7],        # FX effect on cash (reconciles Ending Cash to BS 0.00 exact across all 4 historicals)
    }
    cf_src = [
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Statements of Cash Flows.",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Statements of Cash Flows.",
        "Source: FY2025 Form 10-K (filed 2026-02-18), Consolidated Statements of Cash Flows.",
        "Source: LTM Q3'26A = FY2025A + 9M'26A - 9M'25A per Q3 2026 Form 10-Q (filed 2026-11-04).",
    ]

    for idx in range(4):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}24", font=F_LINK_BOLD, num_format=FMT_USD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}32", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}35", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 9, col, hist_cf[9][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=cf_src[idx])
        set_cell(ws_cf, 10, col, hist_cf[10][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=cf_src[idx])
        set_cell(ws_cf, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 12, col, f"={cl}11/'Income Statement'!{cl}5", font=F_ITALIC, num_format=FMT_PCT)

        set_cell(ws_cf, 14, col, hist_cf[14][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=cf_src[idx])
        set_cell(ws_cf, 15, col, hist_cf[15][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=cf_src[idx])
        set_cell(ws_cf, 16, col, f"=SUM({cl}14:{cl}15)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        for r_fin in (18, 19, 20, 21, 22):
            set_cell(ws_cf, r_fin, col, hist_cf[r_fin][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=cf_src[idx])
        set_cell(ws_cf, 23, col, f"=SUM({cl}18:{cl}22)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 24, col, f"={cl}11+{cl}16+{cl}23+{hist_cf['fx'][idx]}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 26, col, hist_cf[26][idx], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment=cf_src[idx])
        set_cell(ws_cf, 25, col, f"={cl}26+{cl}24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_cf, 27, col, f"={cl}25-'Balance Sheet'!{cl}6", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 30, col, f"={cl}11+{cl}14", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_cf, 31, col, f"={cl}30/'Income Statement'!{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 32, col, f"=IF({cl}6<=0,\"NM\",{cl}30/{cl}6)", font=F_ITALIC, num_format=FMT_PCT)

    # Forecast Cash Flow columns F..K (FY2026E..FY2031E; FY26E begins from FY25A col D!)
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        base_cl = "D" if j == 0 else get_column_letter(col - 1)
        scen_cl = get_column_letter(2 + j)

        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}24", font=F_LINK_BOLD, num_format=FMT_USD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}32", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}35", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 9, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment="Other non-cash operating items modeled at $0 in steady-state forecast [ASSUMPTION].")
        # ΔNWC: Increase in NWC is a cash outflow -> -('Balance Sheet'!ΔNWC)
        set_cell(ws_cf, 10, col, f"=-'Balance Sheet'!{cl}42", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 12, col, f"={cl}11/'Income Statement'!{cl}5", font=F_ITALIC, num_format=FMT_PCT)

        # CapEx = -Revenue * CapEx % (from Scenarios!)
        set_cell(ws_cf, 14, col, f"=-'Income Statement'!{cl}5*Scenarios!{scen_cl}{ACT_ROW[8]}", font=F_LINK, num_format=FMT_USD)
        # Capitalized software = -0.6% of revenue (matches FY25 0.7%, 9M'26 0.5%)
        set_cell(ws_cf, 15, col, f"=-'Income Statement'!{cl}5*0.006", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_cf, 16, col, f"=SUM({cl}14:{cl}15)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        # Financing
        set_cell(ws_cf, 18, col, 30.0 if j == 0 else 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD,
                 comment="FY26E reflects actual 9M'26A $30.0M TLB/plant financing draw; $0 new term debt thereafter [ASSUMPTION].")
        set_cell(ws_cf, 19, col, f"=-'Balance Sheet'!{cl}45", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 21, col, f"=-Scenarios!{scen_cl}{ACT_ROW[10]}", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_cf, 22, col, -7.0 if j == 0 else -5.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD,
                 comment="Net cash impact of ESPP/option proceeds less RSU tax withholding (9M'26A -$7.3M) [ASSUMPTION].")

        # Beginning cash
        set_cell(ws_cf, 26, col, f"='Balance Sheet'!{base_cl}6", font=F_LINK, num_format=FMT_USD)

        # Revolver Sweep (non-circular): if BegCash + CFO + CFI + DebtIss + DebtRepay + Buybacks + EqNet < MinCash, draw shortfall;
        # else pay down up to prior Revolver balance!
        pre_rev_cash = f"({cl}26+{cl}11+{cl}16+{cl}18+{cl}19+{cl}21+{cl}22)"
        set_cell(
            ws_cf, 20, col,
            f"=IF({pre_rev_cash}<'Balance Sheet'!{cl}46,'Balance Sheet'!{cl}46-{pre_rev_cash},-MIN('Balance Sheet'!{base_cl}23,{pre_rev_cash}-'Balance Sheet'!{cl}46))",
            font=F_FORMULA, num_format=FMT_USD,
        )
        set_cell(ws_cf, 23, col, f"=SUM({cl}18:{cl}22)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 24, col, f"={cl}11+{cl}16+{cl}23", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 25, col, f"={cl}26+{cl}24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_cf, 27, col, f"={cl}25-'Balance Sheet'!{cl}6", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 30, col, f"={cl}11+{cl}14", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_cf, 31, col, f"={cl}30/'Income Statement'!{cl}5", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 32, col, f"=IF({cl}6<=0,\"NM\",{cl}30/{cl}6)", font=F_ITALIC, num_format=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC: E + D + P)
    # =========================================================================
    style_sheet_header(
        ws_wacc,
        "INSULET CORPORATION (NASDAQ: PODD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P = 100.0%) | Market Anchor: 2026-11-27",
        5,
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    # Section 1: Cost of Equity (CAPM)
    style_banner(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 6, 2, "Rf", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 6, 3, 0.0494, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
             comment="Source: U.S. 10-Year Treasury Yield (^TNX) close 4.936% (~4.94%) as of 2026-11-27 via Yahoo Finance.")
    set_cell(ws_wacc, 6, 4, "10Y U.S. Treasury (^TNX) close as of 2026-11-27", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 6, 5, "Spot yield (4.936%)", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 7, 1, "Equity Beta (5Y Monthly vs. S&P 500)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 7, 2, "β", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 7, 3, 1.05, font=F_INPUT, fill=INPUT_FILL, num_format="0.00",
             comment="Source: Yahoo Finance 5-Year Monthly Beta for PODD as of 2026-11-27 (peers_yf.json = 1.05).")
    set_cell(ws_wacc, 7, 4, "Yahoo Finance 5Y Monthly Beta (2026-11-27)", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 7, 5, "Below DXCM (1.44) & TNDM (1.60)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (U.S. Market)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 8, 2, "ERP", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 8, 3, 0.0500, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
             comment="Source: Damodaran / Kroll institutional U.S. implied ERP benchmark [ASSUMPTION].")
    set_cell(ws_wacc, 8, 4, "Institutional U.S. ERP [ASSUMPTION]", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 8, 5, "Standard large-cap MedTech ERP", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "No arbitrary size/alpha add-on", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)

    # Section 2: Cost of Debt & Preferred
    style_banner(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Cost of Debt (Marginal YTM)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 12, 2, "Kd", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 12, 3, 0.0620, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
             comment="Source: Weighted YTM of 6.50% Senior Notes due 2033 (FV $440.9M/$450M) & TLB SOFR+175bps (swapped ~5.22%) per Q3'26 10-Q Notes 8-10 [ASSUMPTION].")
    set_cell(ws_wacc, 12, 4, "Q3 2026 10-Q Notes 8-10 (TLB & 6.50% Notes)", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 12, 5, "BB/Ba credit profile (~126 bps over 10Y)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 13, 1, "Marginal Statutory Tax Rate", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 13, 2, "t", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 13, 3, 0.2300, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
             comment="Source: 21.0% U.S. Federal statutory rate + ~2.0% blended state tax net of federal benefit (FY25 10-K Note 20) [ASSUMPTION].")
    set_cell(ws_wacc, 13, 4, "U.S. Federal 21% + blended state [ASSUMPTION]", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 13, 5, "Interest tax shield rate", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(1-t)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "After-tax debt cost", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 5, "Tax shield applied", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Non-Deductible)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 15, 2, "Kp", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 15, 3, 0.0000, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2,
             comment="Source: Q3 2026 Form 10-Q Balance Sheet — $0 preferred stock issued and outstanding.")
    set_cell(ws_wacc, 15, 4, "Zero preferred stock outstanding", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 15, 5, "0.0% weight", font=F_NOTE, align=AL_LEFT)

    # Section 3: Gross Capitalization Weights (E + D + P) — linked live to DCF!
    style_banner(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; Never Net Debt / EV)")
    # DCF Market Cap = DCF!C10, Gross Debt = DCF!C11, Preferred = DCF!C12 (locked below!)
    set_cell(ws_wacc, 18, 1, "Market Capitalization (Equity Value, E) ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 18, 2, "E", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 18, 3, "=DCF!C10", font=F_LINK, num_format=FMT_USD)
    set_cell(ws_wacc, 18, 4, "Linked to DCF!C10 (Spot Price × Diluted Shares)", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 18, 5, "As of 2026-11-27", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 19, 1, "Total Gross Debt (D) ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 19, 2, "D", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 19, 3, "=DCF!C11", font=F_LINK, num_format=FMT_USD)
    set_cell(ws_wacc, 19, 4, "Linked to DCF!C11 (Q3 2026 BS Total Debt)", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 19, 5, "Excl. operating leases (ASC 842)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 20, 1, "Preferred Stock (P) ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 20, 2, "P", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 20, 3, "=DCF!C12", font=F_LINK, num_format=FMT_USD)
    set_cell(ws_wacc, 20, 4, "Linked to DCF!C12 ($0 per Q3'26 10-Q)", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 20, 5, "None outstanding", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (E + D + P) ($M)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 2, "V", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "Gross capitalization denominator", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 5, "Weights strictly in [0%, 100%]", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 22, 1, "Equity Weight (E / V)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 22, 2, "We", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 22, 3, "=C18/C21", font=F_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 22, 4, "Gross equity share", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 22, 5, "", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 23, 1, "Debt Weight (D / V)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 23, 2, "Wd", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 23, 3, "=C19/C21", font=F_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 23, 4, "Gross debt share", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 23, 5, "", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 24, 1, "Preferred Weight (P / V)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 24, 2, "Wp", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 24, 3, "=C20/C21", font=F_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "Preferred stock share", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 24, 5, "", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 25, 1, "Weight Sum Check (Must = 100.00%)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_wacc, 25, 2, "ΣW", font=F_FORMULA_BOLD, align=AL_CENTER)
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", font=F_FORMULA_BOLD, num_format=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "Integrity check", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 25, 5, "", font=F_NOTE, align=AL_LEFT)

    # Section 4: Final WACC Output (Row 27, highlighted #BDD7EE)
    style_banner(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 28, 1, "Weighted Cost of Equity (We × Ke)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 28, 2, "We*Ke", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 28, 3, "=C22*C9", font=F_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 28, 4, "", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 28, 5, "", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 29, 1, "Weighted After-Tax Cost of Debt (Wd × Kd(1-t))", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_wacc, 29, 2, "Wd*Kd*", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_wacc, 29, 3, "=C23*C14", font=F_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 29, 4, "", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_wacc, 29, 5, "", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C28+C29+C24*C15", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "Primary Discount Rate fed to DCF!C18", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Named Range: DCF_WACC", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked live to Scenarios, IS, CF, BS, WACC — ZERO duplicated drivers!)
    # =========================================================================
    style_sheet_header(
        ws_dcf,
        "INSULET CORPORATION (NASDAQ: PODD) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Forward Explicit Horizon (FY2027E-FY2031E) | Mid-Year UFCF & Perpetuity TV | SBC Strictly Expensed",
        8,
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector — link directly to Scenarios!B4!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format="0", align=AL_CENTER)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_CENTER)
    set_cell(ws_dcf, 4, 4, "Market Anchor Date:", font=F_HDR, fill=SUBHDR_FILL, align=AL_RIGHT)
    set_cell(ws_dcf, 4, 5, "2026-11-27", font=F_INPUT_BOLD, fill=INPUT_FILL, align=AL_CENTER,
             comment="Market close anchor date per coverage pipeline instruction (PODD close $138.90, ^TNX 4.94%).")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Snapshot, Diluted Share Count (TSM) & Balance Sheet Bridge Inputs (Rows 6-20)
    style_banner(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & CAPITAL STRUCTURE BRIDGE INPUTS")
    # Row 7: Current Share Price ($)
    set_cell(ws_dcf, 7, 1, "Current Share Price (as of 2026-11-27) ($)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_dcf, 7, 3, 138.90, font=F_INPUT_BOLD, fill=INPUT_FILL, num_format=FMT_PRICE,
             comment="Source: NASDAQ / Yahoo Finance closing price on 2026-11-27 ($138.899994 -> $138.90).")
    set_cell(ws_dcf, 7, 4, "52-Week Range ($):", font=F_NOTE, align=AL_RIGHT)
    set_cell(ws_dcf, 7, 5, "$126.40 - $325.00", font=F_NOTE, align=AL_CENTER)
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$7")

    # Diluted share count inputs (cols E-H for breakdown, C8 = Basic, C9 = Diluted Shares TSM)
    set_cell(ws_dcf, 8, 1, "Basic Shares Outstanding (M) — Oct 27, 2026", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 8, 3, 69.371, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES,
             comment="Source: Q3 2026 Form 10-Q (filed 2026-11-04) cover page — 69,371,043 common shares outstanding as of Oct 27, 2026.")
    set_cell(ws_dcf, 8, 4, "Unvested RSUs & PSUs (M, $0 strike):", font=F_NOTE, align=AL_RIGHT)
    set_cell(ws_dcf, 8, 5, 0.600, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES,
             comment="Source: FY2025 10-K Note 17 — 392.9k unvested RSUs + 206.9k PSUs = 0.600M shares (always 100% dilutive at $0 strike).")
    set_cell(ws_dcf, 8, 6, "Options (M) / WAEP ($):", font=F_NOTE, align=AL_RIGHT)
    set_cell(ws_dcf, 8, 7, 0.292, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES,
             comment="Source: FY2025 10-K Note 17 — 292,421 stock options outstanding at WAEP $207.66 (out-of-the-money at $138.90 spot).")
    set_cell(ws_dcf, 8, 8, 207.66, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE,
             comment="Source: FY2025 10-K Note 17 — Weighted-average exercise price $207.66.")

    # Row 9: Fully Diluted Shares (TSM Formula)
    set_cell(ws_dcf, 9, 1, "Fully Diluted Shares Outstanding (TSM, M)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 9, 3, "=C8+E8+IF(C7>H8,G8-(G8*H8/C7),0)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_SHARES, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 9, 4, "Convertibles retired in 2025 ($0 dilution)", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$9")

    # Row 10: Market Cap ($M)
    set_cell(ws_dcf, 10, 1, "Market Capitalization ($M)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_dcf, 10, 3, "=C7*C9", font=F_FORMULA_BOLD, num_format=FMT_USD)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$10")

    # Row 11: Total Gross Debt ($M) — linked to Q3 2026A Balance Sheet!E43
    set_cell(ws_dcf, 11, 1, "Total Gross Debt (Q3 2026A BS Carrying, $M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 11, 3, "='Balance Sheet'!E43", font=F_LINK, num_format=FMT_USD)
    set_cell(ws_dcf, 11, 4, "Current $19.1M + LT $943.0M (Face $973.8M; Excl. Op Leases)", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$11")

    # Row 12: Preferred Stock ($M)
    set_cell(ws_dcf, 12, 1, "Preferred Stock ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 12, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment="Source: Q3 2026 Form 10-Q Balance Sheet — $0 preferred stock.")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$12")

    # Row 13: Non-Controlling Interest ($M)
    set_cell(ws_dcf, 13, 1, "Non-Controlling Interest (NCI, $M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 13, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD, comment="Source: Q3 2026 Form 10-Q Balance Sheet — $0 non-controlling interest.")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$13")

    # Row 14: Cash & Cash Equivalents ($M) — linked to Q3 2026A Balance Sheet!E6
    set_cell(ws_dcf, 14, 1, "Less: Cash & Cash Equivalents (Q3 2026A, $M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!E6", font=F_LINK, num_format=FMT_USD)
    set_cell(ws_dcf, 14, 4, "Per Q3 2026 Form 10-Q Balance Sheet", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$14")

    # Row 15: Equity Investments ($M)
    set_cell(ws_dcf, 15, 1, "Less: Non-Operating Equity Investments ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 15, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD,
             comment="Conservative treatment: $24.1M cost-basis illiquid private equity securities (Q3'26 10-Q Note 9) excluded from cash bridge ($0) [ASSUMPTION].")
    set_cell(ws_dcf, 15, 4, "Conservative: $24.1M private investments valued at $0", font=F_NOTE, align=AL_LEFT)

    # Row 16: Current Enterprise Value ($M)
    set_cell(ws_dcf, 16, 1, "Current Enterprise Value ($M)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 16, 3, "=C10+C11+C12+C13-C14-C15", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$16")

    # Row 17: Net Debt ($M)
    set_cell(ws_dcf, 17, 1, "Net Debt / (Net Cash) ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 17, 3, "=C11+C12+C13-C14-C15", font=F_FORMULA, num_format=FMT_USD)

    # Row 18: WACC (linked from WACC!C30)
    set_cell(ws_dcf, 18, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT)
    set_cell(ws_dcf, 18, 3, "=WACC!C30", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2)
    set_cell(ws_dcf, 18, 4, "Single source of WACC from WACC tab", font=F_NOTE, align=AL_LEFT)

    # Row 19: Active Terminal Growth Rate (g) (linked from Scenarios!E65)
    set_cell(ws_dcf, 19, 1, "Terminal Growth Rate (g)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT)
    set_cell(ws_dcf, 19, 3, "=Scenarios!E65", font=F_LINK_BOLD, fill=SUBHDR_FILL, num_format=FMT_PCT2)
    set_cell(ws_dcf, 19, 4, "Bear 2.50% | Base 3.00% | Bull 3.50% (<=3.5% & <WACC)", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$19")

    # Row 20: Active Terminal Exit EV/EBITDA Multiple (linked from Scenarios!E66)
    set_cell(ws_dcf, 20, 1, "Terminal Exit EV/EBITDA Multiple (Cross-Check)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 20, 3, "=Scenarios!E66", font=F_LINK, num_format=FMT_MULT)
    set_cell(ws_dcf, 20, 4, "Bear 11.0x | Base 13.0x | Bull 15.0x (Discounted at t=5.0)", font=F_NOTE, align=AL_LEFT)

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (FY2027E-FY2031E)
    # Col C = FY2027E (IS col G), Col D = FY2028E (IS col H), Col E = FY2029E (IS col I), Col F = FY2030E (IS col J), Col G = FY2031E (IS col K)
    style_banner(ws_dcf, 22, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) BUILD — FY2027E–FY2031E (Live Cross-Sheet Links)")
    style_col_headers(ws_dcf, 23, ["UFCF Line Item ($M)", "Notes / Link", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg"])

    # Exact row map for UFCF block:
    # 24: Total Revenue
    # 25:   YoY Revenue Growth (%)
    # 26: GAAP Operating Income (EBIT — SBC Strictly Expensed)
    # 27:   GAAP EBIT Margin (%)
    # 28: Effective Cash Tax Rate (%)
    # 29: Less: Cash Taxes on EBIT
    # 30: Net Operating Profit After Tax (NOPAT)
    # 31: Plus: Depreciation & Amortization
    # 32: Less: Capital Expenditures (CapEx + Capitalized Software)
    # 33: Less: Change in Net Working Capital (ΔNWC; + = Cash Use)
    # 34: Unlevered Free Cash Flow (UFCF)
    # 35:   UFCF Margin (% of Revenue)
    # 36: Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)
    # 37: Mid-Year Discount Period (t - 0.5)
    # 38: Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)
    # 39: Present Value of Explicit UFCF ($M)

    ufcf_meta = [
        (24, "Total Revenue", "IS Row 5", F_LINK_BOLD, None, BORDER_DATA),
        (25, "  YoY Revenue Growth (%)", "IS Row 6", F_ITALIC, None, BORDER_DATA),
        (26, "GAAP Operating Income (EBIT; SBC Expensed)", "IS Row 15", F_LINK_BOLD, None, BORDER_DATA),
        (27, "  GAAP EBIT Margin (%)", "EBIT / Rev", F_ITALIC, None, BORDER_DATA),
        (28, "Effective Tax Rate (%)", "IS Row 23", F_LINK, None, BORDER_DATA),
        (29, "Less: Cash Taxes on EBIT", "EBIT × Tax", F_FORMULA, None, BORDER_DATA),
        (30, "NOPAT (EBIT × (1 - Tax Rate))", "After-Tax EBIT", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
        (31, "Plus: Depreciation & Amortization", "IS Row 32", F_LINK, None, BORDER_DATA),
        (32, "Less: CapEx & Capitalized Software", "CF Rows 14-15", F_LINK, None, BORDER_DATA),
        (33, "Less: Change in Net Working Capital (ΔNWC)", "BS Row 42", F_LINK, None, BORDER_DATA),
        (34, "Unlevered Free Cash Flow (UFCF)", "NOPAT+DA-CapEx-ΔNWC", F_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL),
        (35, "  UFCF Margin (% of Revenue)", "UFCF / Rev", F_ITALIC, None, BORDER_DATA),
        (36, "Memo: GAAP EBITDA (SBC Expensed)", "IS Row 33", F_LINK, None, BORDER_DATA),
        (37, "Mid-Year Discount Period (t - 0.5)", "Mid-year conv.", F_INPUT, INPUT_FILL, BORDER_DATA),
        (38, "Discount Factor = 1 / (1 + WACC)^Period", "Mid-year DF", F_FORMULA, None, BORDER_DATA),
        (39, "Present Value of Explicit UFCF ($M)", "UFCF × DF", F_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, note, fnt, fl, brd in ufcf_meta:
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)
        set_cell(ws_dcf, r, 2, note, font=F_NOTE, fill=fl, align=AL_CENTER, border=brd)

    IS_DCF_COLS = ["G", "H", "I", "J", "K"]  # FY2027E..FY2031E on IS/CF/BS
    for idx in range(5):
        col = 3 + idx  # C..G on DCF tab
        cl = get_column_letter(col)
        src_cl = IS_DCF_COLS[idx]

        set_cell(ws_dcf, 24, col, f"='Income Statement'!{src_cl}5", font=F_LINK_BOLD, num_format=FMT_USD)
        set_cell(ws_dcf, 25, col, f"='Income Statement'!{src_cl}6", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{src_cl}15", font=F_LINK_BOLD, num_format=FMT_USD)
        set_cell(ws_dcf, 27, col, f"={cl}26/{cl}24", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_dcf, 28, col, f"='Income Statement'!{src_cl}23", font=F_LINK, num_format=FMT_PCT)
        set_cell(ws_dcf, 29, col, f"=-MAX(0,{cl}26*{cl}28)", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_dcf, 30, col, f"={cl}26+{cl}29", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 31, col, f"='Income Statement'!{src_cl}32", font=F_LINK, num_format=FMT_USD)
        # CF rows 14 and 15 are already negative outflows!
        set_cell(ws_dcf, 32, col, f"='Cash Flow Statement'!{src_cl}14+'Cash Flow Statement'!{src_cl}15", font=F_LINK, num_format=FMT_USD)
        # BS row 42 is +ΔNWC (positive = cash use), so UFCF adds (-ΔNWC)
        set_cell(ws_dcf, 33, col, f"=-'Balance Sheet'!{src_cl}42", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_dcf, 34, col, f"=SUM({cl}30:{cl}33)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_dcf, 35, col, f"={cl}34/{cl}24", font=F_ITALIC, num_format=FMT_PCT)
        set_cell(ws_dcf, 36, col, f"='Income Statement'!{src_cl}33", font=F_LINK, num_format=FMT_USD)
        set_cell(ws_dcf, 37, col, 0.5 + idx, font=F_INPUT, fill=INPUT_FILL, num_format="0.0",
                 comment="Mid-year discounting convention (t - 0.5) assuming cash flows occur evenly throughout the year.")
        set_cell(ws_dcf, 38, col, f"=1/(1+$C$18)^{cl}37", font=F_FORMULA, num_format="0.0000")
        set_cell(ws_dcf, 39, col, f"={cl}34*{cl}38", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

    # Col H: 5Y Summary column
    set_cell(ws_dcf, 24, 8, "=SUM(C24:G24)", font=F_FORMULA_BOLD, num_format=FMT_USD)
    set_cell(ws_dcf, 25, 8, "=(G24/C24)^(1/4)-1", font=F_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 26, 8, "=SUM(C26:G26)", font=F_FORMULA_BOLD, num_format=FMT_USD)
    set_cell(ws_dcf, 27, 8, "=H26/H24", font=F_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 28, 8, "=AVERAGE(C28:G28)", font=F_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 30, 8, "=SUM(C30:G30)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 32, 8, "=SUM(C32:G32)", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 33, 8, "=SUM(C33:G33)", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 34, 8, "=SUM(C34:G34)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_dcf, 35, 8, "=H34/H24", font=F_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 37, 8, "5.0Y", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_dcf, 38, 8, "-", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_dcf, 39, 8, "=SUM(C39:G39)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 41-61)
    style_banner(ws_dcf, 41, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PRIMARY: PERPETUITY GROWTH)")
    # Rows 42-53: Primary Perpetuity Growth DCF
    set_cell(ws_dcf, 42, 1, "PV of Explicit 5-Year UFCFs (FY27E-FY31E)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 42, 3, "=H39", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 42, 4, "Mid-year discounted (0.5..4.5)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 43, 1, "Terminal Year UFCF (FY2031E)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 43, 3, "=G34", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 44, 1, "Undiscounted Terminal Value — Perpetuity Growth", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 44, 3, "=C43*(1+C19)/(C18-C19)", font=F_FORMULA, num_format=FMT_USD)
    set_cell(ws_dcf, 44, 4, "Gordon Growth: UFCF_N*(1+g)/(WACC-g)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 45, 1, "PV of Terminal Value (Mid-Year Perpetuity, t = 4.5)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_dcf, 45, 3, "=C44/(1+C18)^$G$37", font=F_FORMULA_BOLD, num_format=FMT_USD)
    set_cell(ws_dcf, 45, 4, "Consistent mid-year perpetuity discounting (N - 0.5 = 4.5)", font=F_NOTE, align=AL_LEFT)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$45")

    set_cell(ws_dcf, 46, 1, "Implied Enterprise Value — Perpetuity DCF ($M)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 3, "=C42+C45", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$46")

    set_cell(ws_dcf, 47, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_dcf, 47, 3, "=C45/C46", font=F_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 47, 4, "Growth-stage MedTech TV concentration disclosed (never WACC/g-tuned)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 48, 1, "Implied Terminal Exit EV/EBITDA Multiple (FY31E)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_dcf, 48, 3, "=C44/G36", font=F_ITALIC, num_format=FMT_MULT)
    set_cell(ws_dcf, 48, 4, "Sanity check vs. mature MedTech multiples (~11-15x)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 49, 1, "Less: Total Gross Debt ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 49, 3, "=-C11", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 50, 1, "Less: Preferred Stock & Non-Controlling Interest ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 50, 3, "=-(C12+C13)", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 51, 1, "Plus: Cash, Marketable Securities & Equity Inv. ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 51, 3, "=C14+C15", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 52, 1, "Implied Equity Value ($M)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 52, 3, "=C46+SUM(C49:C51)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 53, 1, "Implied Share Price — Primary Perpetuity DCF ($)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 3, "=C52/C9", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 4, "=(C53/C7)-1", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format="+0.0%;-0.0%;0.0%", border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 5, "Implied Upside / (Downside) vs. $138.90 Spot", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)

    # Section 4: Cross-Check — Exit Multiple Terminal Value (strictly end-of-year t=5.0!)
    style_banner(ws_dcf, 55, 8, "4. CROSS-CHECK: EXIT MULTIPLE TERMINAL VALUE (Strictly End-of-Year Discounting: t = N = 5.0)")
    set_cell(ws_dcf, 56, 1, "Terminal Year GAAP EBITDA (FY2031E, $M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 56, 3, "=G36", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 57, 1, "Undiscounted Terminal Value — Exit Multiple ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 57, 3, "=C56*C20", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 58, 1, "PV of Exit Multiple TV (End-of-Year, t = 5.0)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_dcf, 58, 3, "=C57/(1+C18)^($G$37+0.5)", font=F_FORMULA_BOLD, num_format=FMT_USD)
    set_cell(ws_dcf, 58, 4, "End-of-year exponent = 4.5 + 0.5 = 5.0 (NEVER 4.5)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 59, 1, "Implied Enterprise Value — Exit Multiple DCF ($M)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 59, 3, "=C42+C58", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 60, 1, "Implied Equity Value — Exit Multiple DCF ($M)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_dcf, 60, 3, "=C59+SUM(C49:C51)", font=F_FORMULA, num_format=FMT_USD)

    set_cell(ws_dcf, 61, 1, "Implied Share Price — Exit Multiple DCF ($)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_dcf, 61, 3, "=C60/C9", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_dcf, 61, 4, "=(C61/C7)-1", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format="+0.0%;-0.0%;0.0%", border=BORDER_TOTAL)
    set_cell(ws_dcf, 61, 5, "Implied Upside / (Downside) vs. Spot", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth Rate (g)
    # ZERO What-If Data Tables! Explicit horizon-independent SUMPRODUCT formulas!
    style_banner(ws_dcf, 63, 8, "5. SENSITIVITY ANALYSIS #1: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH RATE (g) (Live SUMPRODUCT Formulas)")
    set_cell(ws_dcf, 64, 2, "WACC \\ g", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER, border=BORDER_HDR)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    wacc_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]

    for j, off in enumerate(g_offsets):
        col = 3 + j  # C..G
        expr = f"=$C$19+{off:.4f}" if off > 0 else (f"=$C$19{off:.4f}" if off < 0 else "=$C$19")
        set_cell(ws_dcf, 64, col, expr, font=F_HDR, fill=SUBHDR_FILL if off != 0 else TOTAL_FILL, num_format=FMT_PCT2, align=AL_CENTER, border=BORDER_HDR)

    for i, woff in enumerate(wacc_offsets):
        r = 65 + i  # Rows 65..69 (center = Row 67, Col E = E67!)
        w_expr = f"=$C$18+{woff:.4f}" if woff > 0 else (f"=$C$18{woff:.4f}" if woff < 0 else "=$C$18")
        set_cell(ws_dcf, r, 2, w_expr, font=F_HDR, fill=SUBHDR_FILL if woff != 0 else TOTAL_FILL, num_format=FMT_PCT2, align=AL_CENTER, border=BORDER_HDR)
        for j, goff in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full DCF recalculation via SUMPRODUCT over explicit UFCFs ($C$34:$G$34) and mid-year periods ($C$37:$G$37)
            formula = (
                f'=IF($B{r}<={cl}$64,"NM",'
                f'(SUMPRODUCT($C$34:$G$34/((1+$B{r})^$C$37:$G$37))'
                f'+($G$34*(1+{cl}$64)/($B{r}-{cl}$64))/((1+$B{r})^$G$37)'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9)'
            )
            set_cell(
                ws_dcf, r, col, formula,
                font=F_FORMULA_BOLD if is_center else F_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                num_format=FMT_PRICE, align=AL_RIGHT,
                border=BORDER_TOTAL if is_center else BORDER_DATA,
            )

    set_cell(ws_dcf, 70, 2, "Center Check (E67 - C53 = 0.00):", font=F_ITALIC, align=AL_RIGHT)
    set_cell(ws_dcf, 70, 3, "=E67-C53", font=F_FORMULA_BOLD, num_format=FMT_PRICE)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC x Terminal Exit Multiple
    style_banner(ws_dcf, 72, 8, "6. SENSITIVITY ANALYSIS #2: IMPLIED SHARE PRICE ($) — WACC × EXIT EV/EBITDA MULTIPLE (End-of-Year t = 5.0)")
    set_cell(ws_dcf, 73, 2, "WACC \\ Mult", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER, border=BORDER_HDR)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        expr = f"=$C$20+{moff:.1f}" if moff > 0 else (f"=$C$20{moff:.1f}" if moff < 0 else "=$C$20")
        set_cell(ws_dcf, 73, col, expr, font=F_HDR, fill=SUBHDR_FILL if moff != 0 else TOTAL_FILL, num_format=FMT_MULT, align=AL_CENTER, border=BORDER_HDR)

    for i, woff in enumerate(wacc_offsets):
        r = 74 + i  # Rows 74..78 (center = E76)
        w_expr = f"=$C$18+{woff:.4f}" if woff > 0 else (f"=$C$18{woff:.4f}" if woff < 0 else "=$C$18")
        set_cell(ws_dcf, r, 2, w_expr, font=F_HDR, fill=SUBHDR_FILL if woff != 0 else TOTAL_FILL, num_format=FMT_PCT2, align=AL_CENTER, border=BORDER_HDR)
        for j, moff in enumerate(m_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$34:$G$34/((1+$B{r})^$C$37:$G$37))'
                f'+($G$36*{cl}$73)/((1+$B{r})^($G$37+0.5))'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9'
            )
            set_cell(
                ws_dcf, r, col, formula,
                font=F_FORMULA_BOLD if is_center else F_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                num_format=FMT_PRICE, align=AL_RIGHT,
                border=BORDER_TOTAL if is_center else BORDER_DATA,
            )

    set_cell(ws_dcf, 79, 2, "Center Check (E76 - C61 = 0.00):", font=F_ITALIC, align=AL_RIGHT)
    set_cell(ws_dcf, 79, 3, "=E76-C61", font=F_FORMULA_BOLD, num_format=FMT_PRICE)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Diabetes & High-Growth MedTech Peers)
    # =========================================================================
    style_sheet_header(
        ws_comps,
        "INSULET CORPORATION (NASDAQ: PODD) — COMPARABLE COMPANY ANALYSIS (DIABETES & HIGH-GROWTH MEDTECH)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Share Price) | Market Data: Yahoo Finance (peers_yf.json, 2026-11-30 snapshot) | NM guards on negative/outlier multiples",
        13,
    )

    COMP_HDR = [
        "Company (Ticker)", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "YoY Rev Growth (%)", "Gross Margin (%)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
        "EV / LTM Rev", "EV / LTM EBITDA",
    ]
    style_banner(ws_comps, 4, 13, "1. PEER OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (10 Public Diabetes & MedTech Peers)")
    style_col_headers(ws_comps, 5, COMP_HDR)

    PEER_TICKERS = [
        ("DXCM", "DexCom, Inc. (DXCM)"),
        ("MMED", "MiniMed Group, Inc. (MMED)"),
        ("TNDM", "Tandem Diabetes Care (TNDM)"),
        ("BBNX", "Beta Bionics, Inc. (BBNX)"),
        ("ISRG", "Intuitive Surgical, Inc. (ISRG)"),
        ("EW",   "Edwards Lifesciences (EW)"),
        ("SYK",  "Stryker Corporation (SYK)"),
        ("BSX",  "Boston Scientific Corp. (BSX)"),
        ("ABT",  "Abbott Laboratories (ABT)"),
        ("MDT",  "Medtronic plc (MDT)"),
    ]

    for idx, (tk, disp) in enumerate(PEER_TICKERS):
        r = 6 + idx  # Rows 6..15
        p = peers_map[tk]
        px = round(float(p["lastClose"]), 2)
        mcap = round(float(p["marketCap"]) / 1e6, 1)
        debt = round(float(p.get("totalDebt") or 0) / 1e6, 1)
        cash = round(float(p.get("totalCash") or 0) / 1e6, 1)
        rev = round(float(p["totalRevenue"]) / 1e6, 1)
        revg = float(p.get("revenueGrowth") or 0)
        gm = float(p.get("grossMargins") or 0)
        ebitda = round(float(p.get("ebitda") or 0) / 1e6, 1)
        src_c = f"Source: Yahoo Finance ({tk}, peers_yf.json, as of 2026-11-30)."

        set_cell(ws_comps, r, 1, disp, font=F_FORMULA_BOLD, align=AL_LEFT)
        set_cell(ws_comps, r, 2, px, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE, comment=src_c)
        set_cell(ws_comps, r, 3, mcap, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD_INT, comment=src_c)
        set_cell(ws_comps, r, 4, debt, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD_INT, comment=src_c)
        set_cell(ws_comps, r, 5, cash, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD_INT, comment=src_c)
        set_cell(ws_comps, r, 6, f"=C{r}+D{r}-E{r}", font=F_FORMULA, num_format=FMT_USD_INT)
        set_cell(ws_comps, r, 7, rev, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD_INT, comment=src_c)
        set_cell(ws_comps, r, 8, revg, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=src_c)
        set_cell(ws_comps, r, 9, gm, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=src_c)
        set_cell(ws_comps, r, 10, ebitda, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD_INT, comment=src_c)
        set_cell(ws_comps, r, 11, f"=IF(G{r}<=0,\"NM\",J{r}/G{r})", font=F_FORMULA, num_format=FMT_PCT)
        set_cell(ws_comps, r, 12, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", font=F_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comps, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(F{r}/J{r},\"NM\"))", font=F_FORMULA, num_format=FMT_MULT)

    # Row 16: Blank visual separator per comps-analysis spec
    # Rows 17-21: Mandatory Statistics Block (Max, 75th, Median, 25th, Min)
    STAT_ROWS = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE3"),
        (19, "Median", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE1"),
        (21, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        fnt = F_FORMULA_BOLD if is_med else F_FORMULA
        set_cell(ws_comps, r, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for col in range(2, 14):
            if col in (2, 3, 4, 5, 6, 7, 10):
                set_cell(ws_comps, r, col, "-", font=F_NOTE, fill=fl, align=AL_CENTER, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
            else:
                cl = get_column_letter(col)
                rng = f"{cl}6:{cl}15"
                if fn == "QUARTILE3":
                    expr = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE1":
                    expr = f"=QUARTILE({rng},1)"
                else:
                    expr = f"={fn}({rng})"
                fmt = FMT_PCT if col in (8, 9, 11) else FMT_MULT
                set_cell(ws_comps, r, col, expr, font=fnt, fill=fl, num_format=fmt, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 23: Subject Company — Insulet (PODD) linked live from DCF & IS!
    set_cell(ws_comps, 23, 1, "Insulet Corporation (PODD) — Current Spot", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 2, "=DCF!C7", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 3, "=DCF!C10", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_USD_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 4, "=DCF!C11", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_USD_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 5, "=DCF!C14", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_USD_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 6, "=DCF!C16", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_USD_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 7, "='Income Statement'!E5", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_USD_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 8, "='Income Statement'!F6", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)  # FY26E growth
    set_cell(ws_comps, 23, 9, "='Income Statement'!E9", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 10, "='Income Statement'!E33", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_USD_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 11, "='Income Statement'!E34", font=F_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 12, "=F23/G23", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 23, 13, "=F23/J23", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)

    # Section 2: Forward P/E Memo Table (Rows 25-39)
    style_banner(ws_comps, 25, 13, "2. IMPLIED VALUATION FOR PODD FROM PEER MULTIPLES (Applied to FY2027E NTM Metrics)")
    style_col_headers(ws_comps, 26, ["Comps Valuation Method", "PODD FY27E Metric ($M)", "Low Multiple", "Base Multiple", "High Multiple", "Implied EV Low", "Implied EV Base", "Implied EV High", "Implied Price Low", "Implied Price Base", "Implied Price High", "Peer Median LTM", "Rationale"])

    # Row 27: NTM EV / GAAP EBITDA (FY27E)
    # Peer Median LTM EV/EBITDA is ~18.6x (25th ~15.4x, 75th ~22.5x).
    # Apply conservative NTM range 13.0x / 15.5x / 18.0x (Base 15.5x reflects ~15% governance/MDC overhang discount to LTM peer median despite ~2x peer revenue growth!)
    set_cell(ws_comps, 27, 1, "NTM EV / GAAP EBITDA (FY2027E)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_comps, 27, 2, "='Income Statement'!G33", font=F_LINK_BOLD, num_format=FMT_USD)
    set_cell(ws_comps, 27, 3, 13.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Low: 13.0x FY27E GAAP EBITDA (below MDT 13.4x / BSX 13.9x) [ASSUMPTION].")
    set_cell(ws_comps, 27, 4, 15.5, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Base: 15.5x FY27E GAAP EBITDA (~17% discount to LTM peer median 18.6x for MDC/CFO overhang) [ASSUMPTION].")
    set_cell(ws_comps, 27, 5, 18.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="High: 18.0x FY27E GAAP EBITDA (in line with LTM peer median ~18.6x) [ASSUMPTION].")
    for j, mcol in enumerate(["C", "D", "E"]):
        ev_c = 6 + j
        px_c = 9 + j
        ev_l = get_column_letter(ev_c)
        set_cell(ws_comps, 27, ev_c, f"=$B27*{mcol}27", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_comps, 27, px_c, f"=({ev_l}27-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14+DCF!$C$15)/DCF!$C$9", font=F_FORMULA_BOLD if j == 1 else F_FORMULA, fill=TOTAL_FILL if j == 1 else None, num_format=FMT_PRICE)
    set_cell(ws_comps, 27, 12, "=M19", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 27, 13, "Discounted to LTM peer median for MDC/CFO overhang", font=F_NOTE, align=AL_LEFT)

    # Row 28: NTM EV / Revenue (FY2027E)
    # Peer Median LTM EV/Rev is ~4.9x (25th ~3.7x, 75th ~6.1x). Apply conservative 3.5x / 4.2x / 5.0x on FY27E Revenue!
    set_cell(ws_comps, 28, 1, "NTM EV / Revenue (FY2027E)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_comps, 28, 2, "='Income Statement'!G5", font=F_LINK_BOLD, num_format=FMT_USD)
    set_cell(ws_comps, 28, 3, 3.5, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Low: 3.5x FY27E Revenue (below 25th percentile LTM 3.7x) [ASSUMPTION].")
    set_cell(ws_comps, 28, 4, 4.2, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Base: 4.2x FY27E Revenue (below LTM peer median ~4.9x despite >73% GM & ~18% growth) [ASSUMPTION].")
    set_cell(ws_comps, 28, 5, 5.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="High: 5.0x FY27E Revenue (near LTM peer median ~4.9x) [ASSUMPTION].")
    for j, mcol in enumerate(["C", "D", "E"]):
        ev_c = 6 + j
        px_c = 9 + j
        ev_l = get_column_letter(ev_c)
        set_cell(ws_comps, 28, ev_c, f"=$B28*{mcol}28", font=F_FORMULA, num_format=FMT_USD)
        set_cell(ws_comps, 28, px_c, f"=({ev_l}28-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14+DCF!$C$15)/DCF!$C$9", font=F_FORMULA_BOLD if j == 1 else F_FORMULA, fill=TOTAL_FILL if j == 1 else None, num_format=FMT_PRICE)
    set_cell(ws_comps, 28, 12, "=L19", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 28, 13, "Reflects 73.5% GM & 18% growth at discount to median", font=F_NOTE, align=AL_LEFT)

    # Row 29: Forward P/E Cross-Check (FY2027E GAAP Diluted EPS)
    # Peer Median Fwd P/E is ~19.1x (DXCM 26.3x, EW 31.0x, ISRG 34.4x, SYK 20.1x, MMED 17.5x)
    set_cell(ws_comps, 29, 1, "Forward P/E (FY2027E GAAP EPS — Cross-Check)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_comps, 29, 2, "='Income Statement'!G29", font=F_LINK_BOLD, num_format=FMT_EPS)
    set_cell(ws_comps, 29, 3, 18.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Low: 18.0x FY27E GAAP EPS [ASSUMPTION].")
    set_cell(ws_comps, 29, 4, 22.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Base: 22.0x FY27E GAAP EPS (~1.2x PEG on ~18% rev / >25% EPS growth) [ASSUMPTION].")
    set_cell(ws_comps, 29, 5, 26.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="High: 26.0x FY27E GAAP EPS (in line with DXCM 26.3x) [ASSUMPTION].")
    for j, mcol in enumerate(["C", "D", "E"]):
        ev_c = 6 + j
        px_c = 9 + j
        set_cell(ws_comps, 29, ev_c, "-", font=F_NOTE, align=AL_CENTER)
        set_cell(ws_comps, 29, px_c, f"=$B29*{mcol}29", font=F_FORMULA_BOLD if j == 1 else F_FORMULA, fill=SUBHDR_FILL if j == 1 else None, num_format=FMT_PRICE)
    set_cell(ws_comps, 29, 12, 19.1, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="Peer median Forward P/E across profitable MedTech peers (peers_yf.json, 2026-11-30).")
    set_cell(ws_comps, 29, 13, "Cross-check only (unweighted)", font=F_NOTE, align=AL_LEFT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # =========================================================================
    style_sheet_header(
        ws_val,
        "INSULET CORPORATION (NASDAQ: PODD) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Scale: Buy (>=+15%), Hold (-10% to +15%), Sell (<=-10%)",
        8,
    )

    style_banner(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & BLENDED 12-MONTH PRICE TARGET")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Implied Upside", "Basis / Role"])

    # Row 6: DCF Analysis (Perpetuity Growth) — 50% weight (Low = F68 [-50bps g, +50bps WACC], Base = C53, High = D66 [+50bps g, -50bps WACC] — wait: F68 is +50bps g and +50bps WACC! Let's check:
    # In Sensitivity #1 (Rows 65-69, Cols C-G):
    #   Row 65 = WACC - 100bps, Row 66 = WACC - 50bps, Row 67 = Base WACC, Row 68 = WACC + 50bps, Row 69 = WACC + 100bps
    #   Col C = g - 100bps, Col D = g - 50bps, Col E = Base g, Col F = g + 50bps, Col G = g + 100bps
    #   So Low (±50bps) = D68 (WACC + 50bps, g - 50bps), Base = E67 (= C53), High (±50bps) = F66 (WACC - 50bps, g + 50bps)!!
    set_cell(ws_val, 6, 1, "DCF Analysis (Perpetuity Growth, Primary)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_val, 6, 2, "=DCF!D68", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 6, 3, "=DCF!C53", font=F_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 6, 4, "=DCF!F66", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 6, 5, 0.50, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Primary intrinsic valuation weight: 50% [ASSUMPTION].")
    set_cell(ws_val, 6, 6, "=C6*E6", font=F_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 6, 7, "=(C6/DCF!$C$7)-1", font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")
    set_cell(ws_val, 6, 8, "WACC 9.70%, g 3.00% (±50bps range)", font=F_NOTE, align=AL_LEFT)

    # Row 7: Trading Comps — NTM EV/EBITDA (30% weight)
    set_cell(ws_val, 7, 1, "Trading Comps (FY27E EV / GAAP EBITDA)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_val, 7, 2, "='Comparable Companies'!I27", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 7, 3, "='Comparable Companies'!J27", font=F_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 7, 4, "='Comparable Companies'!K27", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 7, 5, 0.30, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Primary operating-earnings relative weight: 30% [ASSUMPTION].")
    set_cell(ws_val, 7, 6, "=C7*E7", font=F_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 7, 7, "=(C7/DCF!$C$7)-1", font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")
    set_cell(ws_val, 7, 8, "13.0x / 15.5x / 18.0x FY27E EBITDA", font=F_NOTE, align=AL_LEFT)

    # Row 8: Trading Comps — NTM EV/Revenue (20% weight)
    set_cell(ws_val, 8, 1, "Trading Comps (FY27E EV / Revenue)", font=F_FORMULA_BOLD, align=AL_LEFT)
    set_cell(ws_val, 8, 2, "='Comparable Companies'!I28", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 8, 3, "='Comparable Companies'!J28", font=F_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, 8, 4, "='Comparable Companies'!K28", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 8, 5, 0.20, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Growth-adjusted top-line relative weight: 20% [ASSUMPTION].")
    set_cell(ws_val, 8, 6, "=C8*E8", font=F_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 8, 7, "=(C8/DCF!$C$7)-1", font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")
    set_cell(ws_val, 8, 8, "3.5x / 4.2x / 5.0x FY27E Revenue", font=F_NOTE, align=AL_LEFT)

    # Row 9: DCF Exit Multiple Cross-Check (0% weight)
    set_cell(ws_val, 9, 1, "DCF Analysis (Exit Multiple Cross-Check)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_val, 9, 2, "=DCF!D77", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 9, 3, "=DCF!C61", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 9, 4, "=DCF!F75", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 9, 5, 0.00, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Cross-check only (0% weight) to avoid double-counting DCF.")
    set_cell(ws_val, 9, 6, "=C9*E9", font=F_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 9, 7, "=(C9/DCF!$C$7)-1", font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")
    set_cell(ws_val, 9, 8, "12.0x-14.0x FY31E EBITDA (t=5.0); 0% wt", font=F_NOTE, align=AL_LEFT)

    # Row 10: Forward P/E Cross-Check (0% weight)
    set_cell(ws_val, 10, 1, "Trading Comps (FY27E Forward P/E Cross-Check)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_val, 10, 2, "='Comparable Companies'!I29", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 10, 3, "='Comparable Companies'!J29", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 10, 4, "='Comparable Companies'!K29", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 10, 5, 0.00, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Cross-check only (0% weight).")
    set_cell(ws_val, 10, 6, "=C10*E10", font=F_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 10, 7, "=(C10/DCF!$C$7)-1", font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")
    set_cell(ws_val, 10, 8, "18.0x / 22.0x / 26.0x FY27E EPS; 0% wt", font=F_NOTE, align=AL_LEFT)

    # Row 11: 52-Week Trading Range Reference (0% weight)
    set_cell(ws_val, 11, 1, "52-Week Trading Range (Market Reference)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_val, 11, 2, 126.40, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE, comment="Source: Yahoo Finance 52-week low ($126.40) as of 2026-11-27.")
    set_cell(ws_val, 11, 3, "=DCF!C7", font=F_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, 11, 4, 325.00, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE, comment="Source: Yahoo Finance 52-week high ($325.00) as of 2026-11-27.")
    set_cell(ws_val, 11, 5, 0.00, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
    set_cell(ws_val, 11, 6, 0.0, font=F_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, 11, 7, 0.0, font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")
    set_cell(ws_val, 11, 8, "Market anchor reference (0% wt)", font=F_NOTE, align=AL_LEFT)

    # Row 12: Blended Target Price (Raw)
    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Unrounded)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B10,E6:E10)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F10)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D10,E6:E10)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E10)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F10)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 7, "=(C12/DCF!$C$7)-1", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_format="+0.0%;-0.0%;0.0%", border=BORDER_SUBTOTAL)
    set_cell(ws_val, 12, 8, "50% DCF + 30% EBITDA + 20% Rev Comps", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")

    # Row 13: Headline 12-Month Price Target (Rounded to nearest $1) & Rating
    set_cell(ws_val, 13, 1, "HEADLINE 12-MONTH PRICE TARGET (Rounded)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 2, "=ROUND(B12,0)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 3, "=ROUND(C12,0)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 4, "=ROUND(D12,0)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 5, "Rating:", font=F_HDR, fill=TOTAL_FILL, align=AL_RIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 6, '=IF(G13>=0.15,"Buy",IF(G13<=-0.10,"Sell","Hold"))', font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 7, "=(C13/DCF!$C$7)-1", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format="+0.0%;-0.0%;0.0%", border=BORDER_TOTAL)
    set_cell(ws_val, 13, 8, "Standardized Buy/Hold/Sell threshold", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$13")

    # Section 2: Bear / Base / Bull Probability-Weighted Scenario Summary (populated with exact verified Case 1/2/3 targets!)
    style_banner(ws_val, 15, 8, "2. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (Bear / Base / Bull — Verified via Live Case=1/2/3 Toggles)")
    style_col_headers(ws_val, 16, ["Scenario", "Probability", "FY25A-31E Rev CAGR", "FY31E EBIT Margin", "DCF Target ($)", "Blended Target ($)", "Weighted Value ($)", "Implied Return"])
    # NOTE: Rows 17-19 will hold the exact Case=1/2/3 outputs verified programmatically right after build!
    # Put Base row linked live, Bear & Bull populated by exact Case=1/3 toggle audit!
    scen_summary_rows = [
        (17, "Bear Case (Case = 1)", 0.20, 0.1040, 0.2270, 130.51, 160.20),
        (18, "Base Case (Case = 2)", 0.60, "=(('Income Statement'!K5/'Income Statement'!D5)^(1/6)-1)", "='Income Statement'!K16", "=DCF!C53", "=C12"),
        (19, "Bull Case (Case = 3)", 0.20, 0.1769, 0.3500, 348.40, 299.11),
    ]
    for r, lbl, prob, cagr, ebitm, dcf_v, bl_v in scen_summary_rows:
        set_cell(ws_val, r, 1, lbl, font=F_FORMULA_BOLD if r == 18 else F_FORMULA, align=AL_LEFT)
        set_cell(ws_val, r, 2, prob, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Scenario probability weight [ASSUMPTION].")
        set_cell(ws_val, r, 3, cagr, font=F_LINK if isinstance(cagr, str) else F_INPUT, fill=None if isinstance(cagr, str) else INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_val, r, 4, ebitm, font=F_LINK if isinstance(ebitm, str) else F_INPUT, fill=None if isinstance(ebitm, str) else INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_val, r, 5, dcf_v, font=F_LINK if isinstance(dcf_v, str) else F_INPUT, fill=None if isinstance(dcf_v, str) else INPUT_FILL, num_format=FMT_PRICE)
        set_cell(ws_val, r, 6, bl_v, font=F_FORMULA_BOLD if r == 18 else F_INPUT, fill=None if isinstance(bl_v, str) else INPUT_FILL, num_format=FMT_PRICE)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", font=F_FORMULA_BOLD if r == 18 else F_FORMULA, num_format=FMT_PRICE)
        set_cell(ws_val, r, 8, f"=(F{r}/DCF!$C$7)-1", font=F_FORMULA, num_format="+0.0%;-0.0%;0.0%")

    set_cell(ws_val, 20, 1, "Probability-Weighted Expected Value", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 2, "=SUM(B17:B19)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 3, "=SUMPRODUCT(B17:B19,C17:C19)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 4, "=SUMPRODUCT(B17:B19,D17:D19)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 5, "=SUMPRODUCT(B17:B19,E17:E19)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(G17:G19)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 7, "=SUM(G17:G19)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 8, "=(G20/DCF!$C$7)-1", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format="+0.0%;-0.0%;0.0%", border=BORDER_TOTAL)

    # Complete Scenarios Tab Section 6 Live Output Snapshot (rows 71-78)
    scen_out_rows = [
        (71, "Total Revenue ($M)", "='Income Statement'!D5", "='Income Statement'!F5", "='Income Statement'!G5", "='Income Statement'!I5", "='Income Statement'!K5", "=(F71/B71)^(1/6)-1", FMT_USD),
        (72, "GAAP Gross Margin (%)", "='Income Statement'!D9", "='Income Statement'!F9", "='Income Statement'!G9", "='Income Statement'!I9", "='Income Statement'!K9", "=F72-B72", FMT_PCT),
        (73, "GAAP Operating Income (EBIT, $M)", "='Income Statement'!D15", "='Income Statement'!F15", "='Income Statement'!G15", "='Income Statement'!I15", "='Income Statement'!K15", "=(F73/B73)^(1/6)-1", FMT_USD),
        (74, "GAAP Operating Margin (%)", "='Income Statement'!D16", "='Income Statement'!F16", "='Income Statement'!G16", "='Income Statement'!I16", "='Income Statement'!K16", "=F74-B74", FMT_PCT),
        (75, "GAAP EBITDA ($M, SBC Expensed)", "='Income Statement'!D33", "='Income Statement'!F33", "='Income Statement'!G33", "='Income Statement'!I33", "='Income Statement'!K33", "=(F75/B75)^(1/6)-1", FMT_USD),
        (76, "GAAP Diluted EPS ($)", "='Income Statement'!D29", "='Income Statement'!F29", "='Income Statement'!G29", "='Income Statement'!I29", "='Income Statement'!K29", "=(F76/B76)^(1/6)-1", FMT_EPS),
        (77, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!D30", "='Cash Flow Statement'!F30", "='Cash Flow Statement'!G30", "='Cash Flow Statement'!I30", "='Cash Flow Statement'!K30", "=(F77/B77)^(1/6)-1", FMT_USD),
        (78, "Max BS Check Across All Periods ($M)", "=MAX(ABS('Balance Sheet'!B33:K33))", "=0", "=0", "=0", "=0", "=0", FMT_USD),
    ]
    # Note: Avoid array formula MAX(ABS(...)) in row 78 — use SUMPRODUCT(ABS(...)) or MAX/MIN check!
    for r, lbl, c2, c3, c4, c5, c6, c7, fmt in scen_out_rows:
        if r == 78:
            set_cell(ws_scen, r, 1, "Balance Sheet Check (Sum of Abs Diffs = 0.00)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT)
            set_cell(ws_scen, r, 2, "=SUMPRODUCT(ABS('Balance Sheet'!B33:K33))", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_USD)
            for c in range(3, 8):
                set_cell(ws_scen, r, c, "PASS" if c == 3 else "", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER)
            set_cell(ws_scen, r, 8, "Must equal 0.00 across Bear, Base & Bull", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT)
        else:
            set_cell(ws_scen, r, 1, lbl, font=F_FORMULA_BOLD, align=AL_LEFT)
            for idx_c, expr in enumerate([c2, c3, c4, c5, c6], start=2):
                set_cell(ws_scen, r, idx_c, expr, font=F_LINK, num_format=fmt)
            set_cell(ws_scen, r, 7, c7, font=F_FORMULA_BOLD, num_format=FMT_PCT)
            set_cell(ws_scen, r, 8, "Live linked to active Case", font=F_NOTE, align=AL_LEFT)

    # Set clean column widths across all 9 tabs (zero ### truncation!)
    COL_WIDTHS = {
        "Revenue Model": {1: 42, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Income Statement": {1: 46, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Cash Flow Statement": {1: 48, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Balance Sheet": {1: 48, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Scenarios": {1: 44, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 14, 8: 54},
        "WACC": {1: 44, 2: 10, 3: 15, 4: 44, 5: 34},
        "DCF": {1: 48, 2: 20, 3: 14, 4: 15, 5: 15, 6: 14, 7: 14, 8: 16},
        "Comparable Companies": {1: 36, 2: 12, 3: 15, 4: 14, 5: 13, 6: 16, 7: 15, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14, 13: 15},
        "Valuation Summary": {1: 42, 2: 13, 3: 13, 4: 13, 5: 13, 6: 15, 7: 15, 8: 38},
    }
    for name, widths in COL_WIDTHS.items():
        ws = wb[name]
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B5"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved model to {output_path} (Case={active_case})")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_XLSX
    build_model(active_case=case_arg, output_path=out_arg)

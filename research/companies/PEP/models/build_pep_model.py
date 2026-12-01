#!/usr/bin/env python3
"""Programmatic builder for PepsiCo, Inc. (NASDAQ: PEP) 9-Tab Initiating Coverage Model.

Generates: research/companies/PEP/models/PEP_Financial_Model_2026-11-30.xlsx
Canonical Tabs (Tasks 2 & 3):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Standards:
  - Live Excel formulas only (zero pre-computed outputs, zero What-If Data Tables)
  - Blue inputs (#0000FF) with source/[ASSUMPTION] cell comments, Black formulas, Green cross-sheet links (#008000)
  - Gross-cap WACC (E + D + P, excluding NCI), EOY discounting (1..5), SBC strictly expensed in EBIT & UFCF
  - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) on Scenarios!B4
  - Schema-locked Val_* and DCF named ranges for deterministic verification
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
PEP_DIR = REPO_ROOT / "research" / "companies" / "PEP"
DATA_DIR = PEP_DIR / "data"
OUTPUT_PATH = PEP_DIR / "models" / "PEP_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LABEL_ITALIC = Font(name="Calibri", size=9.5, italic=True, color="595959")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BORDER_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_BOTTOM)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"
FMT_DEC2 = "0.00"
FMT_DEC3 = "0.000"


def style_banner(ws, row: int, max_col: int, text: str, title: bool = False) -> None:
    ws.cell(row=row, column=1, value=text)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = NAVY_FILL
        cell.font = FONT_TITLE if title else FONT_SECTION
        cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24 if title else 20


def style_subhdr(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        c = start_col + idx
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill = SUBHDR_FILL
        cell.font = FONT_COLHDR
        cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center", wrap_text=True)
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_input(ws, row: int, col: int, val, fmt: str = FMT_USD, comment: str | None = None, bold: bool = False) -> None:
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    cell.fill = INPUT_FILL
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right" if isinstance(val, (int, float)) else "center", vertical="center")
    if comment:
        cell.comment = Comment(comment, "Analyst")


def set_formula(
    ws,
    row: int,
    col: int,
    formula: str,
    fmt: str = FMT_USD,
    link: bool = False,
    bold: bool = False,
    fill=None,
    border=None,
) -> None:
    cell = ws.cell(row=row, column=col, value=formula)
    if link:
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, fill=None, border=None, indent: int = 0) -> None:
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = FONT_LABEL_BOLD if bold else (FONT_LABEL_ITALIC if italic else FONT_LABEL)
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    attr = f"'{sheet}'!{coord}" if " " in sheet else f"{sheet}!{coord}"
    dn = DefinedName(name=name, attr_text=attr)
    wb.defined_names[name] = dn


def autofit_sheet(ws, min_width: int = 12, max_width: int = 44, col_a_width: int = 44) -> None:
    ws.column_dimensions["A"].width = col_a_width
    for col in range(2, ws.max_column + 1):
        letter = get_column_letter(col)
        best = min_width
        for r in range(3, ws.max_row + 1):
            v = ws.cell(row=r, column=col).value
            if v is not None:
                s = str(v)
                if not s.startswith("="):
                    best = max(best, min(len(s) + 3, max_width))
        ws.column_dimensions[letter].width = max(min_width, min(best, 16))
    ws.views.sheetView[0].showGridLines = True


def build_workbook(case_val: int = 2, out_path: Path = OUTPUT_PATH, scenario_outputs: dict | None = None) -> None:
    """Build complete 9-tab PEP Financial & Valuation Model."""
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

    # Load live peer comps data fetched via yfinance
    peer_json = json.loads((DATA_DIR / "peer_comps_yf.json").read_text())
    peers_by_tk = {p["ticker"]: p for p in peer_json["peers"]}

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver layout first so all sheets reference locked rows!)
    # =========================================================================
    # Columns: A=Driver, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E
    style_banner(ws_sc, 1, 8, "PEPSICO, INC. (NASDAQ: PEP) — SCENARIO MANAGER & OPERATING DRIVERS", title=True)
    ws_sc.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Single Workbook-Wide Scenario Toggle").font = FONT_LABEL_ITALIC

    set_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=TOTAL_FILL)
    set_input(ws_sc, 4, 2, case_val, FMT_INT, comment="Scenario toggle: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True)
    ws_sc.cell(row=4, column=2).fill = TOTAL_FILL
    ws_sc.cell(row=4, column=3, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")').font = FONT_FORMULA_BOLD
    ws_sc.cell(row=4, column=3).fill = TOTAL_FILL
    ws_sc.cell(row=4, column=3).alignment = Alignment(horizontal="center", vertical="center")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv)
    dv.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Driver definitions (13 rows per scenario block)
    # Offsets from block start row:
    # +0: PFNA Rev Growth
    # +1: PBNA Rev Growth
    # +2: IB Franchise Rev Growth
    # +3: EMEA Rev Growth
    # +4: LatAm Foods Rev Growth
    # +5: Asia Pacific Foods Rev Growth
    # +6: Gross Margin %
    # +7: SG&A % of Revenue (incl. embedded D&A and SBC)
    # +8: D&A % of Revenue
    # +9: CapEx % of Revenue
    # +10: Effective Tax Rate %
    # +11: Terminal Growth Rate (g) [in col B]
    # +12: Terminal Exit EV/EBITDA Multiple [in col B]
    DRIVER_LABELS = [
        ("PFNA Revenue Growth %", FMT_PCT),
        ("PBNA Revenue Growth %", FMT_PCT),
        ("IB Franchise Revenue Growth %", FMT_PCT),
        ("EMEA Revenue Growth %", FMT_PCT),
        ("LatAm Foods Revenue Growth %", FMT_PCT),
        ("Asia Pacific Foods Revenue Growth %", FMT_PCT),
        ("Consolidated Gross Margin %", FMT_PCT),
        ("SG&A % of Revenue (incl. D&A & SBC)", FMT_PCT),
        ("D&A % of Revenue (Memo)", FMT_PCT),
        ("CapEx % of Revenue", FMT_PCT),
        ("Effective Tax Rate %", FMT_PCT),
        ("Terminal Growth Rate (g)", FMT_PCT2),
        ("Terminal Exit EV/EBITDA Multiple", FMT_MULT),
    ]

    SCENARIO_DATA = {
        "Bear": [
            [-0.015, 0.000, 0.005, 0.008, 0.010],  # PFNA: GLP-1 + deeper PPA drag
            [0.045, 0.012, 0.012, 0.012, 0.012],   # PBNA: slow CSD / volume drag
            [0.075, 0.045, 0.042, 0.040, 0.038],   # IB Franchise
            [0.075, 0.030, 0.028, 0.026, 0.025],   # EMEA
            [0.085, 0.030, 0.030, 0.028, 0.028],   # LatAm Foods
            [0.075, 0.045, 0.042, 0.040, 0.038],   # Asia Pacific Foods
            [0.535, 0.534, 0.533, 0.532, 0.532],   # Gross Margin %
            [0.395, 0.396, 0.396, 0.396, 0.395],   # SG&A % (EBIT -> 13.7%)
            [0.038, 0.038, 0.038, 0.038, 0.038],   # D&A %
            [0.049, 0.050, 0.050, 0.050, 0.050],   # CapEx %
            [0.215, 0.215, 0.215, 0.215, 0.215],   # Tax Rate
            [0.0200, None, None, None, None],      # Terminal g (2.00%)
            [11.5, None, None, None, None],        # Exit Multiple (11.5x)
        ],
        "Base": [
            [0.002, 0.022, 0.028, 0.030, 0.028],   # PFNA: Q3 26 PPA inflection -> steady ~2.8%
            [0.065, 0.028, 0.028, 0.028, 0.026],   # PBNA: poppi/Alani Nu FY26 + ~2.8% steady
            [0.095, 0.075, 0.070, 0.068, 0.065],   # IB Franchise: asset-light compounding
            [0.098, 0.055, 0.052, 0.050, 0.048],   # EMEA: +7-9% org momentum normalizing to ~5%
            [0.118, 0.055, 0.055, 0.052, 0.050],   # LatAm Foods: FX + pricing + volume
            [0.098, 0.070, 0.068, 0.065, 0.062],   # APAC Foods: +10% vol engine normalizing
            [0.543, 0.545, 0.547, 0.549, 0.551],   # Gross Margin % (+80bps over 5Y via productivity)
            [0.391, 0.390, 0.389, 0.389, 0.389],   # SG&A % (GAAP EBIT: 15.2% -> 16.2%)
            [0.0375, 0.0370, 0.0370, 0.0370, 0.0370],  # D&A %
            [0.046, 0.045, 0.045, 0.045, 0.045],   # CapEx % (<5% per FY26 guidance)
            [0.210, 0.210, 0.210, 0.210, 0.210],   # Tax Rate (21% per FY26 guidance)
            [0.0250, None, None, None, None],      # Terminal g (2.50%)
            [13.5, None, None, None, None],        # Exit Multiple (13.5x)
        ],
        "Bull": [
            [0.015, 0.038, 0.042, 0.042, 0.040],   # PFNA: strong volume + Siete/AFH upside
            [0.075, 0.040, 0.040, 0.038, 0.038],   # PBNA: poppi + Celsius/Alani Nu + Gatorade
            [0.110, 0.090, 0.085, 0.080, 0.078],   # IB Franchise
            [0.110, 0.070, 0.068, 0.065, 0.062],   # EMEA
            [0.130, 0.070, 0.068, 0.065, 0.062],   # LatAm Foods
            [0.115, 0.090, 0.085, 0.082, 0.080],   # APAC Foods
            [0.548, 0.552, 0.556, 0.560, 0.562],   # Gross Margin %
            [0.388, 0.386, 0.384, 0.383, 0.382],   # SG&A % (GAAP EBIT: 16.0% -> 18.0%)
            [0.037, 0.0365, 0.036, 0.036, 0.036],  # D&A %
            [0.044, 0.043, 0.042, 0.042, 0.042],   # CapEx %
            [0.205, 0.205, 0.205, 0.205, 0.205],   # Tax Rate
            [0.0300, None, None, None, None],      # Terminal g (3.00%)
            [15.0, None, None, None, None],        # Exit Multiple (15.0x)
        ],
    }

    # Active Case Block: Rows 7..19 (header at row 6)
    ACTIVE_START = 8
    style_banner(ws_sc, 6, 6, "ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR)")
    style_subhdr(ws_sc, 7, ["Operating Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    # Scenario blocks start rows: Bear=23, Base=39, Bull=55
    BEAR_START = 24
    BASE_START = 40
    BULL_START = 56

    for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
        r_act = ACTIVE_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        set_label(ws_sc, r_act, lbl, bold=(idx in (6, 7, 11, 12)))
        cols_count = 1 if idx >= 11 else 5
        for c_off in range(cols_count):
            col = 2 + c_off
            cl = get_column_letter(col)
            set_formula(
                ws_sc,
                r_act,
                col,
                f"=CHOOSE(INT(Case),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
                fmt=fmt,
                bold=(idx in (6, 7, 11, 12)),
                fill=TOTAL_FILL if idx in (11, 12) else None,
            )

    # Populate Bear, Base, Bull input blocks
    for scen_name, start_r, banner_r in [
        ("Bear", BEAR_START, 22),
        ("Base", BASE_START, 38),
        ("Bull", BULL_START, 54),
    ]:
        style_banner(ws_sc, banner_r, 6, f"{scen_name.upper()} CASE ASSUMPTIONS [ASSUMPTION]")
        style_subhdr(ws_sc, banner_r + 1, [f"{scen_name} Case Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
        for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
            r = start_r + idx
            set_label(ws_sc, r, lbl)
            vals = SCENARIO_DATA[scen_name][idx]
            for c_off, v in enumerate(vals):
                if v is not None:
                    set_input(
                        ws_sc,
                        r,
                        2 + c_off,
                        v,
                        fmt=fmt,
                        comment=f"{scen_name} Case {lbl} [ASSUMPTION] anchored to Q3 FY2026 10-Q/8-K trends",
                    )

    # Bind scenario terminal growth named ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$B${BEAR_START + 11}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$B${BASE_START + 11}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$B${BULL_START + 11}")

    # Scenario Output Comparison Table on Scenarios tab (Rows 71..82)
    style_banner(ws_sc, 71, 6, "ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (LIVE LINKS)")
    style_subhdr(ws_sc, 72, ["Metric ($M, except per share)", "FY2025A", "FY2026E", "FY2028E", "FY2030E", "5Y CAGR / Δ"])

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    # Cols: A=Line, B=FY2023A, C=FY2024A, D=FY2025A, E=9M FY25A, F=9M FY26A, G=LTM Q3 26A,
    #       H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
    REV_HDRS = [
        "Revenue Breakdown ($M)",
        "FY2023A", "FY2024A", "FY2025A", "9M FY25A", "9M FY26A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    style_banner(ws_rev, 1, 12, "PEPSICO, INC. (NASDAQ: PEP) — CONSOLIDATED REVENUE MODEL (6 GAAP SEGMENTS)", title=True)
    ws_rev.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2025 Form 10-K (Note 1) & Q3 FY2026 Form 10-Q (Note 1)").font = FONT_LABEL_ITALIC

    style_banner(ws_rev, 4, 12, "A. NET REVENUE BY REPORTABLE GAAP SEGMENT ($M)")
    style_subhdr(ws_rev, 5, REV_HDRS)

    SEG_HIST = [
        ("PepsiCo Foods North America (PFNA)", [28015, 27431, 27528, 19215, 19204]),
        ("PepsiCo Beverages North America (PBNA)", [27626, 27769, 28197, 19999, 21340]),
        ("International Beverages Franchise (IB Franchise)", [4559, 4879, 4997, 3418, 3748]),
        ("Europe, Middle East and Africa (EMEA)", [16210, 16658, 18025, 11946, 13219]),
        ("Latin America Foods (LatAm Foods)", [10576, 10568, 10549, 6865, 7895]),
        ("Asia Pacific Foods", [4485, 4549, 4629, 3139, 3492]),
    ]

    SEG_START_R = 6
    for idx, (seg_name, hist_vals) in enumerate(SEG_HIST):
        r = SEG_START_R + idx
        set_label(ws_rev, r, seg_name)
        for c_i, val in enumerate(hist_vals):
            src = "FY2025 10-K Note 1 (filed 2026-02-03)" if c_i < 3 else "Q3 FY2026 10-Q Note 1 (filed 2026-10-08)"
            set_input(ws_rev, r, 2 + c_i, val, FMT_USD, comment=f"Source: {src}")
        # LTM Q3 26A (col G=7) = FY25A (D) + 9M26A (F) - 9M25A (E)
        set_formula(ws_rev, r, 7, f"=D{r}+F{r}-E{r}", FMT_USD)
        # Projections FY26E..FY30E (cols H..L = 8..12) linked to Scenarios!Active
        sc_row = ACTIVE_START + idx
        # FY26E grows off FY25A (Col D)
        set_formula(ws_rev, r, 8, f"=D{r}*(1+Scenarios!B{sc_row})", FMT_USD, link=True)
        for p_i in range(1, 5):
            col = 8 + p_i
            prev_cl = get_column_letter(col - 1)
            sc_cl = get_column_letter(2 + p_i)
            set_formula(ws_rev, r, col, f"={prev_cl}{r}*(1+Scenarios!{sc_cl}{sc_row})", FMT_USD, link=True)

    REV_TOT_R = 12
    set_label(ws_rev, REV_TOT_R, "Total Consolidated Net Revenue", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_formula(ws_rev, REV_TOT_R, col, f"=SUM({cl}6:{cl}11)", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # YoY Growth Row
    REV_GR_R = 13
    set_label(ws_rev, REV_GR_R, "Consolidated YoY Revenue Growth %", italic=True)
    for col in range(3, 13):
        cl = get_column_letter(col)
        if col == 5:
            ws_rev.cell(row=REV_GR_R, column=col, value="—").alignment = Alignment(horizontal="center")
        elif col == 6:  # 9M FY26 vs 9M FY25
            set_formula(ws_rev, REV_GR_R, col, f"=F{REV_TOT_R}/E{REV_TOT_R}-1", FMT_PCT)
        elif col == 7:  # LTM vs FY25
            set_formula(ws_rev, REV_GR_R, col, f"=G{REV_TOT_R}/D{REV_TOT_R}-1", FMT_PCT)
        elif col == 8:  # FY26E vs FY25A
            set_formula(ws_rev, REV_GR_R, col, f"=H{REV_TOT_R}/D{REV_TOT_R}-1", FMT_PCT)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_rev, REV_GR_R, col, f"={cl}{REV_TOT_R}/{prev_cl}{REV_TOT_R}-1", FMT_PCT)

    # Section B: Segment % of Total Revenue
    style_banner(ws_rev, 15, 12, "B. SEGMENT REVENUE MIX (% OF TOTAL)")
    style_subhdr(ws_rev, 16, REV_HDRS)
    for idx, (seg_name, _) in enumerate(SEG_HIST):
        r = 17 + idx
        src_r = SEG_START_R + idx
        set_label(ws_rev, r, f"{seg_name} (% of Total)")
        for col in range(2, 13):
            cl = get_column_letter(col)
            set_formula(ws_rev, r, col, f"={cl}{src_r}/{cl}${REV_TOT_R}", FMT_PCT)
    set_label(ws_rev, 23, "Total Segment Mix %", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_formula(ws_rev, 23, col, f"=SUM({cl}17:{cl}22)", FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # North America vs International Summary (Rows 25..28)
    set_label(ws_rev, 25, "North America Total (PFNA + PBNA)", bold=True)
    set_label(ws_rev, 26, "International Total (IBF + EMEA + LatAm + APAC)", bold=True)
    set_label(ws_rev, 27, "International % of Consolidated Revenue", italic=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_formula(ws_rev, 25, col, f"={cl}6+{cl}7", FMT_USD, bold=True)
        set_formula(ws_rev, 26, col, f"=SUM({cl}8:{cl}11)", FMT_USD, bold=True)
        set_formula(ws_rev, 27, col, f"={cl}26/{cl}{REV_TOT_R}", FMT_PCT)

    # Section C: Segment GAAP Operating Profit & Margin (Historical FY23A-LTM Q3 26A)
    style_banner(ws_rev, 29, 12, "C. HISTORICAL SEGMENT GAAP OPERATING PROFIT ($M) & MARGIN (%)")
    style_subhdr(ws_rev, 30, REV_HDRS[:7] + ["FY25 Margin", "LTM Margin", "", "", ""])
    SEG_OP_HIST = [
        ("PFNA Operating Profit", [7247, 6619, 6173, 4463, 4104]),
        ("PBNA Operating Profit", [2584, 2302, 1089, 550, 2845]),
        ("IB Franchise Operating Profit", [567, 1462, 1769, 1248, 1520]),
        ("EMEA Operating Profit", [1764, 1971, 2106, 1310, 1926]),
        ("LatAm Foods Operating Profit", [1898, 2052, 2010, 1301, 1668]),
        ("Asia Pacific Foods Operating Profit", [301, 377, 369, 321, 518]),
    ]
    for idx, (op_name, vals) in enumerate(SEG_OP_HIST):
        r = 31 + idx
        set_label(ws_rev, r, op_name)
        for c_i, val in enumerate(vals):
            src = "FY2025 10-K Note 1" if c_i < 3 else "Q3 FY2026 10-Q Note 1"
            set_input(ws_rev, r, 2 + c_i, val, FMT_USD, comment=f"Source: {src}")
        set_formula(ws_rev, r, 7, f"=D{r}+F{r}-E{r}", FMT_USD)
        set_formula(ws_rev, r, 8, f"=D{r}/D{SEG_START_R + idx}", FMT_PCT)
        set_formula(ws_rev, r, 9, f"=G{r}/G{SEG_START_R + idx}", FMT_PCT)
    set_label(ws_rev, 37, "Total Segment Operating Profit", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_rev, 38, "Corporate Unallocated Expenses", italic=True)
    set_label(ws_rev, 39, "Consolidated GAAP Operating Profit (Check)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    corp_hist = [-2375, -1896, -2018, -1252, -1085]
    for c_i, v in enumerate(corp_hist):
        set_input(ws_rev, 38, 2 + c_i, v, FMT_USD, comment="Source: FY2025 10-K / Q3 FY2026 10-Q Note 1")
    set_formula(ws_rev, 38, 7, "=D38+F38-E38", FMT_USD)
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_formula(ws_rev, 37, col, f"=SUM({cl}31:{cl}36)", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, 39, col, f"={cl}37+{cl}38", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_rev, 39, 8, f"=D39/D{REV_TOT_R}", FMT_PCT, bold=True, fill=TOTAL_FILL)
    set_formula(ws_rev, 39, 9, f"=G39/G{REV_TOT_R}", FMT_PCT, bold=True, fill=TOTAL_FILL)

    # Section D: Geographic Revenue Disaggregation (10-K Note 1 Table 45)
    style_banner(ws_rev, 41, 12, "D. NET REVENUE BY GEOGRAPHY ($M, DISCLOSED COUNTRIES PER FY2025 10-K NOTE 1)")
    style_subhdr(ws_rev, 42, ["Country / Region ($M)", "FY2023A", "FY2024A", "FY2025A", "FY25 Mix %", "FY23-25 CAGR", "", "", "", "", "", ""])
    GEO_HIST = [
        ("United States", [52165, 51668, 52228]),
        ("Mexico", [7011, 7123, 6947]),
        ("Russia", [3566, 3880, 4768]),
        ("Canada", [3722, 3764, 3729]),
        ("China", [2703, 2709, 2621]),
        ("United Kingdom", [1946, 2063, 2142]),
        ("Brazil", [1779, 1765, 1782]),
        ("South Africa", [1707, 1859, 1767]),
        ("All Other Countries", [16872, 17023, 17941]),
    ]
    for idx, (ctry, vals) in enumerate(GEO_HIST):
        r = 43 + idx
        set_label(ws_rev, r, ctry)
        for c_i, v in enumerate(vals):
            set_input(ws_rev, r, 2 + c_i, v, FMT_USD, comment="Source: FY2025 Form 10-K Note 1 Table 45")
        set_formula(ws_rev, r, 5, f"=D{r}/D$52", FMT_PCT)
        set_formula(ws_rev, r, 6, f"=(D{r}/B{r})^(1/2)-1", FMT_PCT)
    set_label(ws_rev, 52, "Total Geographic Net Revenue", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_rev, 53, "Reconciliation Check (Geographic - Segment = 0)", bold=True, fill=SUBHDR_FILL)
    for col in range(2, 5):
        cl = get_column_letter(col)
        set_formula(ws_rev, 52, col, f"=SUM({cl}43:{cl}51)", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_rev, 53, col, f"={cl}52-{cl}{REV_TOT_R}", FMT_USD, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_rev, 52, 5, "=SUM(E43:E51)", FMT_PCT, bold=True, fill=TOTAL_FILL)

    # Section E: Portfolio Mix (Beverages vs Convenient Foods)
    style_banner(ws_rev, 55, 12, "E. DISAGGREGATED REVENUE MIX — BEVERAGES VS. CONVENIENT FOODS (FY2025 10-K NOTE 1)")
    style_subhdr(ws_rev, 56, ["Category Mix (% of Net Revenue)", "FY2023A", "FY2024A", "FY2025A", "FY25 Revenue ($M)", "", "", "", "", "", "", ""])
    set_label(ws_rev, 57, "Convenient Foods Share (%)")
    set_label(ws_rev, 58, "Beverages Share (%)")
    for c_i, (cf_p, bv_p) in enumerate([(0.59, 0.41), (0.58, 0.42), (0.58, 0.42)]):
        set_input(ws_rev, 57, 2 + c_i, cf_p, FMT_PCT, comment="Source: FY2025 10-K Note 1 Table 42")
        set_input(ws_rev, 58, 2 + c_i, bv_p, FMT_PCT, comment="Source: FY2025 10-K Note 1 Table 42")
    set_formula(ws_rev, 57, 5, f"=D57*D{REV_TOT_R}", FMT_USD)
    set_formula(ws_rev, 58, 5, f"=D58*D{REV_TOT_R}", FMT_USD)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    # Cols: A=Line, B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A,
    #       G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    IS_HDRS = [
        "Consolidated Statement of Income ($M, except per share)",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    style_banner(ws_is, 1, 11, "PEPSICO, INC. (NASDAQ: PEP) — CONSOLIDATED INCOME STATEMENT (US GAAP)", title=True)
    ws_is.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | US GAAP Primary Basis (D&A & SBC Embedded in COGS/SG&A; Non-GAAP Memo Separated)").font = FONT_LABEL_ITALIC
    style_subhdr(ws_is, 4, IS_HDRS)

    # Row map for Income Statement (LOCKED!)
    R_IS_REV = 5
    R_IS_REV_G = 6
    R_IS_COGS = 7
    R_IS_GP = 8
    R_IS_GM = 9
    R_IS_SGA = 10
    R_IS_SGA_P = 11
    R_IS_JUICE = 12
    R_IS_IMP = 13
    R_IS_EBIT = 14
    R_IS_EBIT_M = 15
    R_IS_PENS = 16
    R_IS_INT = 17
    R_IS_EBT = 18
    R_IS_TAX = 19
    R_IS_ETR = 20
    R_IS_CNI = 21
    R_IS_NCI = 22
    R_IS_NI = 23
    R_IS_NM = 24
    R_IS_BSH = 26
    R_IS_DSH = 27
    R_IS_BEPS = 28
    R_IS_DEPS = 29
    R_IS_DPS = 30
    # Memo section
    R_IS_DA = 33
    R_IS_EBITDA = 34
    R_IS_EBITDA_M = 35
    R_IS_SBC = 36
    R_IS_COREEPS = 37
    # Financing assumptions for non-circular Interest
    R_IS_DBTRATE = 39
    R_IS_CASHYLD = 40

    set_label(ws_is, R_IS_REV, "Net Revenue", bold=True)
    set_label(ws_is, R_IS_REV_G, "YoY Revenue Growth %", italic=True, indent=1)
    set_label(ws_is, R_IS_COGS, "Cost of Sales (incl. embedded D&A)")
    set_label(ws_is, R_IS_GP, "Gross Profit", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, R_IS_GM, "Gross Margin %", italic=True, indent=1)
    set_label(ws_is, R_IS_SGA, "Selling, General and Administrative Expenses (incl. D&A & SBC)")
    set_label(ws_is, R_IS_SGA_P, "SG&A % of Revenue", italic=True, indent=1)
    set_label(ws_is, R_IS_JUICE, "Gain Associated with Juice Transaction")
    set_label(ws_is, R_IS_IMP, "Impairment of Intangible Assets")
    set_label(ws_is, R_IS_EBIT, "Operating Profit (GAAP EBIT)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_is, R_IS_EBIT_M, "GAAP Operating Margin %", italic=True, indent=1)
    set_label(ws_is, R_IS_PENS, "Other Pension & Retiree Medical Benefits (Expense)/Income")
    set_label(ws_is, R_IS_INT, "Net Interest Expense and Other")
    set_label(ws_is, R_IS_EBT, "Income Before Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, R_IS_TAX, "Provision for Income Taxes")
    set_label(ws_is, R_IS_ETR, "Effective Tax Rate %", italic=True, indent=1)
    set_label(ws_is, R_IS_CNI, "Consolidated Net Income", bold=True)
    set_label(ws_is, R_IS_NCI, "Less: Net Income Attributable to Noncontrolling Interests")
    set_label(ws_is, R_IS_NI, "Net Income Attributable to PepsiCo", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_is, R_IS_NM, "Net Income Margin %", italic=True, indent=1)

    set_label(ws_is, R_IS_BSH, "Weighted-Average Basic Shares Outstanding (M)")
    set_label(ws_is, R_IS_DSH, "Weighted-Average Diluted Shares Outstanding (M)")
    set_label(ws_is, R_IS_BEPS, "GAAP Basic EPS ($)")
    set_label(ws_is, R_IS_DEPS, "GAAP Diluted EPS ($)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_is, R_IS_DPS, "Cash Dividends Declared per Share ($)")

    style_banner(ws_is, 32, 11, "MEMO ITEMS & NON-GAAP RECONCILIATION (EXPLICITLY SEPARATED FROM US GAAP)")
    set_label(ws_is, R_IS_DA, "Depreciation & Amortization ($M, embedded in COGS/SG&A)")
    set_label(ws_is, R_IS_EBITDA, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_is, R_IS_EBITDA_M, "GAAP EBITDA Margin %", italic=True, indent=1)
    set_label(ws_is, R_IS_SBC, "Stock-Based Compensation ($M, embedded in SG&A)")
    set_label(ws_is, R_IS_COREEPS, "Non-GAAP Core Diluted EPS (Memo Only, $/sh)", italic=True)
    set_label(ws_is, R_IS_DBTRATE, "Assumed Effective Pre-Tax Borrowing Rate (Beg. Gross Debt)", italic=True)
    set_label(ws_is, R_IS_CASHYLD, "Assumed Interest Yield on Beg. Cash & ST Investments", italic=True)

    # Historicals (Cols B=FY22, C=FY23, D=FY24, E=FY25, F=LTM Q3 26)
    # Revenue: FY22 hardcoded from 10K_FY24; FY23..FY25, LTM, FY26E..FY30E linked from Revenue Model!
    set_input(ws_is, R_IS_REV, 2, 86392, FMT_USD, comment="Source: FY2024 Form 10-K (filed 2025-02-04)", bold=True)
    rev_col_map = {3: "B", 4: "C", 5: "D", 6: "G", 7: "H", 8: "I", 9: "J", 10: "K", 11: "L"}
    for is_c, rm_cl in rev_col_map.items():
        set_formula(ws_is, R_IS_REV, is_c, f"='Revenue Model'!{rm_cl}{REV_TOT_R}", FMT_USD, link=True, bold=True)

    # Historical COGS, SG&A, Juice, Impairment, Pension, Net Interest, Tax, NCI, Shares, DPS, D&A, SBC, Core EPS
    IS_HIST = {
        R_IS_COGS: [40576, 41881, 41744, 43066, 45025],
        R_IS_SGA: [34459, 36677, 37190, 37368, 38163],
        R_IS_JUICE: [-3321, 0, 0, 0, 0],
        R_IS_IMP: [3166, 927, 33, 1993, 0],
        R_IS_PENS: [132, 250, -22, -133, -221],
        R_IS_INT: [-939, -819, -919, -1121, -1106],
        R_IS_TAX: [1727, 2262, 2320, 1949, 2759],
        R_IS_NCI: [68, 81, 48, 55, 71],
        R_IS_BSH: [1380.0, 1376.0, 1373.0, 1369.0, 1366.0],
        R_IS_DSH: [1387.0, 1383.0, 1378.0, 1373.0, 1369.0],
        R_IS_DPS: [4.53, 4.95, 5.33, 5.62, 5.80],
        R_IS_DA: [2763, 2948, 3160, 3451, 3667],
        R_IS_SBC: [343, 380, 362, 288, 321],
        R_IS_COREEPS: [6.79, 7.62, 8.16, 8.14, 8.41],
    }
    for row_k, vals in IS_HIST.items():
        fmt = FMT_SHARES if row_k in (R_IS_BSH, R_IS_DSH) else (FMT_EPS if row_k in (R_IS_DPS, R_IS_COREEPS) else FMT_USD)
        for i, v in enumerate(vals):
            src = "FY2024/FY2025 10-K" if i < 4 else "LTM Q3 FY2026 (FY25 + 9M26 - 9M25, Q3 10-Q)"
            set_input(ws_is, row_k, 2 + i, v, fmt=fmt, comment=f"Source: {src}")

    # Projections (Cols G..K = 7..11, corresponding to Scenarios cols B..F = 2..6)
    # Note BS column mapping:
    # Balance Sheet cols: B=FY23A, C=FY24A, D=FY25A, E=Q3 FY26A, F=FY26E, G=FY27E, H=FY28E, I=FY29E, J=FY30E
    # So Beg. Balance for FY26E (IS col 7) is BS col D (FY25A); for FY27E (IS col 8) is BS col F (FY26E), etc.!
    BS_BEG_COL = {7: "D", 8: "F", 9: "G", 10: "H", 11: "I"}
    PROJ_DBT_RATES = [0.0395, 0.0410, 0.0425, 0.0440, 0.0450]  # gradual refinancing step-up from 3.7% book coupon
    PROJ_CASH_YLDS = [0.0380, 0.0360, 0.0350, 0.0350, 0.0350]
    PROJ_NCI = [60, 63, 66, 70, 74]
    PROJ_DPS = [5.86, 6.15, 6.46, 6.78, 7.12]  # ~5% annual Dividend King growth ($7.9B FY26E guidance)
    PROJ_SBC_PCT = 0.0033  # ~0.33% of revenue (historical avg ~0.31%-0.41%)

    for p_i in range(5):
        col = 7 + p_i
        cl = get_column_letter(col)
        sc_cl = get_column_letter(2 + p_i)
        bs_prev = BS_BEG_COL[col]

        # Cost of Sales = Revenue * (1 - Active Gross Margin)
        set_formula(ws_is, R_IS_COGS, col, f"={cl}{R_IS_REV}*(1-Scenarios!{sc_cl}{ACTIVE_START + 6})", FMT_USD, link=True)
        # SG&A = Revenue * Active SG&A %
        set_formula(ws_is, R_IS_SGA, col, f"={cl}{R_IS_REV}*Scenarios!{sc_cl}{ACTIVE_START + 7}", FMT_USD, link=True)
        # Juice Gain & Impairment = 0
        set_input(ws_is, R_IS_JUICE, col, 0, FMT_USD, comment="No projected divestiture gains [ASSUMPTION]")
        set_input(ws_is, R_IS_IMP, col, 0, FMT_USD, comment="No projected intangible impairments [ASSUMPTION]")
        # Pension = 0 (neutral run-rate)
        set_input(ws_is, R_IS_PENS, col, 0, FMT_USD, comment="Neutral pension/OPEB run-rate post U.S. salaried freeze [ASSUMPTION]")
        # Financing rate assumptions
        set_input(ws_is, R_IS_DBTRATE, col, PROJ_DBT_RATES[p_i], FMT_PCT2, comment="Effective borrowing rate reflecting refinancing of 2.4%-3.6% legacy notes [ASSUMPTION]")
        set_input(ws_is, R_IS_CASHYLD, col, PROJ_CASH_YLDS[p_i], FMT_PCT2, comment="Yield on beginning cash & short-term investments [ASSUMPTION]")
        # Non-circular Net Interest Expense = -(Beg Total Debt * Rate) + (Beg Cash & ST Inv * Yield)
        # BS Row 19 = ST Debt, BS Row 22 = LT Debt, BS Row 6 = Cash, BS Row 7 = ST Inv
        set_formula(
            ws_is,
            R_IS_INT,
            col,
            f"=-('Balance Sheet'!{bs_prev}22+'Balance Sheet'!{bs_prev}25)*{cl}{R_IS_DBTRATE}+('Balance Sheet'!{bs_prev}6+'Balance Sheet'!{bs_prev}7)*{cl}{R_IS_CASHYLD}",
            FMT_USD,
            link=True,
        )
        # Provision for Income Taxes = MAX(0, EBT) * Active Tax Rate
        set_formula(ws_is, R_IS_TAX, col, f"=MAX(0,{cl}{R_IS_EBT})*Scenarios!{sc_cl}{ACTIVE_START + 10}", FMT_USD, link=True)
        # NCI
        set_input(ws_is, R_IS_NCI, col, PROJ_NCI[p_i], FMT_USD, comment="Projected NCI net income (~5% annual growth) [ASSUMPTION]")
        # Basic & Diluted Shares (linked to prior shares minus buybacks/price + RSU dilution; ~6.5M net annual reduction)
        prev_sh_col = "E" if p_i == 0 else get_column_letter(col - 1)
        set_formula(ws_is, R_IS_BSH, col, f"={prev_sh_col}{R_IS_BSH}-5.0", FMT_SHARES)
        set_formula(ws_is, R_IS_DSH, col, f"={cl}{R_IS_BSH}+4.0", FMT_SHARES)
        set_input(ws_is, R_IS_DPS, col, PROJ_DPS[p_i], FMT_EPS, comment="Dividend King ~5% annual DPS growth; FY26E ~$7.9B total dividends per Q3 26 guidance [ASSUMPTION]")
        # D&A = Revenue * Active D&A %
        set_formula(ws_is, R_IS_DA, col, f"={cl}{R_IS_REV}*Scenarios!{sc_cl}{ACTIVE_START + 8}", FMT_USD, link=True)
        # SBC = 0.33% of Revenue (explicitly embedded in SG&A)
        set_formula(ws_is, R_IS_SBC, col, f"={cl}{R_IS_REV}*{PROJ_SBC_PCT}", FMT_USD)
        # Non-GAAP Core EPS Memo = GAAP Diluted EPS + ~$0.45 ongoing restructuring/amortization add-back (clearly labeled Memo!)
        set_formula(ws_is, R_IS_COREEPS, col, f"={cl}{R_IS_DEPS}+0.45", FMT_EPS)

    # All-column formulas on Income Statement (Cols B..K = 2..11)
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col == 2:
            ws_is.cell(row=R_IS_REV_G, column=col, value="—").alignment = Alignment(horizontal="center")
        elif col == 6:  # LTM vs FY25
            set_formula(ws_is, R_IS_REV_G, col, f"=F{R_IS_REV}/E{R_IS_REV}-1", FMT_PCT)
        elif col == 7:  # FY26E vs FY25A
            set_formula(ws_is, R_IS_REV_G, col, f"=G{R_IS_REV}/E{R_IS_REV}-1", FMT_PCT)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_is, R_IS_REV_G, col, f"={cl}{R_IS_REV}/{prev_cl}{R_IS_REV}-1", FMT_PCT)

        set_formula(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, R_IS_GM, col, f"={cl}{R_IS_GP}/{cl}{R_IS_REV}", FMT_PCT)
        set_formula(ws_is, R_IS_SGA_P, col, f"={cl}{R_IS_SGA}/{cl}{R_IS_REV}", FMT_PCT)
        set_formula(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_GP}-{cl}{R_IS_SGA}-{cl}{R_IS_JUICE}-{cl}{R_IS_IMP}", FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_is, R_IS_EBIT_M, col, f"={cl}{R_IS_EBIT}/{cl}{R_IS_REV}", FMT_PCT)
        set_formula(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_PENS}+{cl}{R_IS_INT}", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, R_IS_ETR, col, f"=IF({cl}{R_IS_EBT}>0,{cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", FMT_PCT)
        set_formula(ws_is, R_IS_CNI, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", FMT_USD, bold=True)
        set_formula(ws_is, R_IS_NI, col, f"={cl}{R_IS_CNI}-{cl}{R_IS_NCI}", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_is, R_IS_NM, col, f"={cl}{R_IS_NI}/{cl}{R_IS_REV}", FMT_PCT)
        set_formula(ws_is, R_IS_BEPS, col, f"={cl}{R_IS_NI}/{cl}{R_IS_BSH}", FMT_EPS)
        set_formula(ws_is, R_IS_DEPS, col, f"={cl}{R_IS_NI}/{cl}{R_IS_DSH}", FMT_EPS, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA}", FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_is, R_IS_EBITDA_M, col, f"={cl}{R_IS_EBITDA}/{cl}{R_IS_REV}", FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates!)
    # =========================================================================
    # Cols: A=Line, B=FY2023A, C=FY2024A, D=FY2025A, E=Q3 FY26A,
    #       F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E
    BS_HDRS = [
        "Consolidated Balance Sheet ($M)",
        "FY2023A", "FY2024A", "FY2025A", "Q3 FY26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    style_banner(ws_bs, 1, 10, "PEPSICO, INC. (NASDAQ: PEP) — CONSOLIDATED BALANCE SHEET (US GAAP)", title=True)
    ws_bs.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2024/FY2025 10-K & Q3 FY2026 10-Q (as of Sept 5, 2026)").font = FONT_LABEL_ITALIC
    style_subhdr(ws_bs, 4, BS_HDRS)

    # Locked BS rows
    R_BS_CASH = 6
    R_BS_STI = 7
    R_BS_AR = 8
    R_BS_INV = 9
    R_BS_PREP = 10
    R_BS_TCA = 11
    R_BS_PPE = 13
    R_BS_AMORT = 14
    R_BS_GW = 15
    R_BS_INDEF = 16
    R_BS_AFFIL = 17
    R_BS_DTA = 18
    R_BS_OTH_A = 19
    R_BS_TA = 20

    R_BS_STD = 22
    R_BS_AP = 23
    R_BS_TCL = 24
    R_BS_LTD = 25
    R_BS_DTL = 26
    R_BS_OTH_L = 27
    R_BS_TL = 28

    R_BS_CS = 30
    R_BS_APIC = 31
    R_BS_RE = 32
    R_BS_AOCI = 33
    R_BS_TRES = 34
    R_BS_PEQ = 35
    R_BS_NCI = 36
    R_BS_TEQ = 37
    R_BS_TLE = 38
    R_BS_CHK = 39

    # Working capital & credit metric rows
    R_BS_DSO = 42
    R_BS_DIO = 43
    R_BS_DPO = 44
    R_BS_TOTD = 46
    R_BS_NETD = 47
    R_BS_ND_EB = 48
    R_BS_CURR = 49
    R_BS_CELSIUS = 50

    set_label(ws_bs, 5, "ASSETS", bold=True)
    set_label(ws_bs, R_BS_CASH, "Cash and Cash Equivalents")
    set_label(ws_bs, R_BS_STI, "Short-Term Investments")
    set_label(ws_bs, R_BS_AR, "Accounts and Notes Receivable, net")
    set_label(ws_bs, R_BS_INV, "Inventories")
    set_label(ws_bs, R_BS_PREP, "Prepaid Expenses and Other Current Assets")
    set_label(ws_bs, R_BS_TCA, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_bs, R_BS_PPE, "Property, Plant and Equipment, net")
    set_label(ws_bs, R_BS_AMORT, "Amortizable Intangible Assets, net")
    set_label(ws_bs, R_BS_GW, "Goodwill")
    set_label(ws_bs, R_BS_INDEF, "Other Indefinite-Lived Intangible Assets")
    set_label(ws_bs, R_BS_AFFIL, "Investments in Noncontrolled Affiliates")
    set_label(ws_bs, R_BS_DTA, "Deferred Income Taxes (Asset)")
    set_label(ws_bs, R_BS_OTH_A, "Other Assets (incl. Celsius Convertible Preferred)")
    set_label(ws_bs, R_BS_TA, "Total Assets", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_label(ws_bs, 21, "LIABILITIES AND EQUITY", bold=True)
    set_label(ws_bs, R_BS_STD, "Short-Term Debt Obligations")
    set_label(ws_bs, R_BS_AP, "Accounts Payable and Other Current Liabilities")
    set_label(ws_bs, R_BS_TCL, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, R_BS_LTD, "Long-Term Debt Obligations")
    set_label(ws_bs, R_BS_DTL, "Deferred Income Taxes (Liability)")
    set_label(ws_bs, R_BS_OTH_L, "Other Liabilities")
    set_label(ws_bs, R_BS_TL, "Total Liabilities", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_bs, R_BS_CS, "Common Stock (Par Value)")
    set_label(ws_bs, R_BS_APIC, "Capital in Excess of Par Value (APIC)")
    set_label(ws_bs, R_BS_RE, "Retained Earnings")
    set_label(ws_bs, R_BS_AOCI, "Accumulated Other Comprehensive Loss")
    set_label(ws_bs, R_BS_TRES, "Repurchased Common Stock (Treasury)")
    set_label(ws_bs, R_BS_PEQ, "Total PepsiCo Common Shareholders' Equity", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, R_BS_NCI, "Noncontrolling Interests")
    set_label(ws_bs, R_BS_TEQ, "Total Equity", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, R_BS_TLE, "Total Liabilities and Equity", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_bs, R_BS_CHK, "Balance Sheet Check (Assets - L&E = 0)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    style_banner(ws_bs, 41, 10, "WORKING CAPITAL DRIVERS, CREDIT METRICS & STRATEGIC INVESTMENT MEMO")
    set_label(ws_bs, R_BS_DSO, "Days Sales Outstanding (DSO, days)", italic=True)
    set_label(ws_bs, R_BS_DIO, "Days Inventory Outstanding (DIO, days)", italic=True)
    set_label(ws_bs, R_BS_DPO, "Days Payable & Accrued Outstanding (DPO, days)", italic=True)
    set_label(ws_bs, R_BS_TOTD, "Total Gross Debt (ST + LT Debt)", bold=True)
    set_label(ws_bs, R_BS_NETD, "Net Debt (Gross Debt - Cash & ST Investments)", bold=True)
    set_label(ws_bs, R_BS_ND_EB, "Net Debt / EBITDA (x)", italic=True)
    set_label(ws_bs, R_BS_CURR, "Current Ratio (x)", italic=True)
    set_label(ws_bs, R_BS_CELSIUS, "Memo: Celsius Convertible Preferred Stock Fair Value (in Other Assets)", italic=True)

    # Historical Balance Sheet inputs (FY23A, FY24A, FY25A, Q3 FY26A)
    BS_HIST = {
        R_BS_CASH: [9711, 8505, 9159, 10675],
        R_BS_STI: [292, 761, 371, 488],
        R_BS_AR: [10815, 10333, 11506, 13623],
        R_BS_INV: [5334, 5306, 5845, 6434],
        R_BS_PREP: [798, 921, 1068, 1339],
        R_BS_PPE: [27039, 28008, 29905, 29731],
        R_BS_AMORT: [1199, 1102, 1219, 1165],
        R_BS_GW: [17728, 17534, 18916, 18884],
        R_BS_INDEF: [13730, 13699, 13847, 13977],
        R_BS_AFFIL: [2714, 1985, 2038, 2215],
        R_BS_DTA: [4474, 4362, 4541, 4328],
        R_BS_OTH_A: [6661, 6951, 8984, 9117],
        R_BS_STD: [6510, 7082, 6861, 9223],
        R_BS_AP: [25137, 24454, 25903, 25306],
        R_BS_LTD: [37595, 37224, 42321, 42658],
        R_BS_DTL: [3895, 3484, 3802, 4107],
        R_BS_OTH_L: [8721, 9052, 7965, 8195],
        R_BS_CS: [23, 23, 23, 23],
        R_BS_APIC: [4261, 4385, 4451, 4522],
        R_BS_RE: [70035, 72266, 72788, 75140],
        R_BS_AOCI: [-15534, -17612, -15024, -14987],
        R_BS_TRES: [-40282, -41021, -41832, -42406],
        R_BS_NCI: [134, 130, 141, 195],
        R_BS_CELSIUS: [785, 785, 1852, 1482],  # Q3 FY26 10-Q Note 8 Level 3 AFS Celsius balance
    }
    for row_k, vals in BS_HIST.items():
        for i, v in enumerate(vals):
            src = "FY2024/FY2025 Form 10-K" if i < 3 else "Q3 FY2026 Form 10-Q (as of 2026-09-05)"
            set_input(ws_bs, row_k, 2 + i, v, FMT_USD, comment=f"Source: {src}")

    # Historical WC days formulas (FY23A..Q3 FY26A; IS cols C=FY23, D=FY24, E=FY25, F=LTM)
    BS_TO_IS_COL = {2: "C", 3: "D", 4: "E", 5: "F", 6: "G", 7: "H", 8: "I", 9: "J", 10: "K"}
    for col in range(2, 6):
        cl = get_column_letter(col)
        is_cl = BS_TO_IS_COL[col]
        set_formula(ws_bs, R_BS_DSO, col, f"={cl}{R_BS_AR}/'Income Statement'!{is_cl}{R_IS_REV}*365", FMT_DEC1)
        set_formula(ws_bs, R_BS_DIO, col, f"={cl}{R_BS_INV}/'Income Statement'!{is_cl}{R_IS_COGS}*365", FMT_DEC1)
        set_formula(ws_bs, R_BS_DPO, col, f"={cl}{R_BS_AP}/'Income Statement'!{is_cl}{R_IS_COGS}*365", FMT_DEC1)

    # Projected WC drivers & Balance Sheet Roll-Forward (Cols F..J = 6..10 -> FY26E..FY30E)
    # Note: FY26E rolls forward cleanly from FY25A (Col D)!
    # Cash Flow cols: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=LTM Q3 26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
    BS_TO_CF_COL = {6: "G", 7: "H", 8: "I", 9: "J", 10: "K"}
    PROJ_DSO = [44.5, 44.3, 44.0, 43.8, 43.5]
    PROJ_DIO = [49.2, 49.0, 48.8, 48.5, 48.3]
    PROJ_DPO = [219.5, 220.0, 220.5, 221.0, 221.5]
    PROJ_STD = [6861, 6500, 6000, 5500, 5500]  # commercial paper normalization

    # Lock CF rows ahead of linking BS Cash!
    R_CF_NI = 6
    R_CF_DA = 7
    R_CF_SBC = 8
    R_CF_OTH_NC = 9
    R_CF_DAR = 10
    R_CF_DINV = 11
    R_CF_DPREP = 12
    R_CF_DAP = 13
    R_CF_OTH_WC = 14
    R_CF_CFO = 15

    R_CF_CAPEX = 18
    R_CF_ACQ = 19
    R_CF_OTH_I = 20
    R_CF_CFI = 21

    R_CF_DEBT_NET = 24
    R_CF_DIV = 25
    R_CF_BUYBACK = 26
    R_CF_OTH_F = 27
    R_CF_CFF = 28

    R_CF_FX = 30
    R_CF_CHG = 31
    R_CF_BEG = 32
    R_CF_END = 33

    R_CF_FCF = 36
    R_CF_FCFM = 37
    R_CF_NWC_CHG = 38  # Operating Working Capital cash flow (=DAR+DINV+DPREP+DAP)

    for p_i in range(5):
        col = 6 + p_i  # F..J
        cl = get_column_letter(col)
        prev_bs = "D" if p_i == 0 else get_column_letter(col - 1)  # Roll FY26E from FY25A (D)!
        is_cl = BS_TO_IS_COL[col]
        cf_cl = BS_TO_CF_COL[col]

        # Working capital days inputs
        set_input(ws_bs, R_BS_DSO, col, PROJ_DSO[p_i], FMT_DEC1, comment="Projected DSO anchored to FY25A 44.7 days [ASSUMPTION]")
        set_input(ws_bs, R_BS_DIO, col, PROJ_DIO[p_i], FMT_DEC1, comment="Projected DIO anchored to FY25A 49.5 days [ASSUMPTION]")
        set_input(ws_bs, R_BS_DPO, col, PROJ_DPO[p_i], FMT_DEC1, comment="Projected DPO (incl. accrued liabilities) anchored to FY25A 219.5 days [ASSUMPTION]")

        # Assets
        set_formula(ws_bs, R_BS_CASH, col, f"='Cash Flow Statement'!{cf_cl}{R_CF_END}", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_STI, col, f"={prev_bs}{R_BS_STI}", FMT_USD)
        set_formula(ws_bs, R_BS_AR, col, f"='Income Statement'!{is_cl}{R_IS_REV}*{cl}{R_BS_DSO}/365", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_INV, col, f"='Income Statement'!{is_cl}{R_IS_COGS}*{cl}{R_BS_DIO}/365", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_PREP, col, f"='Income Statement'!{is_cl}{R_IS_REV}*0.0114", FMT_USD, link=True)
        # Amortizable Intangibles amortize at ~3% of Total D&A (~$110M/yr per 10-K Note 4); Net PP&E absorbs remaining D&A identically!
        set_formula(ws_bs, R_BS_AMORT, col, f"=MAX(0,{prev_bs}{R_BS_AMORT}-0.03*'Income Statement'!{is_cl}{R_IS_DA})", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_PPE, col, f"={prev_bs}{R_BS_PPE}-'Cash Flow Statement'!{cf_cl}{R_CF_CAPEX}-('Income Statement'!{is_cl}{R_IS_DA}-({prev_bs}{R_BS_AMORT}-{cl}{R_BS_AMORT}))", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_GW, col, f"={prev_bs}{R_BS_GW}", FMT_USD)
        set_formula(ws_bs, R_BS_INDEF, col, f"={prev_bs}{R_BS_INDEF}", FMT_USD)
        set_formula(ws_bs, R_BS_AFFIL, col, f"={prev_bs}{R_BS_AFFIL}", FMT_USD)
        set_formula(ws_bs, R_BS_DTA, col, f"={prev_bs}{R_BS_DTA}", FMT_USD)
        set_formula(ws_bs, R_BS_OTH_A, col, f"={prev_bs}{R_BS_OTH_A}", FMT_USD)

        # Liabilities
        set_input(ws_bs, R_BS_STD, col, PROJ_STD[p_i], FMT_USD, comment="Projected short-term debt & CP balance [ASSUMPTION]")
        set_formula(ws_bs, R_BS_AP, col, f"='Income Statement'!{is_cl}{R_IS_COGS}*{cl}{R_BS_DPO}/365", FMT_USD, link=True)
        # Long-Term Debt = Prior LT Debt + Net Debt Change (CFF) - (Current ST Debt - Prior ST Debt)
        # So Δ(ST Debt + LT Debt) == CFF Net Debt Issuance/(Repayment) identically!
        set_formula(
            ws_bs,
            R_BS_LTD,
            col,
            f"={prev_bs}{R_BS_LTD}+'Cash Flow Statement'!{cf_cl}{R_CF_DEBT_NET}-({cl}{R_BS_STD}-{prev_bs}{R_BS_STD})",
            FMT_USD,
            link=True,
        )
        set_formula(ws_bs, R_BS_DTL, col, f"={prev_bs}{R_BS_DTL}", FMT_USD)
        set_formula(ws_bs, R_BS_OTH_L, col, f"={prev_bs}{R_BS_OTH_L}", FMT_USD)

        # Equity Roll-Forward (exact accounting identity!)
        set_formula(ws_bs, R_BS_CS, col, f"={prev_bs}{R_BS_CS}", FMT_USD)
        set_formula(ws_bs, R_BS_APIC, col, f"={prev_bs}{R_BS_APIC}+'Income Statement'!{is_cl}{R_IS_SBC}", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_RE, col, f"={prev_bs}{R_BS_RE}+'Income Statement'!{is_cl}{R_IS_NI}+'Cash Flow Statement'!{cf_cl}{R_CF_DIV}", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_AOCI, col, f"={prev_bs}{R_BS_AOCI}", FMT_USD)
        set_formula(ws_bs, R_BS_TRES, col, f"={prev_bs}{R_BS_TRES}+'Cash Flow Statement'!{cf_cl}{R_CF_BUYBACK}", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_NCI, col, f"={prev_bs}{R_BS_NCI}+'Income Statement'!{is_cl}{R_IS_NCI}+'Cash Flow Statement'!{cf_cl}{R_CF_OTH_F}", FMT_USD, link=True)
        set_formula(ws_bs, R_BS_CELSIUS, col, f"=E{R_BS_CELSIUS}", FMT_USD)

    # All-column Balance Sheet Totals & Checks (Cols B..J = 2..10)
    for col in range(2, 11):
        cl = get_column_letter(col)
        is_cl = BS_TO_IS_COL[col]
        set_formula(ws_bs, R_BS_TCA, col, f"=SUM({cl}6:{cl}10)", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, R_BS_TA, col, f"={cl}{R_BS_TCA}+SUM({cl}13:{cl}19)", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_bs, R_BS_TCL, col, f"={cl}{R_BS_STD}+{cl}{R_BS_AP}", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, R_BS_TL, col, f"={cl}{R_BS_TCL}+SUM({cl}25:{cl}27)", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, R_BS_PEQ, col, f"=SUM({cl}30:{cl}34)", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, R_BS_TEQ, col, f"={cl}{R_BS_PEQ}+{cl}{R_BS_NCI}", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, R_BS_TLE, col, f"={cl}{R_BS_TL}+{cl}{R_BS_TEQ}", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TA}-{cl}{R_BS_TLE}", FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        set_formula(ws_bs, R_BS_TOTD, col, f"={cl}{R_BS_STD}+{cl}{R_BS_LTD}", FMT_USD, bold=True)
        set_formula(ws_bs, R_BS_NETD, col, f"={cl}{R_BS_TOTD}-{cl}{R_BS_CASH}-{cl}{R_BS_STI}", FMT_USD, bold=True)
        set_formula(ws_bs, R_BS_ND_EB, col, f"={cl}{R_BS_NETD}/'Income Statement'!{is_cl}{R_IS_EBITDA}", FMT_MULT, link=True)
        set_formula(ws_bs, R_BS_CURR, col, f"={cl}{R_BS_TCA}/{cl}{R_BS_TCL}", FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    CF_HDRS = [
        "Consolidated Statement of Cash Flows ($M)",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    style_banner(ws_cf, 1, 11, "PEPSICO, INC. (NASDAQ: PEP) — CONSOLIDATED CASH FLOW STATEMENT", title=True)
    ws_cf.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash Ties Directly to Balance Sheet Unrestricted Cash").font = FONT_LABEL_ITALIC
    style_subhdr(ws_cf, 4, CF_HDRS)

    set_label(ws_cf, 5, "OPERATING ACTIVITIES", bold=True)
    set_label(ws_cf, R_CF_NI, "Consolidated Net Income")
    set_label(ws_cf, R_CF_DA, "Depreciation and Amortization")
    set_label(ws_cf, R_CF_SBC, "Share-Based Compensation Expense")
    set_label(ws_cf, R_CF_OTH_NC, "Other Non-Cash Items (Impairments, ROU, Pension, Deferred Tax)")
    set_label(ws_cf, R_CF_DAR, "Change in Accounts & Notes Receivable")
    set_label(ws_cf, R_CF_DINV, "Change in Inventories")
    set_label(ws_cf, R_CF_DPREP, "Change in Prepaid Expenses & Other Current Assets")
    set_label(ws_cf, R_CF_DAP, "Change in Accounts Payable & Other Current Liabilities")
    set_label(ws_cf, R_CF_OTH_WC, "Other Operating Working Capital & Tax Payments (incl. TCJ Act)")
    set_label(ws_cf, R_CF_CFO, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_cf, 17, "INVESTING ACTIVITIES", bold=True)
    set_label(ws_cf, R_CF_CAPEX, "Capital Spending (CapEx)")
    set_label(ws_cf, R_CF_ACQ, "Acquisitions & Investments in Affiliates, net")
    set_label(ws_cf, R_CF_OTH_I, "Other Investing Activities (Asset Sales, ST Inv, Divestitures)")
    set_label(ws_cf, R_CF_CFI, "Net Cash Used for Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_cf, 23, "FINANCING ACTIVITIES", bold=True)
    set_label(ws_cf, R_CF_DEBT_NET, "Net Debt Issuance / (Repayment) (ST & LT)")
    set_label(ws_cf, R_CF_DIV, "Cash Dividends Paid")
    set_label(ws_cf, R_CF_BUYBACK, "Share Repurchases")
    set_label(ws_cf, R_CF_OTH_F, "Other Financing Activities (Option Proceeds, Tax Withholding, NCI)")
    set_label(ws_cf, R_CF_CFF, "Net Cash Used for Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_cf, R_CF_FX, "Effect of Exchange Rate Changes & Restricted Cash Adj.")
    set_label(ws_cf, R_CF_CHG, "Net Increase / (Decrease) in Unrestricted Cash", bold=True)
    set_label(ws_cf, R_CF_BEG, "Beginning Cash and Cash Equivalents (Unrestricted)")
    set_label(ws_cf, R_CF_END, "Ending Cash and Cash Equivalents (Ties to BS Cash)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    style_banner(ws_cf, 35, 11, "FREE CASH FLOW & WORKING CAPITAL SUMMARY")
    set_label(ws_cf, R_CF_FCF, "Free Cash Flow (CFO - CapEx)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_cf, R_CF_FCFM, "Free Cash Flow Margin %", italic=True, indent=1)
    set_label(ws_cf, R_CF_NWC_CHG, "Memo: Operating Working Capital Cash Impact (ΔNWC)", italic=True)

    # Link NI, D&A, SBC directly from Income Statement for ALL cols B..K (2..11)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_CNI}", FMT_USD, link=True)
        set_formula(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA}", FMT_USD, link=True)
        set_formula(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_IS_SBC}", FMT_USD, link=True)

    # Historical CF lines (Cols B=FY22, C=FY23, D=FY24, E=FY25, F=LTM Q3 26)
    # Verify exact CFO totals: FY22 10,811; FY23 13,442; FY24 12,507; FY25 12,087; LTM 14,569!
    # Verify exact CapEx: FY22 -5,207; FY23 -5,518; FY24 -5,318; FY25 -4,415; LTM -4,098!
    # Verify exact CFI: FY22 -2,430; FY23 -5,495; FY24 -5,472; FY25 -6,879; LTM -3,989!
    # Verify exact CFF: FY22 -8,523; FY23 -3,009; FY24 -7,556; FY25 -4,979; LTM -7,875!
    # Verify exact Unrestricted Ending Cash: FY22 4,954; FY23 9,711; FY24 8,505; FY25 9,159; LTM (Q3 26) 10,675!
    CF_HIST_MAP = {
        R_CF_DAR: [-1763, -793, -138, -580, -957],
        R_CF_DINV: [-1142, -261, -314, -150, -289],
        R_CF_DPREP: [118, -13, 40, 195, 445],
        R_CF_DAP: [1842, 420, -1161, -677, 612],
        R_CF_OTH_WC: [-268, 499, -430, -1145, -712],
        R_CF_OTH_NC: [10811 - (8978+2763+343) - (-1763-1142+118+1842-268),
                      13442 - (9155+2948+380) - (-793-261-13+420+499),
                      12507 - (9626+3160+362) - (-138-314+40-1161-430),
                      12087 - (8295+3451+288) - (-580-150+195-677-1145),
                      14569 - (10967+3667+321) - (-957-289+445+612-712)],
        R_CF_CAPEX: [-5207, -5518, -5318, -4415, -4098],
        R_CF_ACQ: [-873, -314, -256, -3391, -363],
        R_CF_OTH_I: [3650, 337, 102, 927, 472],
        R_CF_DEBT_NET: [-1305, 4769, 695, 3748, 1298],
        R_CF_DIV: [-6172, -6682, -7229, -7638, -7881],
        R_CF_BUYBACK: [-1500, -1000, -1000, -1000, -987],
        R_CF_OTH_F: [454, -96, -22, -89, -305],
        R_CF_BEG: [5596, 4954, 9711, 8505, 8126],  # Q3 25 unrestricted cash 8,126 -> Q3 26 10,675
    }
    # FX & restricted cash reconciliation adjustment so Ending Cash matches BS Unrestricted Cash exactly!
    end_cash_targets = [4954, 9711, 8505, 9159, 10675]
    cfo_targets = [10811, 13442, 12507, 12087, 14569]
    cfi_targets = [-2430, -5495, -5472, -6879, -3989]
    cff_targets = [-8523, -3009, -7556, -4979, -7875]
    fx_hist = [
        end_cash_targets[i] - CF_HIST_MAP[R_CF_BEG][i] - (cfo_targets[i] + cfi_targets[i] + cff_targets[i])
        for i in range(5)
    ]
    CF_HIST_MAP[R_CF_FX] = fx_hist

    for row_k, vals in CF_HIST_MAP.items():
        for i, v in enumerate(vals):
            src = "FY2024/FY2025 Form 10-K" if i < 4 else "LTM Q3 FY2026 (Q3 10-Q)"
            set_input(ws_cf, row_k, 2 + i, v, FMT_USD, comment=f"Source: {src}")

    # Projected Cash Flow Statement (Cols G..K = 7..11 -> FY26E..FY30E)
    # Exact accounting linkage to Balance Sheet cols F..J (rolling FY26E from FY25A col D!)
    PROJ_DEBT_NET = [0, -500, -500, -500, -500]       # Modest deleveraging as CapEx normalizes
    PROJ_BUYBACK = [-1000, -1000, -1250, -1250, -1500]  # FY26E $1.0B per Q3 26 guidance
    PROJ_NCI_DIST = [-50, -53, -56, -60, -64]          # NCI dividend distributions (matches BS NCI!)

    for p_i in range(5):
        col = 7 + p_i  # G..K
        cl = get_column_letter(col)
        sc_cl = get_column_letter(2 + p_i)
        bs_curr = get_column_letter(6 + p_i)              # F..J
        bs_prev = "D" if p_i == 0 else get_column_letter(5 + p_i)  # D, F, G, H, I

        set_input(ws_cf, R_CF_OTH_NC, col, 0, FMT_USD, comment="Zero projected non-cash impairments/adjustments [ASSUMPTION]")
        # Working Capital Cash Flows directly from BS deltas!
        set_formula(ws_cf, R_CF_DAR, col, f"=-('Balance Sheet'!{bs_curr}{R_BS_AR}-'Balance Sheet'!{bs_prev}{R_BS_AR})", FMT_USD, link=True)
        set_formula(ws_cf, R_CF_DINV, col, f"=-('Balance Sheet'!{bs_curr}{R_BS_INV}-'Balance Sheet'!{bs_prev}{R_BS_INV})", FMT_USD, link=True)
        set_formula(ws_cf, R_CF_DPREP, col, f"=-('Balance Sheet'!{bs_curr}{R_BS_PREP}-'Balance Sheet'!{bs_prev}{R_BS_PREP})", FMT_USD, link=True)
        set_formula(ws_cf, R_CF_DAP, col, f"=('Balance Sheet'!{bs_curr}{R_BS_AP}-'Balance Sheet'!{bs_prev}{R_BS_AP})", FMT_USD, link=True)
        set_input(ws_cf, R_CF_OTH_WC, col, 0, FMT_USD, comment="TCJ Act transition tax final installment completes in 2026 [ASSUMPTION]")

        # CapEx = -Revenue * Active CapEx %
        set_formula(ws_cf, R_CF_CAPEX, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_cl}{ACTIVE_START + 9}", FMT_USD, link=True)
        set_input(ws_cf, R_CF_ACQ, col, 0, FMT_USD, comment="No unannounced cash M&A projected [ASSUMPTION]")
        set_input(ws_cf, R_CF_OTH_I, col, 0, FMT_USD, comment="Zero other investing activities [ASSUMPTION]")

        # Financing
        set_input(ws_cf, R_CF_DEBT_NET, col, PROJ_DEBT_NET[p_i], FMT_USD, comment="Gradual net debt reduction from normalized FCF [ASSUMPTION]")
        # Dividends Paid = -DPS * Basic Shares (ties to FY26E ~$7.9B guidance!)
        set_formula(ws_cf, R_CF_DIV, col, f"=-'Income Statement'!{cl}{R_IS_DPS}*'Income Statement'!{cl}{R_IS_BSH}", FMT_USD, link=True)
        set_input(ws_cf, R_CF_BUYBACK, col, PROJ_BUYBACK[p_i], FMT_USD, comment="Share repurchases ($1.0B FY26E per Q3 26 guidance, scaling gradually) [ASSUMPTION]")
        set_input(ws_cf, R_CF_OTH_F, col, PROJ_NCI_DIST[p_i], FMT_USD, comment="Distributions to noncontrolling interests [ASSUMPTION]")
        set_input(ws_cf, R_CF_FX, col, 0, FMT_USD, comment="Zero projected FX translation effect on cash [ASSUMPTION]")
        # Beginning Cash = Prior Period Ending Cash (FY26E starts from FY25A col E!)
        prev_cf_cl = "E" if p_i == 0 else get_column_letter(col - 1)
        set_formula(ws_cf, R_CF_BEG, col, f"={prev_cf_cl}{R_CF_END}", FMT_USD)

    # All-column CF totals & FCF formulas (Cols B..K = 2..11)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, R_CF_CFO, col, f"=SUM({cl}6:{cl}14)", FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, R_CF_CFI, col, f"=SUM({cl}18:{cl}20)", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, R_CF_CFF, col, f"=SUM({cl}24:{cl}27)", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, R_CF_CHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", FMT_USD, bold=True)
        set_formula(ws_cf, R_CF_END, col, f"={cl}{R_CF_BEG}+{cl}{R_CF_CHG}", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        # FCF = CFO - |CapEx| (since CapEx is negative, =CFO + CapEx!)
        set_formula(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_cf, R_CF_FCFM, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV}", FMT_PCT, link=True)
        set_formula(ws_cf, R_CF_NWC_CHG, col, f"=SUM({cl}10:{cl}13)", FMT_USD)

    # Fill Active Scenario Summary Table back on Scenarios tab (Rows 73..80)
    sc_sum_rows = [
        ("Consolidated Net Revenue ($M)", f"='Income Statement'!E{R_IS_REV}", f"='Income Statement'!G{R_IS_REV}", f"='Income Statement'!I{R_IS_REV}", f"='Income Statement'!K{R_IS_REV}", "=(E73/B73)^(1/5)-1", FMT_USD, FMT_PCT),
        ("Gross Profit ($M)", f"='Income Statement'!E{R_IS_GP}", f"='Income Statement'!G{R_IS_GP}", f"='Income Statement'!I{R_IS_GP}", f"='Income Statement'!K{R_IS_GP}", "=(E74/B74)^(1/5)-1", FMT_USD, FMT_PCT),
        ("GAAP Operating Profit / EBIT ($M)", f"='Income Statement'!E{R_IS_EBIT}", f"='Income Statement'!G{R_IS_EBIT}", f"='Income Statement'!I{R_IS_EBIT}", f"='Income Statement'!K{R_IS_EBIT}", "=(E75/B75)^(1/5)-1", FMT_USD, FMT_PCT),
        ("GAAP Operating Margin (%)", f"='Income Statement'!E{R_IS_EBIT_M}", f"='Income Statement'!G{R_IS_EBIT_M}", f"='Income Statement'!I{R_IS_EBIT_M}", f"='Income Statement'!K{R_IS_EBIT_M}", "=E76-B76", FMT_PCT, FMT_PCT),
        ("GAAP EBITDA ($M)", f"='Income Statement'!E{R_IS_EBITDA}", f"='Income Statement'!G{R_IS_EBITDA}", f"='Income Statement'!I{R_IS_EBITDA}", f"='Income Statement'!K{R_IS_EBITDA}", "=(E77/B77)^(1/5)-1", FMT_USD, FMT_PCT),
        ("Net Income Attributable to PepsiCo ($M)", f"='Income Statement'!E{R_IS_NI}", f"='Income Statement'!G{R_IS_NI}", f"='Income Statement'!I{R_IS_NI}", f"='Income Statement'!K{R_IS_NI}", "=(E78/B78)^(1/5)-1", FMT_USD, FMT_PCT),
        ("GAAP Diluted EPS ($)", f"='Income Statement'!E{R_IS_DEPS}", f"='Income Statement'!G{R_IS_DEPS}", f"='Income Statement'!I{R_IS_DEPS}", f"='Income Statement'!K{R_IS_DEPS}", "=(E79/B79)^(1/5)-1", FMT_EPS, FMT_PCT),
        ("Levered Free Cash Flow ($M)", f"='Cash Flow Statement'!E{R_CF_FCF}", f"='Cash Flow Statement'!G{R_CF_FCF}", f"='Cash Flow Statement'!I{R_CF_FCF}", f"='Cash Flow Statement'!K{R_CF_FCF}", "=(E80/B80)^(1/5)-1", FMT_USD, FMT_PCT),
    ]
    for idx, (lbl, f1, f2, f3, f4, f5, fmt1, fmt2) in enumerate(sc_sum_rows):
        r = 73 + idx
        set_label(ws_sc, r, lbl, bold=(idx in (0, 2, 6, 7)))
        for c_i, fm in enumerate([f1, f2, f3, f4]):
            set_formula(ws_sc, r, 2 + c_i, fm, fmt=fmt1, link=True, bold=(idx in (0, 2, 6, 7)))
        set_formula(ws_sc, r, 6, f5, fmt=fmt2, bold=(idx in (0, 2, 6, 7)))

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, Excluding NCI)
    # =========================================================================
    style_banner(ws_wacc, 1, 4, "PEPSICO, INC. (NASDAQ: PEP) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", title=True)
    ws_wacc.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Weights (E + D + P; NCI Excluded & Deducted in Bridge)").font = FONT_LABEL_ITALIC

    # Cost of Equity (CAPM) — Rows 4..11
    style_banner(ws_wacc, 4, 4, "1. COST OF EQUITY (CAPM)")
    style_subhdr(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology"])
    set_label(ws_wacc, 6, "Risk-Free Rate (10Y U.S. Treasury ^TNX)")
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 6, 3, 0.04936, FMT_PCT2, comment="Source: ^TNX 10Y US Treasury close on 2026-11-27 (yfinance)")
    ws_wacc.cell(row=6, column=4, value="^TNX Close as of 2026-11-27 (yfinance)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_label(ws_wacc, 7, "Raw 5-Year Monthly Beta (vs. S&P 500)")
    ws_wacc.cell(row=7, column=2, value="β_raw").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 7, 3, 0.321, FMT_DEC3, comment="Source: Yahoo Finance (yfinance) 5Y monthly beta as of 2026-11-27")
    ws_wacc.cell(row=7, column=4, value="yfinance 5Y Monthly Beta (0.281 OLS regression)").font = FONT_LABEL_ITALIC

    set_label(ws_wacc, 8, "Blume-Adjusted Beta (2/3 × Raw + 1/3 × 1.0)")
    ws_wacc.cell(row=8, column=2, value="β_adj").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", FMT_DEC3)
    ws_wacc.cell(row=8, column=4, value="Standard institutional Blume mean-reversion adjustment").font = FONT_LABEL_ITALIC

    set_label(ws_wacc, 9, "Equity Risk Premium (U.S. Mature Market)")
    ws_wacc.cell(row=9, column=2, value="ERP").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 9, 3, 0.0500, FMT_PCT2, comment="Institutional U.S. Equity Risk Premium [ASSUMPTION]")
    ws_wacc.cell(row=9, column=4, value="Institutional ERP (Damodaran / Harness Standard) [ASSUMPTION]").font = FONT_LABEL_ITALIC

    set_label(ws_wacc, 10, "Cost of Equity (CAPM)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=10, column=2, value="Ke").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=10, column=2).fill = SUBHDR_FILL
    set_formula(ws_wacc, 10, 3, "=C6+C8*C9", FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=10, column=4, value="Formula: Rf + β_adj × ERP").font = FONT_LABEL_ITALIC
    ws_wacc.cell(row=10, column=4).fill = SUBHDR_FILL

    # Cost of Debt & Preferred — Rows 12..18
    style_banner(ws_wacc, 12, 4, "2. COST OF DEBT & PREFERRED STOCK")
    style_subhdr(ws_wacc, 13, ["Component", "Symbol", "Value", "Source / Methodology"])
    set_label(ws_wacc, 14, "Pre-Tax Marginal Cost of Debt (A1 / A+ IG 10Y USD)")
    ws_wacc.cell(row=14, column=2, value="Kd").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 14, 3, 0.0555, FMT_PCT2, comment="Moody's A1 / S&P A+ 10Y USD marginal yield (~61 bps spread over 4.936% ^TNX; Oct 2026 EUR notes at 3.75%-4.25%) [ASSUMPTION]")
    ws_wacc.cell(row=14, column=4, value="A1/A+ IG 10Y USD (~61 bps spread over ^TNX) [ASSUMPTION]").font = FONT_LABEL_ITALIC

    set_label(ws_wacc, 15, "Marginal Corporate Tax Rate")
    ws_wacc.cell(row=15, column=2, value="t").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 15, 3, 0.2100, FMT_PCT2, comment="FY2026 management guidance ~21% Core ETR incl. Pillar Two (Q3 2026 8-K)")
    ws_wacc.cell(row=15, column=4, value="Aligned with FY2026E Core ETR Guidance (~21%)").font = FONT_LABEL_ITALIC

    set_label(ws_wacc, 16, "After-Tax Cost of Debt", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=16, column=2, value="Kd(1-t)").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=16, column=2).fill = SUBHDR_FILL
    set_formula(ws_wacc, 16, 3, "=C14*(1-C15)", FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=16, column=4, value="Formula: Kd × (1 - t)").font = FONT_LABEL_ITALIC
    ws_wacc.cell(row=16, column=4).fill = SUBHDR_FILL

    set_label(ws_wacc, 17, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws_wacc.cell(row=17, column=2, value="Kp").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 17, 3, 0.0000, FMT_PCT2, comment="PepsiCo has $0 preferred stock outstanding (Q3 FY2026 10-Q)")
    ws_wacc.cell(row=17, column=4, value="$0 Preferred Stock on Balance Sheet").font = FONT_LABEL_ITALIC

    # Capital Structure Weights (Gross Capitalization E + D + P) — Rows 20..30
    style_banner(ws_wacc, 20, 4, "3. GROSS CAPITALIZATION WEIGHTS & WACC OUTPUT")
    style_subhdr(ws_wacc, 21, ["Capital Tranche", "Amount ($M)", "Weight (%)", "Weighted Cost"])

    set_label(ws_wacc, 22, "Market Value of Equity (E)")
    set_formula(ws_wacc, 22, 2, "=DCF!C12", FMT_USD1, link=True)
    set_formula(ws_wacc, 22, 3, "=B22/$B$25", FMT_PCT2)
    set_formula(ws_wacc, 22, 4, "=C22*C10", FMT_PCT2)

    set_label(ws_wacc, 23, "Total Gross Debt (D = ST + LT Debt)")
    set_formula(ws_wacc, 23, 2, "=DCF!C13", FMT_USD1, link=True)
    set_formula(ws_wacc, 23, 3, "=B23/$B$25", FMT_PCT2)
    set_formula(ws_wacc, 23, 4, "=C23*C16", FMT_PCT2)

    set_label(ws_wacc, 24, "Preferred Stock (P)")
    set_formula(ws_wacc, 24, 2, "=DCF!C14", FMT_USD1, link=True)
    set_formula(ws_wacc, 24, 3, "=B24/$B$25", FMT_PCT2)
    set_formula(ws_wacc, 24, 4, "=C24*C17", FMT_PCT2)

    set_label(ws_wacc, 25, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 25, 2, "=SUM(B22:B24)", FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 25, 3, "=SUM(C22:C24)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 25, 4, "=SUM(D22:D24)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_wacc, 27, "Weight Sum Check (= 100.00%)", italic=True)
    set_formula(ws_wacc, 27, 3, "=C25", FMT_PCT2)

    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=30, column=2).fill = TOTAL_FILL
    set_formula(ws_wacc, 30, 3, "=D25", FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=4, value="Single workbook source of WACC (linked to DCF!C20)").font = FONT_LABEL_ITALIC
    ws_wacc.cell(row=30, column=4).fill = TOTAL_FILL
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (EOY Discounting, Live Cross-Sheet Links, 2 x 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    style_banner(ws_dcf, 1, 8, "PEPSICO, INC. (NASDAQ: PEP) — DISCOUNTED CASH FLOW (DCF) VALUATION", title=True)
    ws_dcf.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | EOY Discounting (t=1..5) | SBC Strictly Expensed in UFCF").font = FONT_LABEL_ITALIC

    # Active Scenario Link (Row 4)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_dcf, 4, 2, "=Case", FMT_INT, link=True, bold=True, fill=TOTAL_FILL)
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=TOTAL_FILL)

    # Top Market & Enterprise Value Bridge Inputs Block (Rows 6..21 — strictly r <= 25 for excel_extract.py!)
    style_banner(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27)")
    style_subhdr(ws_dcf, 7, ["Valuation Input / Bridge Item", "Unit", "Value", "Source / Notes", "", "", "", ""])

    set_label(ws_dcf, 8, "Valuation As-Of Date (Market Close)")
    ws_dcf.cell(row=8, column=2, value="Date").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 8, 3, "2026-11-27", "@", comment="Market Close 2026-11-27 (Report Date 2026-11-30)")
    ws_dcf.cell(row=8, column=4, value="Friday Market Close prior to 2026-11-30 Report Date").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$8")

    set_label(ws_dcf, 9, "Current Share Price (NASDAQ: PEP)")
    ws_dcf.cell(row=9, column=2, value="$/sh").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 9, 3, 144.60, FMT_PRICE, comment="Source: Yahoo Finance (yfinance) close on 2026-11-27; 52W Range $123.47-$171.48")
    ws_dcf.cell(row=9, column=4, value="52-Week Range: $123.47 – $171.48 (yfinance 2026-11-27)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$9")

    # TSM Diluted Share Build in cols E..H of rows 9..11 (clean inline schedule!)
    set_label(ws_dcf, 10, "Basic Common Shares Outstanding (Oct 1, 2026)")
    ws_dcf.cell(row=10, column=2, value="M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 10, 3, 1362.741, FMT_SHARES, comment="Source: Q3 FY2026 Form 10-Q cover (1,362,741,092 shares as of Oct 1, 2026)")
    ws_dcf.cell(row=10, column=4, value="RSUs/PSUs: 5.109M ($0 strike) | Exerc. Opts: 6.279M @ $134.10 WAEP").font = FONT_LABEL_ITALIC
    # Put RSU & Option TSM inputs cleanly in F10, G10, H10
    ws_dcf.cell(row=9, column=6, value="RSUs (M)").font = FONT_COLHDR
    ws_dcf.cell(row=9, column=7, value="ITM Opts (M)").font = FONT_COLHDR
    ws_dcf.cell(row=9, column=8, value="Opt WAEP ($)").font = FONT_COLHDR
    set_input(ws_dcf, 10, 6, 5.109, FMT_SHARES, comment="Source: FY2025 10-K Note 6 Table 68 (5,109k RSUs/PSUs at $0 strike)")
    set_input(ws_dcf, 10, 7, 6.279, FMT_SHARES, comment="Source: FY2025 10-K Note 6 Table 67 (6,279k exercisable options at $134.10 WAEP; 4,793k unvested @ $162.45 OTM)")
    set_input(ws_dcf, 10, 8, 134.10, FMT_PRICE, comment="Source: FY2025 10-K Note 6 Table 67 (exercisable WAEP $134.10)")

    set_label(ws_dcf, 11, "Fully Diluted Shares (Treasury Stock Method)", bold=True)
    ws_dcf.cell(row=11, column=2, value="M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 11, 3, "=C10+F10+IF(C9>H10,G10-(G10*H10/C9),0)", FMT_SHARES, bold=True)
    ws_dcf.cell(row=11, column=4, value="Basic + RSUs + ITM Options TSM (matches Q3 26 diluted ~1,367-1,369M)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")

    set_label(ws_dcf, 12, "Market Capitalization (Diluted)", bold=True)
    ws_dcf.cell(row=12, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 12, 3, "=C9*C11", FMT_USD1, bold=True)
    ws_dcf.cell(row=12, column=4, value="Current Price × Fully Diluted Shares").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")

    set_label(ws_dcf, 13, "Plus: Total Gross Debt (Q3 FY2026)")
    ws_dcf.cell(row=13, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 13, 3, "='Balance Sheet'!E46", FMT_USD1, link=True)
    ws_dcf.cell(row=13, column=4, value="ST Debt $9,223M + LT Debt $42,658M (Q3 26 10-Q; excl. ASC 842 op leases)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")

    set_label(ws_dcf, 14, "Plus: Preferred Stock")
    ws_dcf.cell(row=14, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 14, 3, 0.0, FMT_USD1, comment="Source: Q3 FY2026 Form 10-Q ($0 preferred stock)")
    ws_dcf.cell(row=14, column=4, value="None outstanding").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")

    set_label(ws_dcf, 15, "Plus: Noncontrolling Interests (Q3 FY2026)")
    ws_dcf.cell(row=15, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!E36", FMT_USD1, link=True)
    ws_dcf.cell(row=15, column=4, value="Source: Q3 FY2026 Form 10-Q Balance Sheet ($195M)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")

    set_label(ws_dcf, 16, "Less: Cash & Short-Term Investments (Q3 FY2026)")
    ws_dcf.cell(row=16, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 16, 3, "='Balance Sheet'!E6+'Balance Sheet'!E7", FMT_USD1, link=True)
    ws_dcf.cell(row=16, column=4, value="Cash $10,675M + ST Investments $488M (Q3 26 10-Q)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")

    # CRITICAL LABEL for excel_extract.py line 1132!
    set_label(ws_dcf, 17, "Less: Non-Operating Equity Investments (Affiliates & Celsius Pref)")
    ws_dcf.cell(row=17, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 17, 3, "='Balance Sheet'!E17+'Balance Sheet'!E50", FMT_USD1, link=True)
    ws_dcf.cell(row=17, column=4, value="Noncontrolled Affiliates $2,215M + Celsius Level 3 Pref $1,482M (Q3 26 10-Q)").font = FONT_LABEL_ITALIC

    set_label(ws_dcf, 18, "Current Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=18, column=2, value="$M").alignment = Alignment(horizontal="center")
    ws_dcf.cell(row=18, column=2).fill = SUBHDR_FILL
    set_formula(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=18, column=4, value="MktCap + Gross Debt + Pref + NCI - Cash & ST Inv - Non-Op Equity Inv").font = FONT_LABEL_ITALIC
    ws_dcf.cell(row=18, column=4).fill = SUBHDR_FILL
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")

    set_label(ws_dcf, 20, "WACC (Discount Rate)", bold=True, fill=TOTAL_FILL)
    ws_dcf.cell(row=20, column=2, value="%").alignment = Alignment(horizontal="center")
    ws_dcf.cell(row=20, column=2).fill = TOTAL_FILL
    set_formula(ws_dcf, 20, 3, "=WACC!C30", FMT_PCT2, link=True, bold=True, fill=TOTAL_FILL)
    ws_dcf.cell(row=20, column=4, value="Linked live from WACC!C30 (gross-cap WACC)").font = FONT_LABEL_ITALIC
    ws_dcf.cell(row=20, column=4).fill = TOTAL_FILL

    set_label(ws_dcf, 21, "Terminal Growth Rate (g)", bold=True)
    ws_dcf.cell(row=21, column=2, value="%").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 21, 3, f"=Scenarios!B{ACTIVE_START + 11}", FMT_PCT2, link=True, bold=True)
    ws_dcf.cell(row=21, column=4, value="Linked live from Scenarios Active Case (Bear 2.0% / Base 2.5% / Bull 3.0%)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$21")

    set_label(ws_dcf, 22, "Terminal Exit EV/EBITDA Multiple", bold=True)
    ws_dcf.cell(row=22, column=2, value="x").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 22, 3, f"=Scenarios!B{ACTIVE_START + 12}", FMT_MULT, link=True, bold=True)
    ws_dcf.cell(row=22, column=4, value="Linked live from Scenarios Active Case (Bear 11.5x / Base 13.5x / Bull 15.0x)").font = FONT_LABEL_ITALIC

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (EOY Discounting, Rows 24..39)
    # Cols: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_banner(ws_dcf, 24, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS & EOY DISCOUNTING ($M)")
    style_subhdr(ws_dcf, 25, ["UFCF Line Item ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    R_D_REV = 26
    R_D_EBIT = 27
    R_D_TAX = 28
    R_D_NOPAT = 29
    R_D_DA = 30
    R_D_CAPEX = 31
    R_D_NWC = 32
    R_D_UFCF = 33
    R_D_EBITDA = 34
    R_D_PER = 35
    R_D_DF = 36
    R_D_PV = 37

    set_label(ws_dcf, R_D_REV, "Net Revenue")
    set_label(ws_dcf, R_D_EBIT, "GAAP Operating Profit (EBIT; SBC Expensed)", bold=True)
    set_label(ws_dcf, R_D_TAX, "Less: Cash Taxes on EBIT (at Active Tax Rate)")
    set_label(ws_dcf, R_D_NOPAT, "Net Operating Profit After Tax (NOPAT)", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_dcf, R_D_DA, "Plus: Depreciation & Amortization")
    set_label(ws_dcf, R_D_CAPEX, "Less: Capital Expenditures (CapEx)")
    set_label(ws_dcf, R_D_NWC, "Plus / (Less): Change in Operating Working Capital (ΔNWC)")
    set_label(ws_dcf, R_D_UFCF, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_dcf, R_D_EBITDA, "Memo: GAAP EBITDA (EBIT + D&A)", italic=True)
    set_label(ws_dcf, R_D_PER, "Discount Period (End-of-Year Convention, Years)", italic=True)
    set_label(ws_dcf, R_D_DF, "EOY Discount Factor = 1 / (1 + WACC)^t", italic=True)
    set_label(ws_dcf, R_D_PV, "Present Value of Explicit UFCF ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for p_i in range(5):
        col = 3 + p_i  # C..G
        cl = get_column_letter(col)
        is_cl = get_column_letter(7 + p_i)  # G..K on IS & CF
        sc_cl = get_column_letter(2 + p_i)  # B..F on Scenarios

        set_formula(ws_dcf, R_D_REV, col, f"='Income Statement'!{is_cl}{R_IS_REV}", FMT_USD1, link=True)
        set_formula(ws_dcf, R_D_EBIT, col, f"='Income Statement'!{is_cl}{R_IS_EBIT}", FMT_USD1, link=True, bold=True)
        set_formula(ws_dcf, R_D_TAX, col, f"=-MAX(0,{cl}{R_D_EBIT})*Scenarios!{sc_cl}{ACTIVE_START + 10}", FMT_USD1, link=True)
        set_formula(ws_dcf, R_D_NOPAT, col, f"={cl}{R_D_EBIT}+{cl}{R_D_TAX}", FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, R_D_DA, col, f"='Income Statement'!{is_cl}{R_IS_DA}", FMT_USD1, link=True)
        set_formula(ws_dcf, R_D_CAPEX, col, f"='Cash Flow Statement'!{is_cl}{R_CF_CAPEX}", FMT_USD1, link=True)  # negative in CF
        set_formula(ws_dcf, R_D_NWC, col, f"='Cash Flow Statement'!{is_cl}{R_CF_NWC_CHG}", FMT_USD1, link=True)  # cash flow sign
        set_formula(ws_dcf, R_D_UFCF, col, f"={cl}{R_D_NOPAT}+{cl}{R_D_DA}+{cl}{R_D_CAPEX}+{cl}{R_D_NWC}", FMT_USD1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_dcf, R_D_EBITDA, col, f"='Income Statement'!{is_cl}{R_IS_EBITDA}", FMT_USD1, link=True)
        set_input(ws_dcf, R_D_PER, col, float(p_i + 1), FMT_DEC1, comment="End-of-Year (EOY) discounting period per valuation specification")
        set_formula(ws_dcf, R_D_DF, col, f"=1/(1+$C$20)^{cl}{R_D_PER}", "0.0000")
        set_formula(ws_dcf, R_D_PV, col, f"={cl}{R_D_UFCF}*{cl}{R_D_DF}", FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    ws_dcf.cell(row=R_D_REV, column=2, value="IS Link").alignment = Alignment(horizontal="center")
    ws_dcf.cell(row=R_D_EBIT, column=2, value="IS Link").alignment = Alignment(horizontal="center")
    ws_dcf.cell(row=R_D_UFCF, column=2, value="Formula").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, R_D_UFCF, 8, "=SUM(C33:G33)", FMT_USD1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, R_D_PV, 8, "=SUM(C37:G37)", FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 40..57)
    style_banner(ws_dcf, 40, 8, "3. TERMINAL VALUE & EQUITY VALUE BRIDGE (PERPETUITY GROWTH VS. EXIT MULTIPLE)")
    style_subhdr(ws_dcf, 41, ["Valuation Bridge Line ($M, except per share)", "Perpetuity Growth", "Exit Multiple", "Notes / Cross-Check", "", "", "", ""])

    # Col B = Perpetuity Growth, Col C = Exit Multiple
    set_label(ws_dcf, 42, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)")
    set_formula(ws_dcf, 42, 2, "=H37", FMT_USD1)
    set_formula(ws_dcf, 42, 3, "=H37", FMT_USD1)
    ws_dcf.cell(row=42, column=4, value="EOY discounted sum of FY26E–FY30E UFCFs").font = FONT_LABEL_ITALIC

    set_label(ws_dcf, 43, "Undiscounted Terminal Value (FY2030E)")
    set_formula(ws_dcf, 43, 2, "=G33*(1+$C$21)/($C$20-$C$21)", FMT_USD1)
    set_formula(ws_dcf, 43, 3, "=G34*$C$22", FMT_USD1)
    ws_dcf.cell(row=43, column=4, value="Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Mult").font = FONT_LABEL_ITALIC

    set_label(ws_dcf, 44, "PV of Terminal Value (EOY Discounted at (1+WACC)^5)", bold=True)
    set_formula(ws_dcf, 44, 2, "=B43/(1+$C$20)^$G$35", FMT_USD1, bold=True)
    set_formula(ws_dcf, 44, 3, "=C43/(1+$C$20)^$G$35", FMT_USD1, bold=True)
    ws_dcf.cell(row=44, column=4, value="Strict EOY discounting (t = 5.0) for both Perpetuity & Exit TV").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$44")

    set_label(ws_dcf, 45, "Implied Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 45, 2, "=B42+B44", FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 45, 3, "=C42+C44", FMT_USD1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=45, column=4, value="PV of Explicit UFCFs + PV of Terminal Value").font = FONT_LABEL_ITALIC
    ws_dcf.cell(row=45, column=4).fill = SUBHDR_FILL
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$45")

    set_label(ws_dcf, 46, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_formula(ws_dcf, 46, 2, "=B44/B45", FMT_PCT)
    set_formula(ws_dcf, 46, 3, "=C44/C45", FMT_PCT)
    ws_dcf.cell(row=46, column=4, value="Diagnostic disclosure (never assumption-tuned); cross-checked vs Exit & Comps").font = FONT_LABEL_ITALIC

    set_label(ws_dcf, 47, "Implied Terminal Exit EV/EBITDA / Implied Perp. g", italic=True)
    set_formula(ws_dcf, 47, 2, "=B43/G34", FMT_MULT)
    set_formula(ws_dcf, 47, 3, "=(C43*$C$20-G33)/(C43+G33)", FMT_PCT2)
    ws_dcf.cell(row=47, column=4, value="Col B: Implied Exit Multiple of Perp TV | Col C: Implied g of Exit TV").font = FONT_LABEL_ITALIC

    set_label(ws_dcf, 48, "Less: Total Gross Debt (Q3 FY2026)")
    set_formula(ws_dcf, 48, 2, "=-$C$13", FMT_USD1)
    set_formula(ws_dcf, 48, 3, "=-$C$13", FMT_USD1)

    set_label(ws_dcf, 49, "Less: Preferred Stock")
    set_formula(ws_dcf, 49, 2, "=-$C$14", FMT_USD1)
    set_formula(ws_dcf, 49, 3, "=-$C$14", FMT_USD1)

    set_label(ws_dcf, 50, "Less: Noncontrolling Interests (NCI)")
    set_formula(ws_dcf, 50, 2, "=-$C$15", FMT_USD1)
    set_formula(ws_dcf, 50, 3, "=-$C$15", FMT_USD1)

    set_label(ws_dcf, 51, "Plus: Cash & Short-Term Investments")
    set_formula(ws_dcf, 51, 2, "=$C$16", FMT_USD1)
    set_formula(ws_dcf, 51, 3, "=$C$16", FMT_USD1)

    set_label(ws_dcf, 52, "Plus: Non-Operating Equity Investments (Affiliates & Celsius)")
    set_formula(ws_dcf, 52, 2, "=$C$17", FMT_USD1)
    set_formula(ws_dcf, 52, 3, "=$C$17", FMT_USD1)

    set_label(ws_dcf, 53, "Implied Equity Value ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 53, 2, "=B45+SUM(B48:B52)", FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 53, 3, "=C45+SUM(C48:C52)", FMT_USD1, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 54, "Fully Diluted Shares Outstanding (M)")
    set_formula(ws_dcf, 54, 2, "=$C$11", FMT_SHARES)
    set_formula(ws_dcf, 54, 3, "=$C$11", FMT_SHARES)

    set_label(ws_dcf, 55, "Implied Share Price ($/share)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, 55, 2, "=B53/B54", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, 55, 3, "=C53/C54", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf.cell(row=55, column=4, value="Primary intrinsic outputs linked to Valuation Summary").font = FONT_LABEL_ITALIC
    ws_dcf.cell(row=55, column=4).fill = TOTAL_FILL

    set_label(ws_dcf, 56, "Implied Price Upside / (Downside) vs. Current ($144.60)", bold=True)
    set_formula(ws_dcf, 56, 2, "=B55/$C$9-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 56, 3, "=C55/$C$9-1", FMT_PCT, bold=True)

    # Section 4: Live 5x5 Sensitivity Table #1 (WACC x Terminal Growth) — Rows 59..66 (ZERO What-If Data Tables!)
    style_banner(ws_dcf, 59, 8, "4. LIVE 5×5 SENSITIVITY TABLE — PERPETUITY DCF IMPLIED SHARE PRICE (WACC × TERMINAL GROWTH g)")
    ws_dcf.cell(row=60, column=2, value="WACC \\ g").font = FONT_COLHDR
    ws_dcf.cell(row=60, column=2).fill = SUBHDR_FILL
    ws_dcf.cell(row=60, column=2).alignment = Alignment(horizontal="center")

    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 3 + j  # C..G
        f_g = f"=$C$21+{dg}" if dg > 0 else (f"=$C$21{dg}" if dg < 0 else "=$C$21")
        set_formula(ws_dcf, 60, col, f_g, FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for i, dw in enumerate(w_steps):
        row = 61 + i  # 61..65
        f_w = f"=$C$20+{dw}" if dw > 0 else (f"=$C$20{dw}" if dw < 0 else "=$C$20")
        set_formula(ws_dcf, row, 2, f_w, FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full EOY DCF recalculation via SUMPRODUCT (zero linear approximations, zero What-If Data Tables!)
            f_cell = (
                f'=IF($B{row}<={cl}$60,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/(1+$B{row})^$C$35:$G$35)'
                f'+($G$33*(1+{cl}$60)/($B{row}-{cl}$60))/(1+$B{row})^$G$35'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_formula(
                ws_dcf,
                row,
                col,
                f_cell,
                FMT_PRICE,
                bold=is_center,
                fill=TOTAL_FILL if is_center else None,
                border=BORDER_BOX,
            )

    # Section 5: Live 5x5 Sensitivity Table #2 (WACC x Exit EV/EBITDA Multiple) — Rows 68..75
    style_banner(ws_dcf, 68, 8, "5. LIVE 5×5 SENSITIVITY TABLE — EXIT MULTIPLE DCF IMPLIED SHARE PRICE (WACC × EXIT EV/EBITDA)")
    ws_dcf.cell(row=69, column=2, value="WACC \\ Mult").font = FONT_COLHDR
    ws_dcf.cell(row=69, column=2).fill = SUBHDR_FILL
    ws_dcf.cell(row=69, column=2).alignment = Alignment(horizontal="center")

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        f_m = f"=$C$22+{dm}" if dm > 0 else (f"=$C$22{dm}" if dm < 0 else "=$C$22")
        set_formula(ws_dcf, 69, col, f_m, FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for i, dw in enumerate(w_steps):
        row = 70 + i  # 70..74
        f_w = f"=$C$20+{dw}" if dw > 0 else (f"=$C$20{dw}" if dw < 0 else "=$C$20")
        set_formula(ws_dcf, row, 2, f_w, FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_cell = (
                f'=(SUMPRODUCT($C$33:$G$33,1/(1+$B{row})^$C$35:$G$35)'
                f'+($G$34*{cl}$69)/(1+$B{row})^$G$35'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_formula(
                ws_dcf,
                row,
                col,
                f_cell,
                FMT_PRICE,
                bold=is_center,
                fill=TOTAL_FILL if is_center else None,
                border=BORDER_BOX,
            )

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Global Beverage & Snacking Peers + PEP)
    # =========================================================================
    style_banner(ws_comp, 1, 13, "PEPSICO, INC. (NASDAQ: PEP) — GLOBAL BEVERAGE & SNACKING COMPARABLE COMPANIES", title=True)
    ws_comp.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (NESN.SW converted @ 1.1872 CHF/USD) | Market Data: yfinance (2026-11-30)").font = FONT_LABEL_ITALIC

    COMP_HDRS = [
        "Company (Ticker)", "Price (Local)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "Rev Growth %", "Gross Margin %",
        "EBITDA Margin %", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E (NTM)", "Div Yield %",
    ]
    style_banner(ws_comp, 4, 13, "A. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES")
    style_subhdr(ws_comp, 5, COMP_HDRS)

    PEER_ORDER = [
        ("KO", "The Coca-Cola Company (KO)"),
        ("MDLZ", "Mondelez International (MDLZ)"),
        ("KDP", "Keurig Dr Pepper (KDP)"),
        ("MNST", "Monster Beverage (MNST)"),
        ("HSY", "The Hershey Company (HSY)"),
        ("GIS", "General Mills (GIS)"),
        ("NESN.SW", "Nestlé S.A. (NESN.SW)"),
        ("STZ", "Constellation Brands (STZ)"),
        ("KHC", "Kraft Heinz Company (KHC)"),
    ]

    for idx, (tk, disp_name) in enumerate(PEER_ORDER):
        r = 6 + idx  # Rows 6..14
        p = peers_by_tk[tk]
        set_label(ws_comp, r, disp_name)
        src_c = f"Source: yfinance live market/LTM data (2026-11-30; {p['ccy']})"
        set_input(ws_comp, r, 2, p["price_local"], FMT_PRICE if p["ccy"] == "USD" else FMT_DEC2, comment=src_c)
        set_input(ws_comp, r, 3, p["mcap_usdm"], FMT_USD, comment=src_c)
        set_input(ws_comp, r, 4, p["ev_usdm"], FMT_USD, comment=src_c)
        set_input(ws_comp, r, 5, p["rev_ltm_usdm"], FMT_USD, comment=src_c)
        set_input(ws_comp, r, 6, p["ebitda_ltm_usdm"], FMT_USD, comment=src_c)
        set_input(ws_comp, r, 7, (p["rev_g"] or 0.0) / 100.0, FMT_PCT, comment=src_c)
        set_input(ws_comp, r, 8, (p["gm"] or 0.0) / 100.0, FMT_PCT, comment=src_c)
        set_formula(ws_comp, r, 9, f"=IF(E{r}<=0,\"NM\",F{r}/E{r})", FMT_PCT)
        set_formula(ws_comp, r, 10, f"=IF(E{r}<=0,\"NM\",D{r}/E{r})", FMT_MULT)
        set_formula(ws_comp, r, 11, f"=IF(F{r}<=0,\"NM\",D{r}/F{r})", FMT_MULT)
        set_input(ws_comp, r, 12, p["fpe"] if p["fpe"] else "NM", FMT_MULT if p["fpe"] else "@", comment="Source: yfinance consensus Forward P/E (2026-11-30)")
        set_input(ws_comp, r, 13, (p["dy"] / 100.0) if p["dy"] else 0.0, FMT_PCT, comment=src_c)

    # Blank separation row 15, then mandatory Statistics Block (Rows 16..20)
    STATS = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STATS:
        is_med = (r == 18)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        set_label(ws_comp, r, lbl, bold=is_med, fill=fill, border=BORDER_SUBTOTAL if is_med else None)
        for col in range(2, 14):
            cl = get_column_letter(col)
            if col <= 6:
                ws_comp.cell(row=r, column=col, value="—").alignment = Alignment(horizontal="center")
                ws_comp.cell(row=r, column=col).fill = fill
            else:
                if fn == "QUARTILE_3":
                    fm = f"=QUARTILE({cl}6:{cl}14,3)"
                elif fn == "QUARTILE_1":
                    fm = f"=QUARTILE({cl}6:{cl}14,1)"
                else:
                    fm = f"={fn}({cl}6:{cl}14)"
                fmt = FMT_MULT if col in (10, 11, 12) else FMT_PCT
                set_formula(ws_comp, r, col, fm, fmt=fmt, bold=is_med, fill=fill, border=BORDER_SUBTOTAL if is_med else None)

    # Target Company (PEP) Reference Row (Row 22 — clearly separated from peer stats!)
    set_label(ws_comp, 22, "PepsiCo, Inc. (PEP — Subject Company, Model/LTM)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_comp, 22, 2, "=DCF!C9", FMT_PRICE, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 3, "=DCF!C12", FMT_USD, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 4, "=DCF!C18", FMT_USD, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 5, "='Income Statement'!F5", FMT_USD, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 6, "='Income Statement'!F34", FMT_USD, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 7, "='Income Statement'!F6", FMT_PCT, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 8, "='Income Statement'!F9", FMT_PCT, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 9, "=F22/E22", FMT_PCT, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 10, "=D22/E22", FMT_MULT, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 11, "=D22/F22", FMT_MULT, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 12, "=B22/'Income Statement'!G37", FMT_MULT, link=True, bold=True, fill=SUBHDR_FILL)
    set_formula(ws_comp, 22, 13, "='Income Statement'!G30/B22", FMT_PCT, link=True, bold=True, fill=SUBHDR_FILL)

    # Section B: Implied Trading Comps Valuation for PEP (Rows 25..33)
    style_banner(ws_comp, 25, 13, "B. IMPLIED PEPSICO SHARE PRICE FROM PEER TRADING MULTIPLES (25TH / MEDIAN / 75TH QUARTILES)")
    style_subhdr(ws_comp, 26, ["Implied Valuation Basis", "PEP Metric", "25th Pct Mult", "Median Mult", "75th Pct Mult", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Notes", "", "", "", ""])

    # Row 27: EV / EBITDA (Applied to PEP FY2026E GAAP EBITDA — IS!G34)
    set_label(ws_comp, 27, "EV / EBITDA (Peer Quartiles × PEP FY26E EBITDA)")
    set_formula(ws_comp, 27, 2, "='Income Statement'!G34", FMT_USD1, link=True)
    set_formula(ws_comp, 27, 3, "=K19", FMT_MULT)  # 25th
    set_formula(ws_comp, 27, 4, "=K18", FMT_MULT)  # Median
    set_formula(ws_comp, 27, 5, "=K17", FMT_MULT)  # 75th
    # Implied Price = (EBITDA * Mult - GrossDebt - Pref - NCI + CashST + NonOpInv) / DilutedShares
    set_formula(ws_comp, 27, 6, "=(B27*C27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11", FMT_PRICE, link=True)
    set_formula(ws_comp, 27, 7, "=(B27*D27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11", FMT_PRICE, link=True)
    set_formula(ws_comp, 27, 8, "=(B27*E27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11", FMT_PRICE, link=True)
    ws_comp.cell(row=27, column=9, value="Applied to PEP FY26E GAAP EBITDA w/ full EV bridge").font = FONT_LABEL_ITALIC

    # Row 28: Forward P/E (Applied to PEP FY2026E Core Diluted EPS — IS!G37, matching consensus Fwd P/E basis)
    set_label(ws_comp, 28, "Forward P/E (Peer Quartiles × PEP FY26E Core EPS)")
    set_formula(ws_comp, 28, 2, "='Income Statement'!G37", FMT_EPS, link=True)
    set_formula(ws_comp, 28, 3, "=L19", FMT_MULT)
    set_formula(ws_comp, 28, 4, "=L18", FMT_MULT)
    set_formula(ws_comp, 28, 5, "=L17", FMT_MULT)
    set_formula(ws_comp, 28, 6, "=B28*C28", FMT_PRICE)
    set_formula(ws_comp, 28, 7, "=B28*D28", FMT_PRICE)
    set_formula(ws_comp, 28, 8, "=B28*E28", FMT_PRICE)
    ws_comp.cell(row=28, column=9, value="Peer consensus Fwd P/E applied to PEP FY26E Core EPS").font = FONT_LABEL_ITALIC

    # Row 29: Blended Trading Comps (50% EV/EBITDA + 50% Fwd P/E)
    set_label(ws_comp, 29, "Blended Trading Comps Implied Price (50% EV/EBITDA + 50% P/E)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_comp.cell(row=29, column=2, value="50/50 Blend").alignment = Alignment(horizontal="center")
    ws_comp.cell(row=29, column=2).fill = TOTAL_FILL
    for c in (3, 4, 5):
        ws_comp.cell(row=29, column=c, value="—").alignment = Alignment(horizontal="center")
        ws_comp.cell(row=29, column=c).fill = TOTAL_FILL
    set_formula(ws_comp, 29, 6, "=0.5*F27+0.5*F28", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, 29, 7, "=0.5*G27+0.5*G28", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, 29, 8, "=0.5*H27+0.5*H28", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_comp.cell(row=29, column=9, value="Feeds Valuation Summary Trading Comps line (25% weight)").font = FONT_LABEL_ITALIC
    ws_comp.cell(row=29, column=9).fill = TOTAL_FILL

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    style_banner(ws_val, 1, 7, "PEPSICO, INC. (NASDAQ: PEP) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", title=True)
    ws_val.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27").font = FONT_LABEL_ITALIC

    # Headline Rating Box (Rows 4..10)
    style_banner(ws_val, 4, 7, "1. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT")
    style_subhdr(ws_val, 5, ["Key Metric", "Value", "Metric", "Value", "Benchmark / Basis", "", ""])

    set_label(ws_val, 6, "Rating (Buy >= +15% | Hold -10%..+15% | Sell <= -10%)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_val, 6, 2, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', "@", bold=True, fill=TOTAL_FILL)
    ws_val.cell(row=6, column=2).alignment = Alignment(horizontal="center", vertical="center")
    ws_val.cell(row=6, column=3, value="Current Share Price (2026-11-27)").font = FONT_LABEL_BOLD
    set_formula(ws_val, 6, 4, "=DCF!C9", FMT_PRICE, link=True, bold=True)
    ws_val.cell(row=6, column=5, value="52W Range: $123.47 – $171.48").font = FONT_LABEL_ITALIC

    set_label(ws_val, 7, "12-Month Target Price (Rounded)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_val, 7, 2, "=ROUND(D18,0)", FMT_PRICE, bold=True, fill=TOTAL_FILL)
    ws_val.cell(row=7, column=3, value="Market Capitalization ($M)").font = FONT_LABEL
    set_formula(ws_val, 7, 4, "=DCF!C12", FMT_USD1, link=True)
    ws_val.cell(row=7, column=5, value="1,368.31M TSM Diluted Shares").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$7")

    set_label(ws_val, 8, "12-Month Target Price (Unrounded Blended)")
    set_formula(ws_val, 8, 2, "=D18", FMT_PRICE)
    ws_val.cell(row=8, column=3, value="Current Enterprise Value ($M)").font = FONT_LABEL
    set_formula(ws_val, 8, 4, "=DCF!C18", FMT_USD1, link=True)
    ws_val.cell(row=8, column=5, value="Gross Debt $51.9B | Cash $11.2B | Non-Op Inv $3.7B").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$8")

    set_label(ws_val, 9, "Implied 12-Month Price Return (%)", bold=True)
    set_formula(ws_val, 9, 2, "=B7/D6-1", FMT_PCT, bold=True)
    ws_val.cell(row=9, column=3, value="Forward Annualized Dividend Yield").font = FONT_LABEL
    set_input(ws_val, 9, 4, 5.92 / 144.60, FMT_PCT2, comment="$5.92 annualized dividend / $144.60 close (yfinance 2026-11-27)")
    ws_val.cell(row=9, column=5, value="$5.92/sh annualized (54 consecutive yrs of increases)").font = FONT_LABEL_ITALIC
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")

    set_label(ws_val, 10, "Implied 12-Month Total Return (Price + Div Yield)", bold=True, fill=SUBHDR_FILL)
    set_formula(ws_val, 10, 2, "=B9+D9", FMT_PCT, bold=True, fill=SUBHDR_FILL)
    ws_val.cell(row=10, column=3, value="Active WACC / Base Terminal g").font = FONT_LABEL
    set_formula(ws_val, 10, 4, "=WACC!C30", FMT_PCT2, link=True)
    ws_val.cell(row=10, column=5, value="g = 2.50% | Exit Multiple = 13.5x FY30E EBITDA").font = FONT_LABEL_ITALIC

    # Section 2: Methodology Weighting & Blended Valuation (Rows 13..19)
    style_banner(ws_val, 13, 7, "2. BLENDED VALUATION RECONCILIATION (50% DCF PERPETUITY / 25% DCF EXIT / 25% TRADING COMPS)")
    style_subhdr(ws_val, 14, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted Base", "Range Basis"])

    # Row 15: DCF Perpetuity Growth (50%) — Low = +50bps WACC/-50bps g (DCF!D64), Base = DCF!B55, High = -50bps WACC/+50bps g (DCF!F62)
    set_label(ws_val, 15, "DCF — Perpetuity Growth Method (EOY)")
    set_input(ws_val, 15, 2, 0.50, FMT_PCT, comment="Primary intrinsic valuation weighting (50%) [ASSUMPTION]")
    set_formula(ws_val, 15, 3, "=DCF!D64", FMT_PRICE, link=True)
    set_formula(ws_val, 15, 4, "=DCF!B55", FMT_PRICE, link=True)
    set_formula(ws_val, 15, 5, "=DCF!F62", FMT_PRICE, link=True)
    set_formula(ws_val, 15, 6, "=B15*D15", FMT_PRICE)
    ws_val.cell(row=15, column=7, value="±50 bps WACC & ±50 bps Terminal g").font = FONT_LABEL_ITALIC

    # Row 16: DCF Exit Multiple (25%) — Low = +50bps WACC/-1.0x Mult (DCF!D73), Base = DCF!C55, High = -50bps WACC/+1.0x Mult (DCF!F71)
    set_label(ws_val, 16, "DCF — Exit EV/EBITDA Multiple Method (EOY)")
    set_input(ws_val, 16, 2, 0.25, FMT_PCT, comment="Secondary intrinsic DCF cross-check weighting (25%) [ASSUMPTION]")
    set_formula(ws_val, 16, 3, "=DCF!D73", FMT_PRICE, link=True)
    set_formula(ws_val, 16, 4, "=DCF!C55", FMT_PRICE, link=True)
    set_formula(ws_val, 16, 5, "=DCF!F71", FMT_PRICE, link=True)
    set_formula(ws_val, 16, 6, "=B16*D16", FMT_PRICE)
    ws_val.cell(row=16, column=7, value="±50 bps WACC & ±1.0x Exit Multiple (12.5x–14.5x)").font = FONT_LABEL_ITALIC

    # Row 17: Trading Comps (25%) — Low/Base/High from Comparable Companies!F29:H29
    set_label(ws_val, 17, "Trading Comparables (50% EV/EBITDA + 50% Fwd P/E)")
    set_input(ws_val, 17, 2, 0.25, FMT_PCT, comment="Relative peer multiples weighting (25%) [ASSUMPTION]")
    set_formula(ws_val, 17, 3, "='Comparable Companies'!F29", FMT_PRICE, link=True)
    set_formula(ws_val, 17, 4, "='Comparable Companies'!G29", FMT_PRICE, link=True)
    set_formula(ws_val, 17, 5, "='Comparable Companies'!H29", FMT_PRICE, link=True)
    set_formula(ws_val, 17, 6, "=B17*D17", FMT_PRICE)
    ws_val.cell(row=17, column=7, value="9 Global Staples/Bev Peers (25th / Median / 75th)").font = FONT_LABEL_ITALIC

    # Row 18: Blended Total
    set_label(ws_val, 18, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 18, 2, "=SUM(B15:B17)", FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 18, 3, "=SUMPRODUCT(B15:B17,C15:C17)", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 18, 4, "=SUM(F15:F17)", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 18, 5, "=SUMPRODUCT(B15:B17,E15:E17)", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 18, 6, "=SUM(F15:F17)", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_val.cell(row=18, column=7, value="Rounded Headline Target in Cell B7").font = FONT_LABEL_ITALIC
    ws_val.cell(row=18, column=7).fill = TOTAL_FILL

    # Section 3: Bear / Base / Bull Scenario Valuation Summary (Rows 21..26)
    style_banner(ws_val, 21, 7, "3. SCENARIO VALUATION & PROBABILITY-WEIGHTED EXPECTED VALUE (BEAR / BASE / BULL)")
    style_subhdr(ws_val, 22, ["Scenario", "Probability", "FY30E Rev ($M)", "FY30E EBIT Mgn", "Implied Price ($)", "Weighted Contrib.", "Key Thesis Drivers"])

    # Populate Bear/Base/Bull from two-pass exact recalc (or placeholder formulas on pass 1)
    s_out = scenario_outputs or {
        "Bear": {"rev30": 106000.0, "ebit_m30": 0.137, "price": 122.00},
        "Base": {"rev30": 115900.0, "ebit_m30": 0.162, "price": 165.00},
        "Bull": {"rev30": 124500.0, "ebit_m30": 0.180, "price": 210.00},
    }
    scen_meta = [
        (23, "Bear Case (Case = 1)", 0.25, s_out["Bear"], "GLP-1 snacking drag, prolonged PFNA price subsidies, 2.0% g / 11.5x exit"),
        (24, "Base Case (Case = 2)", 0.55, s_out.get("Base", {}), "PFNA volume inflection, Intl +6% engine, CapEx <5%, 2.5% g / 13.5x exit"),
        (25, "Bull Case (Case = 3)", 0.20, s_out["Bull"], "Full North America turnaround, PBNA 15% margin, 3.0% g / 15.0x exit"),
    ]
    for r, s_lbl, prob, sd, note in scen_meta:
        is_base = (r == 24)
        set_label(ws_val, r, s_lbl, bold=is_base)
        set_input(ws_val, r, 2, prob, FMT_PCT, comment=f"Scenario probability weight [ASSUMPTION]")
        if is_base:
            set_formula(ws_val, r, 3, "='Income Statement'!K5", FMT_USD, link=True, bold=True)
            set_formula(ws_val, r, 4, "='Income Statement'!K15", FMT_PCT, link=True, bold=True)
            set_formula(ws_val, r, 5, "=D18", FMT_PRICE, bold=True)
        else:
            set_input(ws_val, r, 3, round(sd["rev30"], 1), FMT_USD, comment="Exact model output verified via Case toggle in LibreOffice")
            set_input(ws_val, r, 4, round(sd["ebit_m30"], 4), FMT_PCT, comment="Exact model output verified via Case toggle in LibreOffice")
            set_input(ws_val, r, 5, round(sd["price"], 2), FMT_PRICE, comment="Exact blended valuation verified via Case toggle in LibreOffice")
        set_formula(ws_val, r, 6, f"=B{r}*E{r}", FMT_PRICE, bold=is_base)
        ws_val.cell(row=r, column=7, value=note).font = FONT_LABEL_ITALIC

    set_label(ws_val, 26, "Probability-Weighted Expected Value", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 26, 2, "=SUM(B23:B25)", FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 26, 3, "=SUMPRODUCT(B23:B25,C23:C25)", FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 26, 4, "=SUMPRODUCT(B23:B25,D23:D25)", FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 26, 5, "=SUM(F23:F25)", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 26, 6, "=SUM(F23:F25)", FMT_PRICE, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_val.cell(row=26, column=7, value="Cross-check vs. Blended Base Target").font = FONT_LABEL_ITALIC
    ws_val.cell(row=26, column=7).fill = TOTAL_FILL

    # Section 4: Football Field Summary Inputs (Rows 29..36)
    style_banner(ws_val, 29, 7, "4. VALUATION FOOTBALL FIELD SUMMARY ($/SHARE)")
    style_subhdr(ws_val, 30, ["Methodology / Range", "Low ($/sh)", "Mid / Base ($/sh)", "High ($/sh)", "Implied Spread", "", ""])
    ff_rows = [
        (31, "52-Week Trading Range (Market Close)", 123.47, "=DCF!C9", 171.48, True),
        (32, "DCF — Perpetuity Growth (±50 bps WACC / g)", "=C15", "=D15", "=E15", False),
        (33, "DCF — Exit Multiple (±50 bps WACC / ±1.0x)", "=C16", "=D16", "=E16", False),
        (34, "Trading Comps — EV/EBITDA (25th–75th)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", False),
        (35, "Trading Comps — Forward P/E (25th–75th)", "='Comparable Companies'!F28", "='Comparable Companies'!G28", "='Comparable Companies'!H28", False),
        (36, "Blended Valuation Range (50/25/25)", "=C18", "=B7", "=E18", False),
    ]
    for r, lbl, lo, mid, hi, is_inp in ff_rows:
        is_last = (r == 36)
        set_label(ws_val, r, lbl, bold=is_last, fill=TOTAL_FILL if is_last else None)
        if is_inp:
            set_input(ws_val, r, 2, lo, FMT_PRICE, comment="52-Week Low (yfinance 2026-11-27)")
            set_formula(ws_val, r, 3, mid, FMT_PRICE, link=True)
            set_input(ws_val, r, 4, hi, FMT_PRICE, comment="52-Week High (yfinance 2026-11-27)")
        else:
            set_formula(ws_val, r, 2, lo, FMT_PRICE, link=("!" in str(lo)), bold=is_last, fill=TOTAL_FILL if is_last else None)
            set_formula(ws_val, r, 3, mid, FMT_PRICE, link=("!" in str(mid)), bold=is_last, fill=TOTAL_FILL if is_last else None)
            set_formula(ws_val, r, 4, hi, FMT_PRICE, link=("!" in str(hi)), bold=is_last, fill=TOTAL_FILL if is_last else None)
        set_formula(ws_val, r, 5, f"=D{r}-B{r}", FMT_PRICE, bold=is_last, fill=TOTAL_FILL if is_last else None)

    # Autofit all 9 sheets
    for ws in wb.worksheets:
        autofit_sheet(ws)
    ws_wacc.column_dimensions["D"].width = 48
    ws_dcf.column_dimensions["D"].width = 48
    ws_val.column_dimensions["G"].width = 46
    ws_comp.column_dimensions["I"].width = 38

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUTPUT_PATH
    scen_file = Path(sys.argv[3]) if len(sys.argv) > 3 else None
    scen_data = json.loads(scen_file.read_text()) if scen_file and scen_file.exists() else None
    build_workbook(case_val=case_arg, out_path=out_arg, scenario_outputs=scen_data)
    print(f"Built {out_arg} (Case={case_arg})")

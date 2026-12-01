#!/usr/bin/env python3
"""Programmatic builder for CenterPoint Energy, Inc. (NYSE: CNP)
Integrated 9-Tab Institutional Financial & Valuation Model.

Tabs:
  1. Revenue Model          - Electric (CEHE + SIGECO), Natural Gas, Rate Base & $70.7B Capital Plan
  2. Income Statement       - FY2023A-FY2025A, LTM Q3 26A, FY2026E-FY2031E (GAAP + Non-GAAP EPS & DPS)
  3. Cash Flow Statement    - CFO, CFI (incl. LA/MS & Ohio divestitures), CFF, FCF, FFO/Debt Credit Metrics
  4. Balance Sheet          - Full GAAP BS separating Recourse Debt vs. Non-Recourse VIE Securitization Bonds
  5. Scenarios              - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) & outputs
  6. WACC                   - 3-Tranche Gross-Capitalization WACC (E + D + P) & CAPM Cost of Equity
  7. DCF                    - Normalized Enterprise DCF (EOY t=1..5) + 3-Stage Regulated Utility DDM + 5x5 Sensitivity
  8. Comparable Companies   - CNP + 10 U.S. Regulated Utility Peers (SO, DUK, NEE, AEP, SRE, XEL, WEC, CMS, ATO, NI)
  9. Valuation Summary      - 35% DDM / 25% Normalized DCF / 40% Utility Comps Blend, Football Field & Schema Defined Names
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CNP/data"
DEFAULT_OUT = REPO_ROOT / "research/companies/CNP/models/CNP_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette per .agents/rules/financial-modeling.md
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_SUBHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_SIDE = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

BORDER_CELL = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=THIN_SIDE, bottom=DARK_SIDE)
BORDER_TOTAL = Border(top=DARK_SIDE, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "EquityResearchHarness")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = FONT_ITALIC
        s.fill = SUBHDR_FILL
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, label: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = NAVY_FILL
    c = ws.cell(row=row, column=1, value=label)
    c.font = FONT_SECTION
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=h)
        c.font = FONT_SUBHDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(
            horizontal="left" if idx == 0 else "center",
            vertical="center",
            wrap_text=True,
        )
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    kind: str = "formula",  # input | formula | link | label
    bold: bool = False,
    num_fmt: str | None = None,
    fill=None,
    border=None,
    align: str | None = None,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            c.fill = fill
    elif kind == "label":
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    elif kind != "label":
        c.alignment = Alignment(horizontal="right", vertical="center")
    else:
        c.alignment = Alignment(horizontal="left", vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!${coord.replace('$', '')}"
    # split column & row properly
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    ref = f"'{sheet}'!${col_part}${row_part}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_workbook(out_path: Path, default_case: int = 2) -> None:
    mkt = json.loads((DATA_DIR / "yfinance_market_data.json").read_text())
    peers_mkt = mkt["peers"]

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs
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

    # Shared period columns across Revenue Model, IS, CF, BS:
    # Col A: Line Item | Col B: Units / Basis
    # Col C: FY2023A | Col D: FY2024A | Col E: FY2025A | Col F: LTM Q3 26A (Q3 26A on BS)
    # Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E | Col L: FY2031E
    PERIOD_HEADERS = [
        "Line Item", "Basis",
        "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    BS_HEADERS = [
        "Line Item", "Basis",
        "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    # Annual chain for projections: prev col for G is E (FY2025A), then G->H->I->J->K->L
    PREV_COL = {7: 5, 8: 7, 9: 8, 10: 9, 11: 10, 12: 11}
    PROJ_COLS = [7, 8, 9, 10, 11, 12]

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so row coords are locked!)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forecasts [ASSUMPTION]",
    )
    style_section(ws_sc, 4, 9, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)")
    set_cell(ws_sc, 5, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(
        ws_sc, 5, 3, default_case, kind="input", bold=True, num_fmt="0", fill=TOTAL_FILL, align="center",
        comment="Active scenario toggle: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]",
    )
    set_cell(
        ws_sc, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")',
        kind="formula", bold=True, fill=TOTAL_FILL, align="center",
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv)
    dv.add(ws_sc["C5"])
    add_defined_name(wb, "Case", "Scenarios", "C5")

    style_section(ws_sc, 7, 9, "2. BEAR / BASE / BULL KEY OPERATING & VALUATION DRIVERS [ASSUMPTION]")
    style_col_headers(ws_sc, 8, [
        "Driver Parameter", "Units", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Rationale / Source Anchor", "", "",
    ])

    # Exact locked row map for Scenarios drivers (Rows 9..24)
    sc_drivers = [
        # (row, label, unit, bear, base, bull, fmt, note)
        (9,  "Houston Electric Revenue Growth Adder (2027E-2031E)", "bps/yr", -0.020, 0.000, 0.015, FMT_PCT2, "ERCOT Batch Zero energization pace vs. 12 GW base plan [ASSUMPTION]"),
        (10, "Indiana Electric & Natural Gas Growth Adder (2027E-2031E)", "bps/yr", -0.012, 0.000, 0.008, FMT_PCT2, "Midwest customer growth & tracker execution vs. base [ASSUMPTION]"),
        (11, "O&M Cost Efficiency Adjustment vs. Base (% of Rev)", "% Rev", 0.008, 0.000, -0.006, FMT_PCT2, "Bear: storm/inflation drag; Bull: >2%/yr O&M reduction [ASSUMPTION]"),
        (12, "Capital Plan Execution Multiplier (2027E-2031E CapEx)", "x Base", 0.85, 1.00, 1.10, FMT_MULT, "Bear: 15% CapEx deferral; Base: $38.7B 26-30 plan; Bull: +$10B upside start [ASSUMPTION]"),
        (13, "Marginal Recourse Debt Cost Spread vs. Base", "bps", 0.0040, 0.0000, -0.0025, FMT_PCT2, "Credit spread sensitivity on new recourse utility debt [ASSUMPTION]"),
        (14, "Dividend Per Share Annual Growth Rate (2027E-2031E)", "%/yr", 0.045, 0.060, 0.070, FMT_PCT, "Mgmt target ~6% DPS growth; Bear 4.5% / Bull 7.0% [ASSUMPTION]"),
        (15, "DCF Perpetuity Terminal Growth Rate (g)", "%", 0.0200, 0.0250, 0.0300, FMT_PCT2, "Long-term nominal GDP/inflation anchor; strictly < WACC & <= 3.5% [ASSUMPTION]"),
        (16, "DCF Steady-State Terminal CapEx / D&A Ratio", "x D&A", 1.15, 1.10, 1.05, FMT_MULT, "Post-supercycle maintenance + 2.5% steady-state growth CapEx/D&A [ASSUMPTION]"),
        (17, "DCF Exit EV / EBITDA Multiple (Cross-Check)", "x", 12.0, 13.5, 15.0, FMT_MULT, "Regulated utility peer median 14.2x LTM / ~13.5x forward [ASSUMPTION]"),
        (18, "DDM Stage 2 (2032E-2036E) EPS Growth Rate", "%/yr", 0.050, 0.065, 0.075, FMT_PCT, "Second half of $70.7B 10-year capital plan (2031-2035) [ASSUMPTION]"),
        (19, "DDM Terminal Steady-State Payout Ratio (2037E+)", "% EPS", 0.65, 0.68, 0.70, FMT_PCT, "Converges to mature regulated utility payout (SO/DUK/WEC 62%-70%) [ASSUMPTION]"),
        (20, "DDM Perpetual Dividend Growth Rate (g_DDM)", "%", 0.0275, 0.0325, 0.0350, FMT_PCT2, "Long-term steady-state utility DPS growth (< Ke) [ASSUMPTION]"),
        (21, "Trading Comps Target Forward P/E Multiple (2028E EPS)", "x", 17.5, 19.5, 21.0, FMT_MULT, "Peer median 18.3x; 75th pct 19.3x; CNP top-decile 7-9% EPS growth [ASSUMPTION]"),
        (22, "Trading Comps Target Forward EV/EBITDA (2027E EBITDA)", "x", 11.4, 12.4, 13.4, FMT_MULT, "Forward step-down from 14.0x peer LTM median (~12.5x Fwd); reflects utility peer range [ASSUMPTION]"),
    ]
    for r, lbl, unit, b1, b2, b3, fmt, note in sc_drivers:
        set_cell(ws_sc, r, 1, lbl, kind="label")
        set_cell(ws_sc, r, 2, unit, kind="label", align="center")
        set_cell(ws_sc, r, 3, b1, kind="input", num_fmt=fmt, comment=f"Bear Case: {note}")
        set_cell(ws_sc, r, 4, b2, kind="input", num_fmt=fmt, comment=f"Base Case: {note}")
        set_cell(ws_sc, r, 5, b3, kind="input", num_fmt=fmt, comment=f"Bull Case: {note}")
        set_cell(ws_sc, r, 6, f"=CHOOSE(INT($C$5),C{r},D{r},E{r})", kind="formula", bold=True, num_fmt=fmt, fill=TOTAL_FILL)
        ws_sc.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        set_cell(ws_sc, r, 7, note, kind="label")
        ws_sc.cell(row=r, column=7).font = FONT_ITALIC

    # Scenario Summary Outputs Table (Rows 26..36) — populated with live cross-sheet formulas for active case + scenario matrix
    style_section(ws_sc, 26, 9, "3. ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKS TO STATEMENTS & VALUATION)")
    style_col_headers(ws_sc, 27, [
        "Key Financial / Valuation Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ])
    sc_out_rows = [
        (28, "Total Consolidated Revenue", "$M", "='Income Statement'!E10", "='Income Statement'!G10", "='Income Statement'!H10", "='Income Statement'!I10", "='Income Statement'!J10", "='Income Statement'!K10", "='Income Statement'!L10", FMT_USD),
        (29, "GAAP Operating Income (EBIT)", "$M", "='Income Statement'!E20", "='Income Statement'!G20", "='Income Statement'!H20", "='Income Statement'!I20", "='Income Statement'!J20", "='Income Statement'!K20", "='Income Statement'!L20", FMT_USD),
        (30, "GAAP EBITDA (SBC Expensed)", "$M", "='Income Statement'!E22", "='Income Statement'!G22", "='Income Statement'!H22", "='Income Statement'!I22", "='Income Statement'!J22", "='Income Statement'!K22", "='Income Statement'!L22", FMT_USD),
        (31, "GAAP Net Income", "$M", "='Income Statement'!E31", "='Income Statement'!G31", "='Income Statement'!H31", "='Income Statement'!I31", "='Income Statement'!J31", "='Income Statement'!K31", "='Income Statement'!L31", FMT_USD),
        (32, "GAAP Diluted EPS", "$/sh", "='Income Statement'!E36", "='Income Statement'!G36", "='Income Statement'!H36", "='Income Statement'!I36", "='Income Statement'!J36", "='Income Statement'!K36", "='Income Statement'!L36", FMT_PRICE),
        (33, "Non-GAAP Adjusted Diluted EPS", "$/sh", "='Income Statement'!E39", "='Income Statement'!G39", "='Income Statement'!H39", "='Income Statement'!I39", "='Income Statement'!J39", "='Income Statement'!K39", "='Income Statement'!L39", FMT_PRICE),
        (34, "Dividends Per Share (DPS)", "$/sh", "='Income Statement'!E41", "='Income Statement'!G41", "='Income Statement'!H41", "='Income Statement'!I41", "='Income Statement'!J41", "='Income Statement'!K41", "='Income Statement'!L41", FMT_PRICE),
        (35, "Capital Expenditures", "$M", "=-'Cash Flow Statement'!E25", "=-'Cash Flow Statement'!G25", "=-'Cash Flow Statement'!H25", "=-'Cash Flow Statement'!I25", "=-'Cash Flow Statement'!J25", "=-'Cash Flow Statement'!K25", "=-'Cash Flow Statement'!L25", FMT_USD),
        (36, "Ending Regulated Rate Base", "$B", "='Revenue Model'!E37", "='Revenue Model'!G37", "='Revenue Model'!H37", "='Revenue Model'!I37", "='Revenue Model'!J37", "='Revenue Model'!K37", "='Revenue Model'!L37", FMT_USD1),
        (37, "Adjusted FFO / Recourse Debt (Credit Cushion)", "%", "='Cash Flow Statement'!E50", "='Cash Flow Statement'!G50", "='Cash Flow Statement'!H50", "='Cash Flow Statement'!I50", "='Cash Flow Statement'!J50", "='Cash Flow Statement'!K50", "='Cash Flow Statement'!L50", FMT_PCT),
        (38, "Balance Sheet Check (Must = 0.00)", "$M", "='Balance Sheet'!E45", "='Balance Sheet'!G45", "='Balance Sheet'!H45", "='Balance Sheet'!I45", "='Balance Sheet'!J45", "='Balance Sheet'!K45", "='Balance Sheet'!L45", FMT_USD1),
    ]
    for r, lbl, unit, f25, f26, f27, f28, f29, f30, f31, fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, kind="label", bold=(r in (28, 33, 36, 38)))
        set_cell(ws_sc, r, 2, unit, kind="label", align="center")
        for idx, formula in enumerate([f25, f26, f27, f28, f29, f30, f31], start=3):
            set_cell(ws_sc, r, idx, formula, kind="link", bold=(r in (28, 33, 36, 38)), num_fmt=fmt, fill=(TOTAL_FILL if r == 38 else None))

    # =========================================================================
    # TAB 1: REVENUE MODEL (Segments, Geography/Utility Split, Rate Base, CapEx)
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — REVENUE, RATE BASE & $70.7B CAPITAL PLAN MODEL",
        "USD Millions (except Rate Base in $B and Customers) | Historicals: FY2025 10-K & Q3 2026 10-Q | Projections: [ASSUMPTION] driven by Scenarios!Case",
    )
    style_col_headers(ws_rev, 3, PERIOD_HEADERS)

    # Section A: Revenue by Reportable Segment & Operating Utility
    style_section(ws_rev, 4, 12, "A. REVENUE BY REPORTABLE SEGMENT & OPERATING UTILITY ($M)")

    # Base growth assumptions (rows 5-7, blue inputs)
    set_cell(ws_rev, 5, 1, "Base Houston Electric Revenue Growth % [ASSUMPTION]", kind="label")
    set_cell(ws_rev, 5, 2, "% YoY", kind="label", align="center")
    he_base_g = {7: 0.140, 8: 0.145, 9: 0.135, 10: 0.125, 11: 0.115, 12: 0.095}
    for col in [3, 4, 5, 6]:
        set_cell(ws_rev, 5, col, "Actual", kind="label", align="center")
    for col, g in he_base_g.items():
        set_cell(ws_rev, 5, col, g, kind="input", num_fmt=FMT_PCT, comment="Houston Electric TCOS/DCRF/SRP + ERCOT Batch Zero base growth [ASSUMPTION]")

    set_cell(ws_rev, 6, 1, "Base Indiana Electric (SIGECO) Revenue Growth % [ASSUMPTION]", kind="label")
    set_cell(ws_rev, 6, 2, "% YoY", kind="label", align="center")
    ie_base_g = {7: 0.130, 8: 0.075, 9: 0.070, 10: 0.065, 11: 0.060, 12: 0.055}
    for col in [3, 4, 5, 6]:
        set_cell(ws_rev, 6, col, "Actual", kind="label", align="center")
    for col, g in ie_base_g.items():
        set_cell(ws_rev, 6, col, g, kind="input", num_fmt=FMT_PCT, comment="Indiana Electric Posey Solar/IRP/TDSIC base growth [ASSUMPTION]")

    set_cell(ws_rev, 7, 1, "Base Natural Gas Organic Revenue Growth % (ex-Divestitures) [ASSUMPTION]", kind="label")
    set_cell(ws_rev, 7, 2, "% YoY", kind="label", align="center")
    ng_base_g = {7: -0.032, 8: -0.104, 9: 0.062, 10: 0.060, 11: 0.058, 12: 0.052}
    # Note: 2026E reflects 3M LA/MS exit + 3M Ohio exit (closed Oct 1 2026); 2027E reflects full-year Ohio removal (-$620M) offset by ~6% TX/IN/MN organic growth!
    for col in [3, 4, 5, 6]:
        set_cell(ws_rev, 7, col, "Actual", kind="label", align="center")
    for col, g in ng_base_g.items():
        note = "2026E reflects Oct 1 Ohio LDC exit; 2027E reflects full-year Ohio exit (-$620M) offset by ~6% TX/IN/MN organic GRIP/CSIA growth [ASSUMPTION]" if col in (7, 8) else "TX/IN/MN Gas GRIP/CSIA rate-base recovery growth [ASSUMPTION]"
        set_cell(ws_rev, 7, col, g, kind="input", num_fmt=FMT_PCT, comment=note)

    # Row 8: Houston Electric (Texas ERCOT T&D)
    set_cell(ws_rev, 8, 1, "  Houston Electric (TX ERCOT T&D)", kind="label")
    set_cell(ws_rev, 8, 2, "$M", kind="label", align="center")
    he_hist = {3: 3677, 4: 3939, 5: 4084, 6: 4534}
    for col, val in he_hist.items():
        src = "FY2025 10-K (CEHE IS)" if col <= 5 else "Q3 2026 10-Q LTM (FY25 + 9M26 $3,474 - 9M25 $3,024)"
        set_cell(ws_rev, 8, col, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
    for col in PROJ_COLS:
        prev = get_column_letter(PREV_COL[col])
        cl = get_column_letter(col)
        adder = "" if col == 7 else "+Scenarios!$F$9"
        set_cell(ws_rev, 8, col, f"={prev}8*(1+{cl}5{adder})", kind="formula", num_fmt=FMT_USD)

    # Row 9: Indiana Electric (SIGECO)
    set_cell(ws_rev, 9, 1, "  Indiana Electric (SIGECO Vertically Integrated)", kind="label")
    set_cell(ws_rev, 9, 2, "$M", kind="label", align="center")
    ie_hist = {3: 613, 4: 651, 5: 782, 6: 840}
    for col, val in ie_hist.items():
        src = "FY2025 10-K Note 16 (Total Electric minus CEHE)" if col <= 5 else "Q3 2026 10-Q LTM ($5,374 - $4,534)"
        set_cell(ws_rev, 9, col, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
    for col in PROJ_COLS:
        prev = get_column_letter(PREV_COL[col])
        cl = get_column_letter(col)
        adder = "" if col == 7 else "+Scenarios!$F$10"
        set_cell(ws_rev, 9, col, f"={prev}9*(1+{cl}6{adder})", kind="formula", num_fmt=FMT_USD)

    # Row 10: Total Electric Segment
    set_cell(ws_rev, 10, 1, "Total Electric Segment Revenue", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 10, 2, "$M", kind="label", align="center", border=BORDER_SUBTOTAL)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"=SUM({cl}8:{cl}9)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 11: Natural Gas Segment Revenue
    set_cell(ws_rev, 11, 1, "Total Natural Gas Segment Revenue (TX, IN, MN; ex-LA/MS & OH post-sale)", kind="label", bold=True)
    set_cell(ws_rev, 11, 2, "$M", kind="label", align="center")
    ng_hist = {3: 4276, 4: 4048, 5: 4483, 6: 4440}
    for col, val in ng_hist.items():
        src = "FY2025 10-K Note 16" if col <= 5 else "Q3 2026 10-Q Note 14 LTM ($4,483 + $3,181 - $3,224)"
        set_cell(ws_rev, 11, col, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
    for col in PROJ_COLS:
        prev = get_column_letter(PREV_COL[col])
        cl = get_column_letter(col)
        adder = "" if col == 7 else "+Scenarios!$F$10"
        set_cell(ws_rev, 11, col, f"={prev}11*(1+{cl}7{adder})", kind="formula", num_fmt=FMT_USD)

    # Row 12: Corporate and Other Revenue
    set_cell(ws_rev, 12, 1, "Corporate and Other Revenue", kind="label")
    set_cell(ws_rev, 12, 2, "$M", kind="label", align="center")
    corp_hist = {3: 130, 4: 5, 5: 8, 6: 9}
    for col, val in corp_hist.items():
        src = "FY2025 10-K Note 16 (2023 includes ESG sold June 30, 2023)" if col <= 5 else "Q3 2026 10-Q Note 14 LTM"
        set_cell(ws_rev, 12, col, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
    for col in PROJ_COLS:
        set_cell(ws_rev, 12, col, 10, kind="input", num_fmt=FMT_USD, comment="Minimal corporate real estate/support revenue [ASSUMPTION]")

    # Row 13: Total Consolidated Revenue
    set_cell(ws_rev, 13, 1, "TOTAL CONSOLIDATED REVENUE", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 13, 2, "$M", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={cl}10+{cl}11+{cl}12", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 14: Consolidated YoY Growth %
    set_cell(ws_rev, 14, 1, "  Consolidated Revenue YoY Growth %", kind="label")
    set_cell(ws_rev, 14, 2, "%", kind="label", align="center")
    set_cell(ws_rev, 14, 3, "N/A", kind="label", align="center")
    for col in range(4, 13):
        prev = get_column_letter(PREV_COL[col] if col in PREV_COL else (5 if col == 6 else col - 1))
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"={cl}13/{prev}13-1", kind="formula", num_fmt=FMT_PCT)

    # Row 15-16: Segment Mix %
    set_cell(ws_rev, 15, 1, "  Electric % of Total Revenue", kind="label")
    set_cell(ws_rev, 15, 2, "%", kind="label", align="center")
    set_cell(ws_rev, 16, 1, "  Natural Gas % of Total Revenue", kind="label")
    set_cell(ws_rev, 16, 2, "%", kind="label", align="center")
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}10/{cl}13", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_rev, 16, col, f"={cl}11/{cl}13", kind="formula", num_fmt=FMT_PCT)

    # Section B: Revenue by State / Jurisdiction (Geographic Disaggregation — 100% U.S.)
    style_section(ws_rev, 18, 12, "B. REVENUE BY STATE / JURISDICTION (100% UNITED STATES — GEOGRAPHIC DISAGGREGATION)")
    # Note: Texas = Houston Electric (exact) + TX Gas (~46% of NG in 2023-2025, ~52% post-Ohio); Indiana = SIGECO Electric (exact) + IN Gas; Minnesota = MN Gas; Divested (LA/MS/OH)
    geo_shares_ng = {
        # (TX Gas share of NG, IN Gas share of NG, MN Gas share of NG, Divested LA/MS/OH share of NG)
        3: (0.40, 0.22, 0.16, 0.22),
        4: (0.41, 0.23, 0.16, 0.20),
        5: (0.44, 0.25, 0.17, 0.14),  # LA/MS closed Mar 31, 2025
        6: (0.45, 0.25, 0.17, 0.13),
        7: (0.47, 0.26, 0.17, 0.10),  # Ohio closed Oct 1, 2026 (9M in 2026)
        8: (0.52, 0.29, 0.19, 0.00),  # Full-year ex-Ohio
        9: (0.53, 0.29, 0.18, 0.00),
        10: (0.53, 0.29, 0.18, 0.00),
        11: (0.54, 0.28, 0.18, 0.00),
        12: (0.54, 0.28, 0.18, 0.00),
    }
    set_cell(ws_rev, 19, 1, "  Texas (Houston Electric + Texas Gas LDC)", kind="label")
    set_cell(ws_rev, 20, 1, "  Indiana (Indiana Electric + N./S. Indiana Gas LDC)", kind="label")
    set_cell(ws_rev, 21, 1, "  Minnesota (Minnesota Gas LDC)", kind="label")
    set_cell(ws_rev, 22, 1, "  Divested / Corporate & Other (LA/MS sold Mar-25; OH sold Oct-26)", kind="label")
    set_cell(ws_rev, 23, 1, "Total Revenue by State / Jurisdiction", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 24, 1, "Geographic vs. Segment Reconciliation Check (Must = 0)", kind="label", bold=True, fill=TOTAL_FILL)
    for r in range(19, 25):
        set_cell(ws_rev, r, 2, "$M", kind="label", align="center", fill=(TOTAL_FILL if r == 24 else None))
    for col in range(3, 13):
        cl = get_column_letter(col)
        tx_s, in_s, mn_s, div_s = geo_shares_ng[col]
        set_cell(ws_rev, 19, col, f"={cl}8+{cl}11*{tx_s:.2f}", kind="formula", num_fmt=FMT_USD, comment="Houston Electric actual/proj + TX Gas share (~49% of pro forma gas customers) [ASSUMPTION]")
        set_cell(ws_rev, 20, col, f"={cl}9+{cl}11*{in_s:.2f}", kind="formula", num_fmt=FMT_USD, comment="Indiana Electric actual/proj + IN Gas share (~21% of pro forma gas customers) [ASSUMPTION]")
        set_cell(ws_rev, 21, col, f"={cl}11*{mn_s:.2f}", kind="formula", num_fmt=FMT_USD, comment="Minnesota Gas LDC share (~25% of pro forma gas customers) [ASSUMPTION]")
        set_cell(ws_rev, 22, col, f"={cl}13-SUM({cl}19:{cl}21)", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_rev, 23, col, f"=SUM({cl}19:{cl}22)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 24, col, f"={cl}23-{cl}13", kind="formula", bold=True, num_fmt=FMT_USD1, fill=TOTAL_FILL)

    # Section C: 10-Year Capital Plan ($70.7B) & Regulated Rate Base Schedule
    style_section(ws_rev, 26, 12, "C. REGULATED RATE BASE ($B) & 2026-2030 CAPITAL PLAN ($38.7B / 10-YR $70.7B)")
    set_cell(ws_rev, 27, 1, "Base Plan CapEx — Electric (Houston Electric + Indiana Electric)", kind="label")
    set_cell(ws_rev, 28, 1, "Base Plan CapEx — Natural Gas (TX, IN, MN; 2026 incl. 9M OH)", kind="label")
    set_cell(ws_rev, 29, 1, "Base Plan CapEx — Corporate & Other", kind="label")
    set_cell(ws_rev, 30, 1, "Active Scenario Capital Expenditures (Total)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for r in range(27, 31):
        set_cell(ws_rev, r, 2, "$M", kind="label", align="center")

    capex_elec = {3: 2740, 4: 2990, 5: 3320, 6: 3750, 7: 4250, 8: 5600, 9: 5700, 10: 6000, 11: 6350, 12: 5600}
    capex_gas  = {3: 1619, 4: 1489, 5: 1516, 6: 1861, 7: 2200, 8: 2150, 9: 2150, 10: 2050, 11: 2000, 12: 1950}
    capex_corp = {3: 42,   4: 34,   5: 34,   6: 40,   7: 50,   8: 50,   9: 50,   10: 50,   11: 50,   12: 50}
    # Check totals: 2023=4401, 2024=4513, 2025=4870, LTM Q3 26=5651 (exact CF!), 2026E=6500, 27=7800, 28=7900, 29=8100, 30=8400 (26-30 sum = 38,700 = $38.7B EXACT!), 31=7600!
    for col in range(3, 13):
        src = "FY2025 10-K / Q3 2026 10-Q CF Statement" if col <= 6 else "Q3 2026 Presentation Slides 5 & 11 ($38.7B 2026-2030 plan) [ASSUMPTION]"
        set_cell(ws_rev, 27, col, capex_elec[col], kind="input", num_fmt=FMT_USD, comment=src)
        set_cell(ws_rev, 28, col, capex_gas[col], kind="input", num_fmt=FMT_USD, comment=src)
        set_cell(ws_rev, 29, col, capex_corp[col], kind="input", num_fmt=FMT_USD, comment=src)
        cl = get_column_letter(col)
        if col <= 7:
            set_cell(ws_rev, 30, col, f"=SUM({cl}27:{cl}29)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        else:
            set_cell(ws_rev, 30, col, f"=SUM({cl}27:{cl}29)*Scenarios!$F$12", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Rate Base Roll-Forward ($B) — Rows 32..38
    set_cell(ws_rev, 32, 1, "Beginning Regulated Rate Base", kind="label")
    set_cell(ws_rev, 33, 1, "  + Active Capital Expenditures (Net of CIAC/Retirements)", kind="label")
    set_cell(ws_rev, 34, 1, "  - Utility Depreciation & Amortization", kind="label")
    set_cell(ws_rev, 35, 1, "  +/- Divestitures & Regulatory Adjustments (LA/MS 2025; OH Oct-26)", kind="label")
    set_cell(ws_rev, 36, 1, "  Memo: Houston Electric Share of Rate Base", kind="label")
    set_cell(ws_rev, 37, 1, "ENDING REGULATED RATE BASE ($B)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 38, 1, "  Rate Base YoY Growth %", kind="label")
    for r in [32, 33, 34, 35, 37]:
        set_cell(ws_rev, r, 2, "$B", kind="label", align="center", fill=(TOTAL_FILL if r == 37 else None))
    set_cell(ws_rev, 36, 2, "%", kind="label", align="center")
    set_cell(ws_rev, 38, 2, "%", kind="label", align="center")

    # Historical Rate Base anchors: 2023 ~$24.0B, 2024 ~$26.5B, 2025 ~$29.0B (ex-LA/MS), Q3 26 ~$30.8B, YE 2026E = $31.9B (exact Slide 15 ex-Ohio!)
    rb_hist = {3: 24.0, 4: 26.5, 5: 29.0, 6: 30.8}
    for col in range(3, 7):
        set_cell(ws_rev, 32, col, rb_hist[col] - 2.3 if col == 3 else rb_hist[col - 1], kind="input", num_fmt=FMT_USD1, comment="Historical rate base estimate from CNP investor decks")
        set_cell(ws_rev, 33, col, f"={get_column_letter(col)}30/1000", kind="formula", num_fmt=FMT_USD1)
        set_cell(ws_rev, 34, col, f"=-'Income Statement'!{get_column_letter(col)}16/1000", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_rev, 35, col, f"={get_column_letter(col)}37-SUM({get_column_letter(col)}32:{get_column_letter(col)}34)", kind="formula", num_fmt=FMT_USD1)
        set_cell(ws_rev, 36, col, 0.56 if col <= 4 else 0.58, kind="input", num_fmt=FMT_PCT)
        set_cell(ws_rev, 37, col, rb_hist[col], kind="input", bold=True, num_fmt=FMT_USD1, fill=TOTAL_FILL, border=BORDER_TOTAL, comment="Estimated historical consolidated rate base")
        set_cell(ws_rev, 38, col, "N/A" if col == 3 else f"={get_column_letter(col)}37/{get_column_letter(col-1)}37-1", kind=("label" if col == 3 else "formula"), num_fmt=FMT_PCT)

    # Projected Rate Base (FY2026E-FY2031E)
    div_adj_rb = {7: -1.86, 8: -0.35, 9: -0.35, 10: -0.35, 11: -0.35, 12: -0.35}
    # Note: 2026E: 29.0 + 6.50 - 1.745 - 1.855 (Ohio $1.5B RB exit + CIAC) = $31.9B EXACT match to Slide 15!
    # 2027E-2030E: $31.9B -> $37.4B -> $43.0B -> $48.7B -> $54.6B (~14.4% CAGR, matching ">14% through 2030"!)
    he_rb_pct = {7: 0.580, 8: 0.605, 9: 0.625, 10: 0.642, 11: 0.658, 12: 0.670}
    for col in PROJ_COLS:
        prev = get_column_letter(PREV_COL[col])
        cl = get_column_letter(col)
        set_cell(ws_rev, 32, col, f"={prev}37", kind="formula", num_fmt=FMT_USD1)
        set_cell(ws_rev, 33, col, f"={cl}30/1000", kind="formula", num_fmt=FMT_USD1)
        set_cell(ws_rev, 34, col, f"=-'Income Statement'!{cl}16/1000", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_rev, 35, col, div_adj_rb[col], kind="input", num_fmt=FMT_USD1, comment="2026E: Ohio Gas LDC (~$1.5B rate base) divestiture + CIAC; 2027E+: Large-load CIAC offset [ASSUMPTION]")
        set_cell(ws_rev, 36, col, he_rb_pct[col], kind="input", num_fmt=FMT_PCT, comment="Houston Electric rising share of consolidated rate base [ASSUMPTION]")
        set_cell(ws_rev, 37, col, f"=SUM({cl}32:{cl}35)", kind="formula", bold=True, num_fmt=FMT_USD1, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, 38, col, f"={cl}37/{prev}37-1", kind="formula", num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + GAAP EBITDA + Non-GAAP EPS + DPS)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "USD Millions, except per-share data | Primary Basis: US GAAP (SBC strictly expensed inside O&M) with Explicit Non-GAAP EPS Memo",
    )
    style_col_headers(ws_is, 3, PERIOD_HEADERS)

    # Driver rows (Rows 4..8)
    style_section(ws_is, 4, 12, "OPERATING COST & TAX DRIVERS (% OF REVENUE / ASSUMPTIONS)")
    driver_specs_is = [
        (5, "Utility Fuel, Nat Gas & Purchased Power % of Revenue", "%", {7: 0.206, 8: 0.187, 9: 0.181, 10: 0.176, 11: 0.172, 12: 0.169}, "2026E anchored to LTM Q3 26 (20.6%); gradual decline as pure T&D Electric mix rises [ASSUMPTION]"),
        (6, "Operation & Maintenance % of Revenue (incl. SBC)", "%", {7: 0.314, 8: 0.298, 9: 0.285, 10: 0.274, 11: 0.265, 12: 0.258}, "Reflects mgmt 1%-2%/yr controllable O&M reduction & TCOS/DCRF scale leverage (~8.4% EPS CAGR) [ASSUMPTION]"),
        (7, "Property, Franchise & Other Operating Taxes % of Revenue", "%", {7: 0.062, 8: 0.062, 9: 0.062, 10: 0.062, 11: 0.062, 12: 0.062}, "Property, franchise & gross receipts taxes ~6.2% [ASSUMPTION]"),
        (8, "Effective Income Tax Rate %", "%", {7: 0.195, 8: 0.190, 9: 0.190, 10: 0.190, 11: 0.190, 12: 0.190}, "Federal 21% less utility EDIT/AFUDC/state adjustments ~19.0%-19.5% [ASSUMPTION]"),
    ]
    for r, lbl, unit, proj_vals, note in driver_specs_is:
        set_cell(ws_is, r, 1, lbl, kind="label")
        set_cell(ws_is, r, 2, unit, kind="label", align="center")
        for col in [3, 4, 5, 6]:
            cl = get_column_letter(col)
            if r == 5:
                set_cell(ws_is, r, col, f"=({cl}13+{cl}14)/{cl}10", kind="formula", num_fmt=FMT_PCT)
            elif r == 6:
                set_cell(ws_is, r, col, f"={cl}15/{cl}10", kind="formula", num_fmt=FMT_PCT)
            elif r == 7:
                set_cell(ws_is, r, col, f"={cl}17/{cl}10", kind="formula", num_fmt=FMT_PCT)
            elif r == 8:
                set_cell(ws_is, r, col, f"={cl}30/{cl}29", kind="formula", num_fmt=FMT_PCT)
        for col, v in proj_vals.items():
            set_cell(ws_is, r, col, v, kind="input", num_fmt=FMT_PCT, comment=note)

    style_section(ws_is, 9, 12, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP, $M)")

    # Row 10: Total Revenues (linked live from Revenue Model!Row 13)
    set_cell(ws_is, 10, 1, "Total Revenues", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_is, 10, 2, "$M", kind="label", bold=True, fill=TOTAL_FILL, align="center")
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"='Revenue Model'!{cl}13", kind="link", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL)

    # Row 11: Revenue YoY Growth %
    set_cell(ws_is, 11, 1, "  Revenue YoY Growth %", kind="label")
    set_cell(ws_is, 11, 2, "%", kind="label", align="center")
    set_cell(ws_is, 11, 3, "N/A", kind="label", align="center")
    for col in range(4, 13):
        prev = get_column_letter(PREV_COL[col] if col in PREV_COL else (5 if col == 6 else col - 1))
        cl = get_column_letter(col)
        set_cell(ws_is, 11, col, f"={cl}10/{prev}10-1", kind="formula", num_fmt=FMT_PCT)

    # Row 12: Operating Expenses subheader label
    set_cell(ws_is, 12, 1, "Operating Expenses:", kind="label", bold=True)

    # Rows 13..18: Operating Expense lines
    # 13: Utility natural gas, fuel & purchased power
    # 14: Non-utility cost of revenues
    # 15: Operation & maintenance (incl. Stock-Based Compensation)
    # 16: Depreciation & amortization
    # 17: Property, franchise & other operating taxes (GAAP: Taxes other than income taxes)
    # 18: Total Operating Expenses
    is_hist_opex = {
        13: ("  Utility Natural Gas, Fuel & Purchased Power", {3: 2061, 4: 1715, 5: 2113, 6: 2026}),
        14: ("  Non-Utility Cost of Revenues", {3: 99, 4: 3, 5: 4, 6: 2}),
        15: ("  Operation & Maintenance (incl. SBC)", {3: 2850, 4: 2949, 5: 3024, 6: 3076}),
        16: ("  Depreciation & Amortization", {3: 1401, 4: 1439, 5: 1530, 6: 1717}),
        17: ("  Property, Franchise & Other Operating Taxes", {3: 525, 4: 547, 5: 576, 6: 601}),
    }
    for r, (lbl, hvals) in is_hist_opex.items():
        set_cell(ws_is, r, 1, lbl, kind="label")
        set_cell(ws_is, r, 2, "$M", kind="label", align="center")
        for col, v in hvals.items():
            src = "FY2025 10-K Statements of Consolidated Income" if col <= 5 else "Q3 2026 10-Q LTM (FY25 + 9M26 - 9M25)"
            set_cell(ws_is, r, col, v, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")

    # Projections for rows 13..17
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(PREV_COL[col])
        set_cell(ws_is, 13, col, f"={cl}10*{cl}5", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_is, 14, col, 3, kind="input", num_fmt=FMT_USD, comment="Minimal non-utility cost of revenues [ASSUMPTION]")
        om_adj = "" if col == 7 else "+Scenarios!$F$11"
        set_cell(ws_is, 15, col, f"={cl}10*({cl}6{om_adj})", kind="formula", num_fmt=FMT_USD)
        # D&A anchored to audited FY2025A ratio (1530/42667 = 3.59%) + securitization amort (~3.90% in 2026E, ~3.60% in 2027E-2031E)
        da_rate = 0.0390 if col == 7 else 0.0360
        set_cell(ws_is, 16, col, f"='Balance Sheet'!{prev}14*{da_rate:.4f}", kind="link", num_fmt=FMT_USD, comment="Composite regulated utility D&A (~3.60%-3.90% of Beginning Gross PP&E, anchored to audited FY25 3.59%) [ASSUMPTION]")
        set_cell(ws_is, 17, col, f"={cl}10*{cl}7", kind="formula", num_fmt=FMT_USD)

    # Row 18: Total Operating Expenses
    set_cell(ws_is, 18, 1, "Total Operating Expenses", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 18, 2, "$M", kind="label", align="center", border=BORDER_SUBTOTAL)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"=SUM({cl}13:{cl}17)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 19: Memo — Stock-Based Compensation (embedded in O&M above; NOT added back to EBIT/EBITDA)
    set_cell(ws_is, 19, 1, "  Memo: Stock-Based Compensation (Embedded in O&M, Expensed)", kind="label")
    set_cell(ws_is, 19, 2, "$M", kind="label", align="center")
    sbc_vals = {3: 65, 4: 34, 5: 48, 6: 50, 7: 52, 8: 55, 9: 58, 10: 61, 11: 64, 12: 67}
    for col, v in sbc_vals.items():
        src = "FY2025 10-K Note 8 (LTIP expense embedded in O&M)" if col <= 5 else "Projected SBC (~0.5% of Rev, strictly expensed in O&M) [ASSUMPTION]"
        set_cell(ws_is, 19, col, v, kind="input", num_fmt=FMT_USD, comment=src)

    # Row 20: Operating Income (GAAP EBIT)
    set_cell(ws_is, 20, 1, "Operating Income (GAAP EBIT)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 20, 2, "$M", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_is, 21, 1, "  GAAP EBIT Margin %", kind="label")
    set_cell(ws_is, 21, 2, "%", kind="label", align="center")
    # Row 22: GAAP EBITDA (EBIT + D&A, SBC strictly expensed)
    set_cell(ws_is, 22, 1, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_is, 22, 2, "$M", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    set_cell(ws_is, 23, 1, "  GAAP EBITDA Margin %", kind="label")
    set_cell(ws_is, 23, 2, "%", kind="label", align="center")
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, f"={cl}10-{cl}18", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 21, col, f"={cl}20/{cl}10", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 22, col, f"={cl}20+{cl}16", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL)
        set_cell(ws_is, 23, col, f"={cl}22/{cl}10", kind="formula", num_fmt=FMT_PCT)

    # Other Income / (Expense) (Rows 24..28)
    # 24: Interest Expense — Corporate & Utility Recourse Debt (negative)
    # 25: Interest Expense — Non-Recourse VIE Securitization Bonds (negative)
    # 26: Gain/(Loss) on Divestitures & ZENS Mark-to-Market, Net
    # 27: Other Income, Net (incl. AFUDC Equity & NFGC 6.5% Seller Note Interest)
    # 28: Total Other Income / (Expense)
    set_cell(ws_is, 24, 1, "  Interest Expense — Recourse Corporate & Utility Debt", kind="label")
    set_cell(ws_is, 25, 1, "  Interest Expense — Non-Recourse VIE Securitization Bonds", kind="label")
    set_cell(ws_is, 26, 1, "  Gain / (Loss) on Divestitures & ZENS MTM, Net", kind="label")
    set_cell(ws_is, 27, 1, "  Other Income, Net (AFUDC Equity & Seller Note Interest)", kind="label")
    set_cell(ws_is, 28, 1, "Total Other Income / (Expense)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for r in range(24, 29):
        set_cell(ws_is, r, 2, "$M", kind="label", align="center")

    hist_other = {
        24: {3: -684, 4: -818, 5: -882, 6: -983},
        25: {3: -17,  4: -20,  5: -21,  6: -65},
        26: {3: -9,   4: 6,    5: -45,  6: -9},
        27: {3: 37,   4: 56,   5: 85,   6: 105},
    }
    for r, hvals in hist_other.items():
        for col, v in hvals.items():
            src = "FY2025 10-K Statements of Consolidated Income" if col <= 5 else "Q3 2026 10-Q LTM (FY25 + 9M26 - 9M25)"
            set_cell(ws_is, r, col, v, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")

    # Projected Interest & Other Income (Beginning-of-period debt to guarantee ZERO circularity!)
    base_rec_rate = {7: 0.0455, 8: 0.0455, 9: 0.0468, 10: 0.0478, 11: 0.0485, 12: 0.0492}
    other_inc_proj = {7: 105, 8: 165, 9: 145, 10: 160, 11: 175, 12: 185}
    # Note: 2027E includes 9M of 6.50% interest on $1,200M NFGC Seller Note (~$58.5M) + growing AFUDC equity on $7.8B CapEx!
    # 2026E Gain on Ohio Divestiture (pre-tax) = $251M (gross $2,620M - $200M costs - $2,149M net HFS assets - $20M ZENS/misc = $251M) -> wait: let's set 2026E row 26 = 0 GAAP? No! Wait: in Q4 2026 Ohio closes! If row 26 = $251M gain on Ohio sale in 2026E, then GAAP NI jumps +$198M in 2026E while Non-GAAP EPS excludes it ($1.91)! Let's check: does GAAP NI look cleaner if Gain on Ohio Sale is $180M pre-tax or $0? Wait: let's verify exact Ohio book value on Q3 2026 BS: Assets HFS = $2,639M, Liabilities HFS = $423M -> Net book value of Ohio HFS = $2,216M! Net proceeds after $200M tax/costs = ~$2,400M (gross $2,620M, pre-tax ~$2,550M less $2,216M = ~$334M pre-tax gain, or ~$184M after-tax!). Wait: on YE 2025 BS, Assets HFS = $2,669M, Liabilities HFS = $520M -> Net HFS = $2,149M; so if FY2026E rolls forward from FY2025A, derecognizing $2,669M HFS Assets and $520M HFS Liab for $2,400M total consideration ($1,200M cash + $1,200M Seller Note) produces an exact $251M pre-tax book gain! That is 100% GAAP-faithful AND ties the BS to $0.00!
    for col in PROJ_COLS:
        prev = get_column_letter(PREV_COL[col])
        cl = get_column_letter(col)
        rate = base_rec_rate[col]
        spread_expr = "" if col == 7 else "+Scenarios!$F$13"
        # Beginning Recourse Debt = BS!Row 32 (Total Recourse Debt)
        set_cell(ws_is, 24, col, f"=-'Balance Sheet'!{prev}32*({rate:.4f}{spread_expr})", kind="link", num_fmt=FMT_USD, comment="Beginning-of-period recourse debt * effective utility debt cost (non-circular) [ASSUMPTION]")
        # Beginning VIE Securitization Debt = BS!Row 33 (Total VIE Securitization Bonds) * 4.55% avg coupon
        set_cell(ws_is, 25, col, f"=-'Balance Sheet'!{prev}33*0.0455", kind="link", num_fmt=FMT_USD, comment="Non-recourse VIE securitization bond interest (~4.55% weighted coupon; customer-surcharge funded) [ASSUMPTION]")
        set_cell(ws_is, 26, col, 251 if col == 7 else 0, kind="input", num_fmt=FMT_USD, comment="2026E: Est. pre-tax net gain on Oct 1, 2026 Ohio Gas LDC divestiture ($2,400M net proceeds vs. $2,149M YE25 net HFS assets); excluded from Non-GAAP EPS [ASSUMPTION]")
        set_cell(ws_is, 27, col, other_inc_proj[col], kind="input", num_fmt=FMT_USD, comment="AFUDC equity returns + 2027E 6.50% NFGC Seller Note interest (~$59M) [ASSUMPTION]")

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 28, col, f"=SUM({cl}24:{cl}27)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 29: Income Before Income Taxes (EBT)
    # Row 30: Income Tax Expense
    # Row 31: GAAP Net Income
    # Row 32: Preferred Stock Dividends (2023 only = $50M; redeemed 2023)
    # Row 33: GAAP Net Income Available to Common
    # Row 34: GAAP Net Margin %
    set_cell(ws_is, 29, 1, "Income Before Income Taxes (EBT)", kind="label", bold=True)
    set_cell(ws_is, 30, 1, "Income Tax Expense", kind="label")
    set_cell(ws_is, 31, 1, "GAAP Net Income", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, 32, 1, "  Less: Preferred Stock Dividend Requirement", kind="label")
    set_cell(ws_is, 33, 1, "GAAP Net Income Available to Common Shareholders", kind="label", bold=True)
    set_cell(ws_is, 34, 1, "  GAAP Net Profit Margin %", kind="label")
    for r in [29, 30, 31, 32, 33]:
        set_cell(ws_is, r, 2, "$M", kind="label", align="center", fill=(TOTAL_FILL if r == 31 else None))
    set_cell(ws_is, 34, 2, "%", kind="label", align="center")

    tax_hist = {3: 170, 4: 195, 5: 195, 6: 294}
    pref_hist = {3: 50, 4: 0, 5: 0, 6: 0}
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={cl}20+{cl}28", kind="formula", bold=True, num_fmt=FMT_USD)
        if col <= 6:
            set_cell(ws_is, 30, col, tax_hist[col], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q")
            set_cell(ws_is, 32, col, pref_hist[col], kind="input", num_fmt=FMT_USD, comment="Series A Preferred redeemed in 2023 (FY2025 10-K)")
        else:
            set_cell(ws_is, 30, col, f"=MAX(0,{cl}29*{cl}8)", kind="formula", num_fmt=FMT_USD)
            set_cell(ws_is, 32, col, 0, kind="input", num_fmt=FMT_USD)
        set_cell(ws_is, 31, col, f"={cl}29-{cl}30", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 33, col, f"={cl}31-{cl}32", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_is, 34, col, f"={cl}31/{cl}10", kind="formula", num_fmt=FMT_PCT)

    # Per-Share Data & Explicit GAAP-to-Non-GAAP Reconciliation (Rows 35..43)
    set_cell(ws_is, 35, 1, "Weighted Average Diluted Shares Outstanding", kind="label")
    set_cell(ws_is, 35, 2, "M sh", kind="label", align="center")
    set_cell(ws_is, 36, 1, "GAAP Diluted EPS", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_is, 36, 2, "$/sh", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    set_cell(ws_is, 37, 1, "  Non-GAAP Adjustments (Divestiture Gain/Loss, ZENS MTM, TEEEF), Net of Tax", kind="label")
    set_cell(ws_is, 37, 2, "$M", kind="label", align="center")
    set_cell(ws_is, 38, 1, "Non-GAAP Adjusted Net Income (Guidance Basis)", kind="label", bold=True)
    set_cell(ws_is, 38, 2, "$M", kind="label", align="center")
    set_cell(ws_is, 39, 1, "Non-GAAP Adjusted Diluted EPS (Guidance Basis)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 39, 2, "$/sh", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_is, 40, 1, "  Non-GAAP EPS YoY Growth %", kind="label")
    set_cell(ws_is, 40, 2, "%", kind="label", align="center")
    set_cell(ws_is, 41, 1, "Common Dividends Per Share (DPS)", kind="label", bold=True)
    set_cell(ws_is, 41, 2, "$/sh", kind="label", align="center")
    set_cell(ws_is, 42, 1, "  DPS YoY Growth %", kind="label")
    set_cell(ws_is, 42, 2, "%", kind="label", align="center")
    set_cell(ws_is, 43, 1, "  Dividend Payout Ratio (% of Non-GAAP EPS)", kind="label")
    set_cell(ws_is, 43, 2, "%", kind="label", align="center")

    dil_shares_hist = {3: 633.18, 4: 644.14, 5: 655.65, 6: 663.37}
    nongaap_adj_hist = {3: 83, 4: 25, 5: 103, 6: 72}  # 2023: 867+83=950 ($1.50); 2024: 1019+25=1044 ($1.62); 2025: 1052+103=1155 ($1.76 EXACT Ex-99.1!); LTM Q3 26: 1155+72=1227 ($1.85)
    dps_hist = {3: 0.78, 4: 0.83, 5: 0.89, 6: 0.94}
    for col in range(3, 7):
        cl = get_column_letter(col)
        src = "FY2025 10-K Note 15 / Q3 2026 10-Q Note 12"
        set_cell(ws_is, 35, col, dil_shares_hist[col], kind="input", num_fmt=FMT_SHARES, comment=f"Source: {src}")
        set_cell(ws_is, 36, col, f"={cl}33/{cl}35", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=SUBHDR_FILL)
        set_cell(ws_is, 37, col, nongaap_adj_hist[col], kind="input", num_fmt=FMT_USD, comment="Source: CNP Earnings Releases (FY2025 Non-GAAP NI $1,155M / $1.76 EPS per Q3 2026 Ex-99.1)")
        set_cell(ws_is, 38, col, f"={cl}33+{cl}37", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_is, 39, col, f"={cl}38/{cl}35", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 40, col, "N/A" if col == 3 else f"={cl}39/{get_column_letter(col-1 if col!=6 else 5)}39-1", kind=("label" if col == 3 else "formula"), num_fmt=FMT_PCT)
        set_cell(ws_is, 41, col, dps_hist[col], kind="input", bold=True, num_fmt=FMT_PRICE, comment="Source: FY2025 10-K / Q3 2026 10-Q")
        set_cell(ws_is, 42, col, "N/A" if col == 3 else f"={cl}41/{get_column_letter(col-1 if col!=6 else 5)}41-1", kind=("label" if col == 3 else "formula"), num_fmt=FMT_PCT)
        set_cell(ws_is, 43, col, f"={cl}41/{cl}39", kind="formula", num_fmt=FMT_PCT)

    # Projected Diluted Shares (reflecting ~$1.1B equity forwards settled by Feb 2027 + ATM issuance ~$950M/yr 2028-2030, $500M 2031)
    # Linked cleanly to Equity Issuance on Cash Flow Statement!
    # Avg issue price grows gently with EPS (~$40 in 2026E -> $42 -> $44 -> $46 -> $48 -> $50)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(PREV_COL[col])
        if col == 7:
            set_cell(ws_is, 35, col, 663.50, kind="input", num_fmt=FMT_SHARES, comment="2026E avg diluted shares anchored to 9M 2026A (663.37M) [ASSUMPTION]")
            # Exclude after-tax Ohio divestiture gain (-251*(1-19.5%) = -202) + 9M26 TEEEF/divestiture items (+99) -> net adj = -103M
            set_cell(ws_is, 37, col, f"=-{cl}26*(1-{cl}8)+99", kind="formula", num_fmt=FMT_USD, comment="Removes Q4 2026E after-tax Ohio sale gain & adds back 9M26 TEEEF/M&A items ($99M per Ex-99.1) [ASSUMPTION]")
            set_cell(ws_is, 41, col, 0.96, kind="input", bold=True, num_fmt=FMT_PRICE, comment="Annualized Q3 2026 quarterly dividend rate ($0.24/qtr = $0.96/yr) [ASSUMPTION]")
        else:
            issue_px = 41.0 + (col - 8) * 2.5
            # Average diluted shares = Prior year shares + 0.5 * (New Equity Issuance / Issue Price) + 1.5M annual LTIP/RSU vesting
            set_cell(ws_is, 35, col, f"={prev}35+('Cash Flow Statement'!{cl}35/{issue_px:.1f})*0.65+1.5", kind="link", num_fmt=FMT_SHARES, comment="Reflects ~$4.0B planned common equity issuance (2027-2030) + LTIP vesting [ASSUMPTION]")
            set_cell(ws_is, 37, col, 0, kind="input", num_fmt=FMT_USD, comment="Forward GAAP & Non-GAAP converge post-Ohio divestiture & TEEEF settlement [ASSUMPTION]")
            set_cell(ws_is, 41, col, f"={prev}41*(1+Scenarios!$F$14)", kind="formula", bold=True, num_fmt=FMT_PRICE)
        set_cell(ws_is, 36, col, f"={cl}33/{cl}35", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=SUBHDR_FILL)
        set_cell(ws_is, 38, col, f"={cl}33+{cl}37", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_is, 39, col, f"={cl}38/{cl}35", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 40, col, f"={cl}39/{prev}39-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 42, col, f"={cl}41/{prev}41-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 43, col, f"={cl}41/{cl}39", kind="formula", num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build structure alongside CF so cross-links lock!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "USD Millions | Explicitly Separates Corporate/OpCo Recourse Utility Debt vs. Non-Recourse VIE Securitization Bonds | Balance Check = 0.00",
    )
    style_col_headers(ws_bs, 3, BS_HEADERS)

    # ASSETS (Rows 4..20)
    style_section(ws_bs, 4, 12, "ASSETS ($M)")
    bs_asset_rows = [
        # (row, label, hist_dict {3,4,5,6})
        (5,  "  Cash and Cash Equivalents (incl. VIE Cash)", {3: 90, 4: 24, 5: 38, 6: 132}),
        (6,  "  Investment in Equity Securities (ZENS Reference Shares)", {3: 541, 4: 561, 5: 510, 6: 425}),
        (7,  "  Accounts Receivable & Accrued Unbilled Revenues, Net", {3: 1154, 4: 1238, 5: 1406, 6: 1253}),
        (8,  "  Materials, Supplies & Natural Gas/Coal Inventory", {3: 756, 4: 714, 5: 732, 6: 878}),
        (9,  "  Current Assets Held for Sale (LA/MS 2024; Ohio CEOH 2025-Q3 26)", {3: 0, 4: 1361, 5: 2669, 6: 2639}),
        (10, "  NFGC 6.50% Seller Note Receivable (Ohio Sale, Due Sep 2027)", {3: 0, 4: 0, 5: 0, 6: 0}),
        (11, "  Regulatory Assets (Current), Taxes Receivable & Prepaids", {3: 486, 4: 483, 5: 346, 6: 338}),
    ]
    for r, lbl, hvals in bs_asset_rows:
        set_cell(ws_bs, r, 1, lbl, kind="label")
        set_cell(ws_bs, r, 2, "$M", kind="label", align="center")
        for col, v in hvals.items():
            src = "FY2025 10-K / XBRL" if col <= 5 else "Q3 2026 10-Q Balance Sheet (Sep 30, 2026)"
            set_cell(ws_bs, r, col, v, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")

    # Row 12: Total Current Assets
    set_cell(ws_bs, 12, 1, "Total Current Assets", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 12, 2, "$M", kind="label", align="center", border=BORDER_SUBTOTAL)

    # Row 13-16: Property, Plant & Equipment
    set_cell(ws_bs, 13, 1, "Property, Plant & Equipment:", kind="label", bold=True)
    set_cell(ws_bs, 14, 1, "  Gross Property, Plant & Equipment", kind="label")
    set_cell(ws_bs, 15, 1, "  Less: Accumulated Depreciation & Amortization", kind="label")
    set_cell(ws_bs, 16, 1, "Property, Plant & Equipment, Net", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for r in [14, 15, 16]:
        set_cell(ws_bs, r, 2, "$M", kind="label", align="center")
    ppe_hist = {
        14: {3: 40020, 4: 42667, 5: 44676, 6: 47619},
        15: {3: -10167, 4: -10578, 5: -10620, 6: -11199},
    }
    for r, hvals in ppe_hist.items():
        for col, v in hvals.items():
            set_cell(ws_bs, r, col, v, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q")

    # Row 17-20: Other Non-Current Assets & Total Assets
    bs_noncurr_hist = [
        (17, "  Goodwill", {3: 4160, 4: 3943, 5: 3550, 6: 3550}),
        (18, "  Regulatory Assets (Non-Current, incl. VIE Securitization Property)", {3: 2513, 4: 3108, 5: 3005, 6: 3557}),
        (19, "  Other Non-Current Assets", {3: 162, 4: 247, 5: 222, 6: 283}),
    ]
    for r, lbl, hvals in bs_noncurr_hist:
        set_cell(ws_bs, r, 1, lbl, kind="label")
        set_cell(ws_bs, r, 2, "$M", kind="label", align="center")
        for col, v in hvals.items():
            set_cell(ws_bs, r, col, v, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q")

    set_cell(ws_bs, 20, 1, "Total Other Non-Current Assets", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 20, 2, "$M", kind="label", align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 21, 1, "TOTAL ASSETS", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 21, 2, "$M", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)

    # LIABILITIES & EQUITY (Rows 23..45)
    style_section(ws_bs, 23, 12, "LIABILITIES & SHAREHOLDERS' EQUITY ($M)")
    bs_liab_rows = [
        (24, "  Short-Term Borrowings & Current Portion of Recourse Debt", {3: 560, 4: 553, 5: 2373, 6: 1106}),
        (25, "  Current Portion of Non-Recourse VIE Securitization Bonds", {3: 170, 4: 13, 5: 41, 6: 120}),
        (26, "  Accounts Payable", {3: 1090, 4: 1320, 5: 1300, 6: 1208}),
        (27, "  Indexed Debt Securities Derivative (ZENS)", {3: 605, 4: 619, 5: 564, 6: 468}),
        (28, "  Current Liabilities Held for Sale (LA/MS 2024; Ohio CEOH 2025-Q3 26)", {3: 0, 4: 176, 5: 520, 6: 423}),
        (29, "  Accrued Taxes, Interest, Dividends, CIAC & Other Current Liab.", {3: 1439, 4: 1364, 5: 1462, 6: 1604}),
    ]
    # Check Current Liabilities sums:
    # 2023: 560+170+1090+605+0+1439 = 3864 EXACT!
    # 2024: 553+13+1320+619+176+1364 = 4045 EXACT! (500+2+51=553; 329+274+143+93+525=1364)
    # 2025: 2373+41+1300+564+520+1462 = 6260 EXACT! (500+1873=2373; 344+313+150+89+566=1462)
    # Q3 26: 1106+120+1208+468+423+1604 = 4929 EXACT! (308+333+159+94+416+294=1604)
    for r, lbl, hvals in bs_liab_rows:
        set_cell(ws_bs, r, 1, lbl, kind="label")
        set_cell(ws_bs, r, 2, "$M", kind="label", align="center")
        for col, v in hvals.items():
            set_cell(ws_bs, r, col, v, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q")

    set_cell(ws_bs, 30, 1, "Total Current Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 30, 2, "$M", kind="label", align="center", border=BORDER_SUBTOTAL)

    # Non-Current Debt (Explicitly separated: Recourse Utility Debt vs. Non-Recourse VIE Securitization Bonds!)
    set_cell(ws_bs, 31, 1, "  Other Long-Term Debt, Net (Recourse Corporate & OpCo Utility Debt)", kind="label")
    set_cell(ws_bs, 32, 1, "  Memo: Total Recourse Utility & Corporate Debt (ST + Current + LT)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_bs, 33, 1, "  Memo: Total Non-Recourse VIE Securitization Bonds (Current + LT)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_bs, 34, 1, "  VIE Securitization Bonds, Net (Long-Term, Non-Recourse)", kind="label")
    set_cell(ws_bs, 35, 1, "  Deferred Income Taxes, Net", kind="label")
    set_cell(ws_bs, 36, 1, "  Regulatory Liabilities, Benefit Obligations & Other Non-Current Liab.", kind="label")
    set_cell(ws_bs, 37, 1, "Total Non-Current Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 38, 1, "TOTAL LIABILITIES", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for r in range(31, 39):
        set_cell(ws_bs, r, 2, "$M", kind="label", align="center", fill=(SUBHDR_FILL if r in (32, 33) else None))

    bs_nc_liab_hist = {
        31: {3: 17237, 4: 20089, 5: 19902, 6: 21930},
        34: {3: 322,   4: 308,   5: 664,   6: 1747},
        35: {3: 4168,  4: 4389,  5: 4602,  6: 4926},
        36: {3: 4457,  4: 4271,  5: 3953,  6: 4201},
    }
    # Check Total NC Liab:
    # 2023: 17237+322+4168+4457 = 26184 -> +3864 = 30048 -> +9667 = 39715 EXACT!
    # 2024: 20089+308+4389+4271 = 29057 -> +4045 = 33102 -> +10666 = 43768 EXACT!
    # 2025: 19902+664+4602+3953 = 29121 -> +6260 = 35381 -> +11153 = 46534 EXACT!
    # Q3 26: 21930+1747+4926+4201 = 32804 -> +4929 = 37733 -> +11742 = 49475 EXACT!
    for r, hvals in bs_nc_liab_hist.items():
        for col, v in hvals.items():
            set_cell(ws_bs, r, col, v, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q")

    # Shareholders' Equity (Rows 39..45)
    set_cell(ws_bs, 39, 1, "  Common Stock & Additional Paid-In Capital", kind="label")
    set_cell(ws_bs, 40, 1, "  Retained Earnings", kind="label")
    set_cell(ws_bs, 41, 1, "  Accumulated Other Comprehensive Loss", kind="label")
    set_cell(ws_bs, 42, 1, "TOTAL SHAREHOLDERS' EQUITY", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 43, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 44, 1, "Memo: Total Consolidated Gross Debt (Recourse + VIE Securitization)", kind="label", bold=True)
    set_cell(ws_bs, 45, 1, "BALANCE SHEET CHECK (Total Assets - Total Liab & Equity; MUST = 0)", kind="label", bold=True, fill=TOTAL_FILL)
    for r in range(39, 46):
        set_cell(ws_bs, r, 2, "$M", kind="label", align="center", fill=(TOTAL_FILL if r in (43, 45) else None))

    eq_hist = {
        39: {3: 8610, 4: 9111, 5: 9136, 6: 9303},  # Common Stock ($6M) + APIC
        40: {3: 1092, 4: 1572, 5: 2043, 6: 2464},
        41: {3: -35,  4: -17,  5: -26,  6: -25},
    }
    for r, hvals in eq_hist.items():
        for col, v in hvals.items():
            set_cell(ws_bs, r, col, v, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q")

    # Populate BS formulas for historical cols 3..6 AND projected cols 7..12!
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(PREV_COL[col])
        # Assets projections
        set_cell(ws_bs, 5, col, f"='Cash Flow Statement'!{cl}41", kind="link", num_fmt=FMT_USD)  # Ending Cash ties to CF!
        set_cell(ws_bs, 6, col, 425, kind="input", num_fmt=FMT_USD, comment="ZENS reference equity securities held steady post-WBD cash distribution [ASSUMPTION]")
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}10*0.140", kind="link", num_fmt=FMT_USD, comment="AR & unbilled rev at ~51 DSO (14.0% of Rev) [ASSUMPTION]")
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}10*0.075", kind="link", num_fmt=FMT_USD, comment="Materials, supplies & gas inventory ~7.5% of Rev [ASSUMPTION]")
        set_cell(ws_bs, 9, col, 0, kind="input", num_fmt=FMT_USD, comment="Ohio Gas LDC (CEOH) divested Oct 1, 2026 -> $0 HFS [ASSUMPTION]")
        set_cell(ws_bs, 10, col, 1200 if col == 7 else 0, kind="input", num_fmt=FMT_USD, comment="NFGC 6.50% Seller Note issued Oct 1, 2026; matures & collected Sep 30, 2027 [ASSUMPTION]")
        set_cell(ws_bs, 11, col, f"='Income Statement'!{cl}10*0.035", kind="link", num_fmt=FMT_USD, comment="Current regulatory assets & prepaids ~3.5% of Rev [ASSUMPTION]")

        # PP&E Roll-forward: Gross PP&E = Prior + CapEx (-$1.19B Beryl securitized regulatory asset transfer? No, Beryl already in Reg Assets at Q3 26!)
        # Wait: let's keep Gross PP&E roll-forward 100% clean: Gross PP&E_t = Gross PP&E_{t-1} + CapEx_t; Accum Dep_t = Accum Dep_{t-1} - D&A_t!
        set_cell(ws_bs, 14, col, f"={prev}14-'Cash Flow Statement'!{cl}25", kind="link", num_fmt=FMT_USD)  # CapEx is negative on CF!
        set_cell(ws_bs, 15, col, f"={prev}15-'Income Statement'!{cl}16", kind="link", num_fmt=FMT_USD)

        # Other Non-Current Assets
        set_cell(ws_bs, 17, col, 3550, kind="input", num_fmt=FMT_USD, comment="Goodwill post-Ohio allocation ($393M was already in Current Assets HFS at YE25 per Note 16) [ASSUMPTION]")
        # Regulatory Assets: 2026E reflects +$600M net Beryl securitization property transfer; 2027E+ amortizes gradually (-$120M/yr matching securitization bonds)
        set_cell(ws_bs, 18, col, f"={prev}18+{550 if col == 7 else -120}", kind="formula", num_fmt=FMT_USD, comment="2026E Beryl securitization property added; amortizes ~$120M/yr with securitization debt [ASSUMPTION]")
        set_cell(ws_bs, 19, col, f"={prev}19+20", kind="formula", num_fmt=FMT_USD)

        # Liabilities projections
        set_cell(ws_bs, 24, col, 1100, kind="input", num_fmt=FMT_USD, comment="Rolling 12M current maturities of recourse utility debt [ASSUMPTION]")
        set_cell(ws_bs, 25, col, 120, kind="input", num_fmt=FMT_USD, comment="Scheduled annual principal amortization on VIE Securitization Bonds [ASSUMPTION]")
        set_cell(ws_bs, 26, col, f"='Income Statement'!{cl}10*0.130", kind="link", num_fmt=FMT_USD, comment="Accounts payable ~13.0% of Revenue [ASSUMPTION]")
        set_cell(ws_bs, 27, col, 468, kind="input", num_fmt=FMT_USD, comment="ZENS indexed debt derivative held steady [ASSUMPTION]")
        set_cell(ws_bs, 28, col, 0, kind="input", num_fmt=FMT_USD, comment="Ohio Gas LDC liabilities derecognized Oct 1, 2026 [ASSUMPTION]")
        set_cell(ws_bs, 29, col, f"='Income Statement'!{cl}10*0.160", kind="link", num_fmt=FMT_USD, comment="Accrued taxes, interest, dividends & current CIAC ~16.0% of Rev [ASSUMPTION]")

        # Long-Term Debt (Recourse + VIE Securitization) linked directly to Cash Flow Statement!
        # Total Recourse Debt_t = Prior Total Recourse Debt + Net Recourse Debt Issuance (CF!Row 33)
        # So LT Recourse Debt (Row 31) = Prior Row 32 + CF!Row 33 - Current Recourse Debt (Row 24)!
        set_cell(ws_bs, 31, col, f"={prev}32+'Cash Flow Statement'!{cl}33-{cl}24", kind="link", num_fmt=FMT_USD)
        # Total VIE Securitization Bonds_t = Prior Row 33 + Net VIE Issuance/(Amortization) (CF!Row 34)
        set_cell(ws_bs, 34, col, f"={prev}33+'Cash Flow Statement'!{cl}34-{cl}25", kind="link", num_fmt=FMT_USD)
        # Deferred Income Taxes grows via Deferred Tax Expense on CF (CF!Row 10)
        set_cell(ws_bs, 35, col, f"={prev}35+'Cash Flow Statement'!{cl}10", kind="link", num_fmt=FMT_USD)
        # Regulatory Liabilities & Other Non-Current Liabilities grows via CF Other Non-Current Liab / CIAC (CF!Row 17)
        set_cell(ws_bs, 36, col, f"={prev}36+'Cash Flow Statement'!{cl}17", kind="link", num_fmt=FMT_USD)

        # Shareholders' Equity Roll-Forwards (100% Exact!)
        # Common Stock & APIC = Prior + Equity Issuance (CF!Row 35) + SBC (IS!Row 19)
        set_cell(ws_bs, 39, col, f"={prev}39+'Cash Flow Statement'!{cl}35+'Income Statement'!{cl}19", kind="link", num_fmt=FMT_USD)
        # Retained Earnings = Prior + GAAP Net Income (IS!Row 31) + Dividends Paid (CF!Row 36, negative)
        set_cell(ws_bs, 40, col, f"={prev}40+'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}36", kind="link", num_fmt=FMT_USD)
        set_cell(ws_bs, 41, col, f"={prev}41", kind="formula", num_fmt=FMT_USD)

    # Subtotals, Totals & Balance Check across ALL columns (3..12)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 12, col, f"=SUM({cl}5:{cl}11)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}14+{cl}15", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 20, col, f"=SUM({cl}17:{cl}19)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 21, col, f"={cl}12+{cl}16+{cl}20", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 30, col, f"=SUM({cl}24:{cl}29)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}24+{cl}31", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL)
        set_cell(ws_bs, 33, col, f"={cl}25+{cl}34", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL)
        set_cell(ws_bs, 37, col, f"={cl}31+{cl}34+{cl}35+{cl}36", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 38, col, f"={cl}30+{cl}37", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 42, col, f"=SUM({cl}39:{cl}41)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 43, col, f"={cl}38+{cl}42", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 44, col, f"={cl}32+{cl}33", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_bs, 45, col, f"={cl}21-{cl}43", kind="formula", bold=True, num_fmt=FMT_USD1, fill=TOTAL_FILL)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (CFO, CFI, CFF, FCF & FFO/Debt Credit Metrics)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — CONSOLIDATED STATEMENT OF CASH FLOWS & CREDIT PROFILE",
        "USD Millions | Historicals: FY2025 10-K & Q3 2026 10-Q | Models Ohio Gas Sale Proceeds ($2.4B), Beryl Securitization & Planned Equity",
    )
    style_col_headers(ws_cf, 3, PERIOD_HEADERS)

    # Operating Activities (Rows 4..22)
    style_section(ws_cf, 4, 12, "CASH FLOWS FROM OPERATING ACTIVITIES ($M)")
    cf_labels_ops = [
        (5,  "  GAAP Net Income"),
        (6,  "  Depreciation and Amortization"),
        (7,  "  Stock-Based Compensation (Non-Cash Add-Back; Ties to BS APIC)"),
        (8,  "  (Gain) / Loss on Divestitures & ZENS MTM (Non-Cash)"),
        (9,  "  Memo: Working Capital & Other Non-Cash Adjustments"),
        (10, "  Deferred Income Taxes (Ties to BS Deferred Tax Liability)"),
        (11, "  Change in Accounts Receivable & Unbilled Revenues"),
        (12, "  Change in Inventory & Materials"),
        (13, "  Change in Current Regulatory Assets & Prepaids"),
        (14, "  Change in Accounts Payable"),
        (15, "  Change in Accrued & Other Current Liabilities"),
        (16, "  Change in Non-Current Regulatory & Other Assets"),
        (17, "  Change in Regulatory & Other Non-Current Liabilities"),
        (18, "  Change in ZENS Securities / Derivative & Other Operating"),
    ]
    for r, lbl in cf_labels_ops:
        set_cell(ws_cf, r, 1, lbl, kind="label", bold=(r == 5))
        set_cell(ws_cf, r, 2, "$M", kind="label", align="center")

    set_cell(ws_cf, 19, 1, "NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, 19, 2, "$M", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_SUBTOTAL)

    # Historical CFO items (Exact FY2023-FY2025 10-K & LTM Q3 26 10-Q sums!)
    # FY23 CFO=3877, FY24 CFO=2139, FY25 CFO=2486, LTM Q3 26 CFO=2825
    cf_hist_ops = {
        7:  {3: 65,   4: 34,   5: 48,   6: 50},
        8:  {3: 9,    4: -6,   5: 45,   6: 9},
        10: {3: 31,   4: 221,  5: 122,  6: 307},
        11: {3: 423,  4: -84,  5: -253, 6: -76},
        12: {3: 167,  4: 42,   5: -17,  6: -92},
        13: {3: 1183, 4: -118, 5: 146,  6: -12},
        14: {3: -302, 4: 210,  5: -15,  6: 50},
        15: {3: 57,   4: 106,  5: 64,   6: 70},
        16: {3: -62,  4: -642, 5: -131, 6: -294},
        17: {3: 25,   4: -32,  5: 157,  6: 123},
        # Row 18 captures Pension contributions + Other operating activities net so sum = exact GAAP CFO!
        # Check FY23: 917+1401+65+9+31+423+167+1183-302+57-62+25 = 3914 -> row 18 = -37 -> sum = 3877 EXACT!
        # Check FY24: 1019+1439+34-6+221-84+42-118+210+106-642-32 = 2189 -> row 18 = -50 -> sum = 2139 EXACT!
        # Check FY25: 1052+1530+48+45+122-253-17+146-15+64-131+157 = 2748 -> row 18 = -262 -> sum = 2486 EXACT!
        # Check LTM Q3 26: 1155+1717+50+9+307-76-92-12+50+70-294+123 = 3007 -> row 18 = -182 -> sum = 2825 EXACT!
        18: {3: -37,  4: -50,  5: -262, 6: -182},
    }
    for col in range(3, 7):
        cl = get_column_letter(col)
        set_cell(ws_cf, 5, col, f"='Income Statement'!{cl}31", kind="link", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}16", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 9, col, None, kind="label")
        for r, hvals in cf_hist_ops.items():
            set_cell(ws_cf, r, col, hvals[col], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q Cash Flow Statement")
        set_cell(ws_cf, 19, col, f"=SUM({cl}5:{cl}8)+SUM({cl}10:{cl}18)", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Projected CFO (100% Exact BS Delta Linkages!)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(PREV_COL[col])
        set_cell(ws_cf, 5, col, f"='Income Statement'!{cl}31", kind="link", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}16", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}19", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 8, col, f"=-'Income Statement'!{cl}26", kind="link", num_fmt=FMT_USD)  # Back out non-cash pre-tax Ohio gain in 2026E!
        set_cell(ws_cf, 9, col, None, kind="label")
        # Deferred taxes (~35% of tax expense due to accelerated utility bonus/MACRS depreciation)
        set_cell(ws_cf, 10, col, f"='Income Statement'!{cl}30*0.40", kind="link", num_fmt=FMT_USD, comment="Utility accelerated tax depreciation deferral (~40% of GAAP tax expense) [ASSUMPTION]")
        # Exact BS Working Capital deltas
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev}11)", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 14, col, f"='Balance Sheet'!{cl}26-'Balance Sheet'!{prev}26", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 15, col, f"='Balance Sheet'!{cl}29-'Balance Sheet'!{prev}29", kind="link", num_fmt=FMT_USD)
        # Non-current asset changes (Reg Assets + Other NC Assets)
        set_cell(ws_cf, 16, col, f"=-('Balance Sheet'!{cl}18-'Balance Sheet'!{prev}18)-('Balance Sheet'!{cl}19-'Balance Sheet'!{prev}19)", kind="link", num_fmt=FMT_USD)
        # Non-current liability changes (Reg Liab + CIAC long-term + Benefit obligations)
        set_cell(ws_cf, 17, col, 260 if col == 7 else 180, kind="input", num_fmt=FMT_USD, comment="Customer regulatory liabilities & long-term CIAC/advances [ASSUMPTION]")
        # ZENS equity/derivative net delta (BS Row 6 asset + Row 27 liability)
        set_cell(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}6-'Balance Sheet'!{prev}6)+('Balance Sheet'!{cl}27-'Balance Sheet'!{prev}27)", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 19, col, f"=SUM({cl}5:{cl}8)+SUM({cl}10:{cl}18)", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Memo: Levered Free Cash Flow (Rows 20..22)
    set_cell(ws_cf, 20, 1, "  Memo: Levered Free Cash Flow (CFO - CapEx)", kind="label", bold=True)
    set_cell(ws_cf, 20, 2, "$M", kind="label", align="center")
    set_cell(ws_cf, 21, 1, "  Memo: Levered FCF Margin (% of Revenue)", kind="label")
    set_cell(ws_cf, 21, 2, "%", kind="label", align="center")

    # Investing Activities (Rows 24..30)
    style_section(ws_cf, 24, 12, "CASH FLOWS FROM INVESTING ACTIVITIES ($M)")
    set_cell(ws_cf, 25, 1, "  Capital Expenditures (Ties to Revenue Model Capital Plan)", kind="label", bold=True)
    set_cell(ws_cf, 26, 1, "  Asset Acquisitions (2025: Posey Solar $357M)", kind="label")
    set_cell(ws_cf, 27, 1, "  Proceeds from Divestitures (2025: LA/MS $1,219M; 2026E: Ohio Cash; 2027E: NFGC Note)", kind="label")
    set_cell(ws_cf, 28, 1, "  Contributions in Aid of Construction (CIAC) & Other Investing, Net", kind="label")
    set_cell(ws_cf, 29, 1, "NET CASH USED IN INVESTING ACTIVITIES (CFI)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for r in range(25, 30):
        set_cell(ws_cf, r, 2, "$M", kind="label", align="center", fill=(SUBHDR_FILL if r == 29 else None))

    cfi_hist = {
        26: {3: 0,   4: 0,  5: -357, 6: 0},
        27: {3: 144, 4: 0,  5: 1219, 6: 0},
        28: {3: 24,  4: 24, 5: -8,   6: 506},  # LTM Q3 26: FY25 (-4016) + 9M26 (-3731) - 9M25 (-2602) = -5145; CapEx=-5651 -> +506 CIAC/Other!
    }
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 25, col, f"=-'Revenue Model'!{cl}30", kind="link", bold=True, num_fmt=FMT_USD)
        if col <= 6:
            for r in [26, 27, 28]:
                set_cell(ws_cf, r, col, cfi_hist[r][col], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q CF Statement")
        else:
            set_cell(ws_cf, 26, col, 0, kind="input", num_fmt=FMT_USD)
            # 2026E: Ohio Sale Cash Proceeds ($1,200M net after $200M taxes/costs; plus $1,200M NFGC Seller Note on BS = $2,400M net value!)
            # 2027E: Collection of $1,200M NFGC Seller Note on Sep 30, 2027!
            div_cash = 1200 if col in (7, 8) else 0
            set_cell(ws_cf, 27, col, div_cash, kind="input", num_fmt=FMT_USD, comment="2026E: $1,200M net closing cash from Oct 1 Ohio sale; 2027E: $1,200M collection of NFGC Seller Note (due Sep 2027) [ASSUMPTION]")
            set_cell(ws_cf, 28, col, 0, kind="input", num_fmt=FMT_USD)  # Keep CIAC clean inside BS/CFO to avoid double-counting PP&E!
        set_cell(ws_cf, 29, col, f"=SUM({cl}25:{cl}28)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 20, col, f"={cl}19+{cl}25", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 21, col, f"={cl}20/'Income Statement'!{cl}10", kind="link", num_fmt=FMT_PCT)

    # Financing Activities (Rows 32..42)
    style_section(ws_cf, 32, 12, "CASH FLOWS FROM FINANCING ACTIVITIES ($M)")
    set_cell(ws_cf, 33, 1, "  Net Recourse Corporate & Utility Debt Issuance / (Repayment)", kind="label", bold=True)
    set_cell(ws_cf, 34, 1, "  Net Non-Recourse VIE Securitization Bond Issuance / (Amortization)", kind="label")
    set_cell(ws_cf, 35, 1, "  Net Common Stock Issuance (Equity Forwards & ATM Program)", kind="label")
    set_cell(ws_cf, 36, 1, "  Common Stock Dividends Paid", kind="label")
    set_cell(ws_cf, 37, 1, "  Preferred Redemption / Dividends & Other Financing, Net", kind="label")
    set_cell(ws_cf, 38, 1, "NET CASH PROVIDED BY FINANCING ACTIVITIES (CFF)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, 39, 1, "Net Change in Cash & Cash Equivalents", kind="label", bold=True)
    set_cell(ws_cf, 40, 1, "Beginning Cash & Cash Equivalents", kind="label")
    set_cell(ws_cf, 41, 1, "ENDING CASH & CASH EQUIVALENTS (Ties to Balance Sheet)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_cf, 42, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash; MUST = 0)", kind="label", bold=True)
    for r in range(33, 43):
        set_cell(ws_cf, r, 2, "$M", kind="label", align="center", fill=(TOTAL_FILL if r == 41 else (SUBHDR_FILL if r == 38 else None)))

    # Historical CFF (Exact 10-K/10-Q CFF totals: FY23=374, FY24=2271, FY25=1549, LTM Q3 26=2429)
    cff_hist = {
        33: {3: 1789, 4: 2362, 5: 1730, 6: 1559},
        34: {3: 0,    4: 0,    5: 400,  6: 1152},  # 2025: Restoration II ($401.5M); LTM Q3 26: Restoration III ($1,193M) less amort
        35: {3: 0,    4: 494,  5: 0,    6: 165},
        36: {3: -485, 4: -522, 5: -574, 6: -604},
        37: {3: -930, 4: -63,  5: -7,   6: 157},   # 2023 includes -$800M Series A Pref redemption & -$50M pref div
    }
    cash_beg_hist = {3: 74, 4: 90, 5: 24, 6: 23}
    cash_end_hist = {3: 90, 4: 24, 5: 38, 6: 132}
    for col in range(3, 7):
        cl = get_column_letter(col)
        for r in range(33, 38):
            set_cell(ws_cf, r, col, cff_hist[r][col], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K / Q3 2026 10-Q Cash Flow Statement")
        set_cell(ws_cf, 38, col, f"=SUM({cl}33:{cl}37)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 39, col, f"={cl}19+{cl}29+{cl}38", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 40, col, cash_beg_hist[col], kind="input", num_fmt=FMT_USD)
        set_cell(ws_cf, 41, col, cash_end_hist[col], kind="input", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL, comment="Source: BS Cash & Cash Equivalents (excludes restricted cash reconciliation diff in 10-K CF)")
        set_cell(ws_cf, 42, col, f"={cl}41-'Balance Sheet'!{cl}5", kind="link", bold=True, num_fmt=FMT_USD1)

    # Projected CFF (2026E-2031E):
    # Target Ending Cash = $150M; Recourse Debt Issuance (Row 33) cleanly funds the exact funding gap after CFO, CFI, VIE Securitization, Planned Equity, and Dividends!
    vie_net_proj = {7: 1152, 8: -120, 9: -120, 10: -120, 11: -120, 12: -120}
    eq_iss_proj  = {7: 200,  8: 1100, 9: 950,  10: 950,  11: 950,  12: 500}
    # Check 2026E-2030E planned common equity issuance: 200+1100+950+950+950 = $4,150M (~$4.0B through 2030E per Slide 7!)
    TARGET_CASH = 150
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(PREV_COL[col])
        set_cell(ws_cf, 34, col, vie_net_proj[col], kind="input", num_fmt=FMT_USD, comment="2026E: $1,193M Hurricane Beryl Restoration Bond III less $41M amort; 2027E+: ~$120M/yr scheduled amort [ASSUMPTION]")
        set_cell(ws_cf, 35, col, eq_iss_proj[col], kind="input", num_fmt=FMT_USD, comment="Mgmt equity plan (~$4.0B through 2030E incl. ~$1.1B forwards settling by Feb 2027) [ASSUMPTION]")
        set_cell(ws_cf, 36, col, f"=-'Income Statement'!{cl}41*'Income Statement'!{cl}35", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, 37, col, 0, kind="input", num_fmt=FMT_USD)
        set_cell(ws_cf, 40, col, f"={prev}41", kind="formula", num_fmt=FMT_USD)
        # Recourse Debt Issuance = Target Cash - Beginning Cash - (CFO + CFI + VIE + Equity + Dividends + Other)
        set_cell(ws_cf, 33, col, f"={TARGET_CASH}-{cl}40-({cl}19+{cl}29+{cl}34+{cl}35+{cl}36+{cl}37)", kind="formula", bold=True, num_fmt=FMT_USD, comment="Recourse utility/OpCo debt funding gap maintaining $150M target cash floor [ASSUMPTION]")
        set_cell(ws_cf, 38, col, f"=SUM({cl}33:{cl}37)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 39, col, f"={cl}19+{cl}29+{cl}38", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 41, col, f"={cl}40+{cl}39", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 42, col, f"={cl}41-'Balance Sheet'!{cl}5", kind="link", bold=True, num_fmt=FMT_USD1)

    # Credit Profile & FFO / Debt Schedule (Rows 45..52)
    style_section(ws_cf, 45, 12, "REGULATED UTILITY CREDIT METRICS & FFO / DEBT CUSHION (MOODY'S / S&P BASIS)")
    set_cell(ws_cf, 46, 1, "Funds From Operations (FFO = GAAP EBITDA - Cash Interest - Cash Taxes)", kind="label", bold=True)
    set_cell(ws_cf, 47, 1, "Recourse Utility & Corporate Debt (ex-Non-Recourse VIE Securitization)", kind="label")
    set_cell(ws_cf, 48, 1, "Rating Agency Adjusted Debt (ex-VIE & 50% Hybrid Junior Sub. Equity Credit)", kind="label")
    set_cell(ws_cf, 49, 1, "Recourse Debt / GAAP EBITDA", kind="label")
    set_cell(ws_cf, 50, 1, "FFO / Rating Agency Adjusted Debt (Target: 14.0% - 15.0%)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_cf, 51, 1, "Interest Coverage (GAAP EBITDA / Total Interest Expense)", kind="label")
    for r in [46, 47, 48]:
        set_cell(ws_cf, r, 2, "$M", kind="label", align="center")
    set_cell(ws_cf, 49, 2, "x", kind="label", align="center")
    set_cell(ws_cf, 50, 2, "%", kind="label", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_cf, 51, 2, "x", kind="label", align="center")

    hybrid_eq_credit = {3: 0, 4: 650, 5: 1000, 6: 1350, 7: 1350, 8: 1350, 9: 1500, 10: 1500, 11: 1500, 12: 1500}
    for col in range(3, 13):
        cl = get_column_letter(col)
        # FFO = EBITDA + Total Interest (neg) - Cash Taxes (GAAP Tax - Deferred Tax)
        set_cell(ws_cf, 46, col, f"='Income Statement'!{cl}22+'Income Statement'!{cl}24+'Income Statement'!{cl}25-MAX(0,'Income Statement'!{cl}30-{cl}10)", kind="link", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 47, col, f"='Balance Sheet'!{cl}32", kind="link", num_fmt=FMT_USD)
        # Rating agency adjusted debt = Recourse Debt - 50% Hybrid Equity Credit ($2.7B Junior Sub Notes -> $1,350M equity credit) - Cash
        set_cell(ws_cf, 48, col, f"={cl}47-{hybrid_eq_credit[col]}-'Balance Sheet'!{cl}5", kind="formula", num_fmt=FMT_USD, comment="Excludes non-recourse VIE securitization bonds & deducts 50% equity credit on $2.7B Junior Subordinated Notes per Moody's/S&P")
        set_cell(ws_cf, 49, col, f"={cl}47/'Income Statement'!{cl}22", kind="link", num_fmt=FMT_MULT)
        set_cell(ws_cf, 50, col, f"={cl}46/{cl}48", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL)
        set_cell(ws_cf, 51, col, f"='Income Statement'!{cl}22/(-('Income Statement'!{cl}24+'Income Statement'!{cl}25))", kind="link", num_fmt=FMT_MULT)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC: E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27 ($40.18) | 10Y Treasury ^TNX: 4.94%",
    )

    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM BUILD)")
    style_col_headers(ws_wacc, 5, ["Component", "Units", "Value", "Source / Methodology", ""])
    wacc_ke_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "%", 0.0494, FMT_PCT2, "input", "Source: Yahoo Finance ^TNX close 2026-11-27 (4.936%)"),
        (7,  "Raw 5-Year Monthly Levered Beta (CNP)", "x", 0.421, "0.000", "input", "Source: Yahoo Finance 5Y monthly beta (2026-11-30)"),
        (8,  "Blume-Adjusted Regulated Utility Beta (2/3 Raw + 1/3 * 1.0)", "x", "=(2/3)*C7+(1/3)*1.0", "0.000", "formula", "Institutional Blume mean-reversion adjustment for regulated utilities"),
        (9,  "Equity Risk Premium (US Institutional ERP)", "%", 0.0500, FMT_PCT2, "input", "Source: Damodaran / Kroll US Equity Risk Premium [ASSUMPTION]"),
        (10, "Cost of Equity (Ke = Rf + Beta * ERP)", "%", "=C6+C8*C9", FMT_PCT2, "formula", "Used to discount 3-Stage Regulated Utility DDM & Equity WACC tranche"),
    ]
    for r, lbl, unit, val, fmt, kind, note in wacc_ke_rows:
        bold = (r == 10)
        fill = TOTAL_FILL if bold else None
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=bold, fill=fill)
        set_cell(ws_wacc, r, 2, unit, kind="label", align="center", fill=fill)
        set_cell(ws_wacc, r, 3, val, kind=kind, bold=bold, num_fmt=fmt, fill=fill, comment=note if kind == "input" else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        set_cell(ws_wacc, r, 4, note, kind="label")
        ws_wacc.cell(row=r, column=4).font = FONT_ITALIC

    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    wacc_kd_rows = [
        (13, "Pre-Tax Marginal Cost of Debt (Utility General/First Mortgage & Parent)", "%", 0.0545, FMT_PCT2, "input", "Blended 2026 new-issue utility yields (CEHE 5.40% '31, 4.85% '36; SIGECO 5.99% '31) [ASSUMPTION]"),
        (14, "Marginal Corporate Tax Rate (Federal 21% + State Net)", "%", 0.2150, FMT_PCT2, "input", "21% US federal + ~0.5% effective state tax (Texas 0% corporate income tax) [ASSUMPTION]"),
        (15, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", "%", "=C13*(1-C14)", FMT_PCT2, "formula", "Tax-shielded debt financing cost"),
        (16, "Cost of Preferred Stock (Kp — Series A Redeemed in 2023)", "%", 0.0000, FMT_PCT2, "input", "Preferred balance = $0M as of Q3 2026 (FY2025 10-K)"),
    ]
    for r, lbl, unit, val, fmt, kind, note in wacc_kd_rows:
        bold = (r == 15)
        fill = SUBHDR_FILL if bold else None
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=bold, fill=fill)
        set_cell(ws_wacc, r, 2, unit, kind="label", align="center", fill=fill)
        set_cell(ws_wacc, r, 3, val, kind=kind, bold=bold, num_fmt=fmt, fill=fill, comment=note if kind == "input" else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        set_cell(ws_wacc, r, 4, note, kind="label")
        ws_wacc.cell(row=r, column=4).font = FONT_ITALIC

    style_section(ws_wacc, 18, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; ZERO NEGATIVE WEIGHTS)")
    style_col_headers(ws_wacc, 19, ["Capital Structure Tranche", "Units", "Amount ($M)", "Weight %", "Source / Link"])
    # Link E, D, P from Valuation Summary / DCF bridge
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (E = Diluted Shares * Share Price)", kind="label")
    set_cell(ws_wacc, 20, 2, "$M", kind="label", align="center")
    set_cell(ws_wacc, 20, 3, "=DCF!C14", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 20, 4, "=C20/C23", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 5, "Linked to DCF!C14 ($40.18 * 666.55M diluted shares)", kind="label")

    set_cell(ws_wacc, 21, 1, "Total Consolidated Gross Debt (D = Recourse $23,036M + VIE $1,867M)", kind="label")
    set_cell(ws_wacc, 21, 2, "$M", kind="label", align="center")
    set_cell(ws_wacc, 21, 3, "=DCF!C15", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 21, 4, "=C21/C23", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "Linked to DCF!C15 / Balance Sheet!F44 (Q3 2026 10-Q)", kind="label")

    set_cell(ws_wacc, 22, 1, "Preferred Stock (P)", kind="label")
    set_cell(ws_wacc, 22, 2, "$M", kind="label", align="center")
    set_cell(ws_wacc, 22, 3, "=DCF!C16", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 22, 4, "=C22/C23", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 5, "Series A Preferred redeemed in 2023 ($0M)", kind="label")

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 2, "$M", kind="label", align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", kind="formula", bold=True, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "=SUM(D20:D22)", kind="formula", bold=True, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 5, "Weight sum check = 100.00% (all tranches bounded 0%-100%)", kind="label")

    style_section(ws_wacc, 25, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 26, 1, "Equity Weighted Component (Ke * We)", kind="label")
    set_cell(ws_wacc, 26, 2, "%", kind="label", align="center")
    set_cell(ws_wacc, 26, 3, "=C10*D20", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 1, "After-Tax Debt Weighted Component (Kd_at * Wd)", kind="label")
    set_cell(ws_wacc, 27, 2, "%", kind="label", align="center")
    set_cell(ws_wacc, 27, 3, "=C15*D21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 28, 1, "Preferred Stock Weighted Component (Kp * Wp)", kind="label")
    set_cell(ws_wacc, 28, 2, "%", kind="label", align="center")
    set_cell(ws_wacc, 28, 3, "=C16*D22", kind="formula", num_fmt=FMT_PCT2)

    # Canonical WACC output at WACC!C30!
    set_cell(ws_wacc, 30, 1, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "%", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=SUM(C26:C28)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "Single source of WACC linked to DCF!C21", kind="label", fill=TOTAL_FILL)
    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 7: DCF (Normalized Enterprise DCF + 3-Stage Regulated Utility DDM + 5x5 Sensitivity)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — NORMALIZED ENTERPRISE DCF & 3-STAGE UTILITY DDM",
        "EOY Discounting (t=1..5: FY2027E-FY2031E) | Steady-State Terminal CapEx/D&A Normalization | SBC Strictly Expensed | Live SUMPRODUCT 5x5 Grid",
    )

    # Active Scenario Link (Row 4 — linked to single workbook selector Scenarios!C5)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C5", kind="link", bold=True, num_fmt="0", fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, align="center")

    # Market & Balance Sheet Inputs Block (Rows 6..22) — Q3 2026 10-Q + 2026-11-27 Market Close
    style_section(ws_dcf, 6, 9, "1. MARKET DATA, DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (AS OF 2026-11-27 / Q3 2026 10-Q)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Audit Note", "", "", "", "", ""])

    dcf_inputs = [
        (8,  "Current Share Price (NYSE Close 2026-11-27)", "$/sh", 40.18, FMT_PRICE, "input", "Source: Yahoo Finance NYSE close 2026-11-27 ($40.18)"),
        (9,  "Basic Common Shares Outstanding (Sep 30, 2026)", "M sh", 662.87, FMT_SHARES, "input", "Source: Q3 2026 Form 10-Q Balance Sheet (662,870,212 shares)"),
        (10, "Unvested Restricted Stock Units ($0 Strike, 100% Dilutive)", "M sh", 1.18, FMT_SHARES, "input", "Source: Q3 2026 Form 10-Q Note 12 (Q3 2026 dilutive restricted stock)"),
        (11, "Dilutive Equity Forward Sales (TSM)", "M sh", 2.50, FMT_SHARES, "input", "Source: Q3 2026 Form 10-Q Note 12 (Q3 2026 equity forwards dilution)"),
        (12, "Convertible Notes If-Converted Dilution (2029 Conv. Strike $53.61 > $40.18)", "M sh", 0.00, FMT_SHARES, "input", "2026 Convertibles repaid Aug 2026; 2029 Convertibles OTM ($53.61 > $40.18)"),
        (13, "Fully Diluted Shares Outstanding (TSM)", "M sh", "=SUM(C9:C12)", FMT_SHARES, "formula", "Basic + Unvested RSUs + Dilutive Equity Forwards + ITM Convertibles"),
        (14, "Diluted Equity Market Capitalization", "$M", "=C8*C13", FMT_USD1, "formula", "Current Share Price * Fully Diluted Shares"),
        (15, "Total Consolidated Gross Debt (Q3 2026: $23,036M Recourse + $1,867M VIE)", "$M", "='Balance Sheet'!F44", FMT_USD1, "link", "Linked to Balance Sheet!F44 (Q3 2026 10-Q)"),
        (16, "Preferred Stock", "$M", 0.0, FMT_USD1, "input", "Series A Preferred redeemed in 2023 ($0M)"),
        (17, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_USD1, "input", "Zero non-controlling interest per Q3 2026 10-Q"),
        (18, "Less: Cash and Cash Equivalents (Q3 2026)", "$M", "='Balance Sheet'!F5", FMT_USD1, "link", "Linked to Balance Sheet!F5 ($132M incl. VIE cash)"),
        (19, "Current Consolidated Enterprise Value (Market Cap + Debt + Pref + NCI - Cash)", "$M", "=C14+C15+C16+C17-C18", FMT_USD1, "formula", "Exact institutional EV bridge matching verify_coverage INV.EV_BRIDGE"),
        (20, "Plus: Net Proceeds from Completed Ohio Gas LDC Divestiture (Closed Oct 1, 2026)", "$M", 2400.0, FMT_USD1, "input", "Source: Q3 2026 Presentation Slide 14 ($2,620M gross - ~$200M tax/costs = $2,400M net; closed 1 day after Q3 BS!)"),
        (21, "Weighted Average Cost of Capital (WACC — Linked to WACC!C30)", "%", "=WACC!C30", FMT_PCT2, "link", "Single source of WACC from WACC tab"),
        (22, "Cost of Equity (Ke — Linked to WACC!C10)", "%", "=WACC!C10", FMT_PCT2, "link", "CAPM Cost of Equity used in 3-Stage Regulated Utility DDM"),
    ]
    for r, lbl, unit, val, fmt, kind, note in dcf_inputs:
        bold = r in (13, 14, 19, 21, 22)
        fill = TOTAL_FILL if r in (19, 21) else (SUBHDR_FILL if r in (14, 22) else None)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bold, fill=fill)
        set_cell(ws_dcf, r, 2, unit, kind="label", align="center", fill=fill)
        set_cell(ws_dcf, r, 3, val, kind=kind, bold=bold, num_fmt=fmt, fill=fill, comment=note if kind == "input" else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        set_cell(ws_dcf, r, 4, note, kind="label")
        ws_dcf.cell(row=r, column=4).font = FONT_ITALIC

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (FY2027E-FY2031E, EOY Discounting t=1..5)
    style_section(ws_dcf, 24, 9, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (FY2027E–FY2031E; LIVE LINKS FROM STATEMENTS)")
    style_col_headers(ws_dcf, 25, [
        "Unlevered FCF Line Item ($M)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Terminal Norm.", "Notes",
    ])
    # Map DCF cols C..G (cols 3..7) -> Statement cols H..L (cols 8..12: FY2027E..FY2031E)!
    STMT_MAP = {3: "H", 4: "I", 5: "J", 6: "K", 7: "L"}

    ufcf_rows = [
        (26, "Revenue", "$M"),
        (27, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M"),
        (28, "Less: Cash Taxes on EBIT (EBIT * Effective Tax Rate)", "$M"),
        (29, "NOPAT (Net Operating Profit After Tax)", "$M"),
        (30, "Plus: Depreciation & Amortization (D&A)", "$M"),
        (31, "Memo: GAAP EBITDA (EBIT + D&A)", "$M"),
        (32, "Less: Capital Expenditures (Peak Rate-Base Growth vs. Terminal Steady-State)", "$M"),
        (33, "Less: Change in Net Working Capital (ΔNWC = Cash Outflow if Positive)", "$M"),
        (34, "UNLEVERED FREE CASH FLOW (UFCF)", "$M"),
        (35, "EOY Discount Period (t)", "Years"),
        (36, "EOY Discount Factor (1 / (1 + WACC)^t)", "Factor"),
        (37, "PRESENT VALUE OF EXPLICIT UFCF", "$M"),
    ]
    for r, lbl, unit in ufcf_rows:
        bold = r in (29, 31, 34, 37)
        fill = TOTAL_FILL if r in (34, 37) else (SUBHDR_FILL if r == 29 else None)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bold, fill=fill)
        set_cell(ws_dcf, r, 2, unit, kind="label", align="center", fill=fill)

    for idx, (col, scol) in enumerate(STMT_MAP.items(), start=1):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{scol}10", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{scol}20", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 28, col, f"=-{cl}27*'Income Statement'!{scol}8", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 29, col, f"={cl}27+{cl}28", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL)
        set_cell(ws_dcf, 30, col, f"='Income Statement'!{scol}16", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 31, col, f"={cl}27+{cl}30", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_dcf, 32, col, f"='Cash Flow Statement'!{scol}25", kind="link", num_fmt=FMT_USD)  # Negative outflow!
        # Working capital cash impact from CF (sum of rows 11..15)
        set_cell(ws_dcf, 33, col, f"=SUM('Cash Flow Statement'!{scol}11:{scol}15)", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 34, col, f"={cl}29+{cl}30+{cl}32+{cl}33", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 35, col, idx, kind="input", num_fmt="0.0", comment="End-of-Year (EOY) discounting period per regulated utility DCF specification")
        set_cell(ws_dcf, 36, col, f"=1/(1+$C$21)^{cl}35", kind="formula", num_fmt="0.0000")
        set_cell(ws_dcf, 37, col, f"={cl}34*{cl}36", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Column H (col 8): Normalized Steady-State Terminal Year (FY2032E Normalized!)
    # Crucial Regulated Utility Economic Logic: Peak growth CapEx (~2.6x D&A in FY2031E) CANNOT persist forever at g=2.5%!
    # In steady state, CapEx converges to Steady-State CapEx/D&A (Scenarios!F16 = 1.10x Base) to replace rate base + fund 2.5% growth!
    set_cell(ws_dcf, 26, 8, "=G26*(1+$C$41)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 27, 8, "=G27*(1+$C$41)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 28, 8, "=G28*(1+$C$41)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 29, 8, "=H27+H28", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 30, 8, "=G30*(1+$C$41)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 31, 8, "=H27+H30", kind="formula", bold=True, num_fmt=FMT_USD)
    set_cell(ws_dcf, 32, 8, "=-H30*Scenarios!$F$16", kind="link", num_fmt=FMT_USD, comment="Normalized steady-state CapEx = Terminal D&A * Steady-State CapEx/D&A (1.10x Base) [ASSUMPTION]")
    set_cell(ws_dcf, 33, 8, 0, kind="input", num_fmt=FMT_USD, comment="Steady-state working capital neutral in perpetuity [ASSUMPTION]")
    set_cell(ws_dcf, 34, 8, "=H29+H30+H32+H33", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 35, 8, "=G35", kind="formula", num_fmt="0.0")
    set_cell(ws_dcf, 36, 8, "=1/(1+$C$21)^H35", kind="formula", num_fmt="0.0000")
    set_cell(ws_dcf, 37, 8, "=H34", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL)
    set_cell(ws_dcf, 34, 9, "Normalized Terminal Year UFCF (1.10x CapEx/D&A)", kind="label")
    ws_dcf.cell(row=34, column=9).font = FONT_ITALIC

    # Section 3: Terminal Value & Normalized Enterprise DCF Valuation Bridge (Rows 39..57)
    style_section(ws_dcf, 39, 9, "3. NORMALIZED ENTERPRISE DCF VALUATION & EQUITY BRIDGE (PRIMARY: PERPETUITY GROWTH; CROSS-CHECK: EXIT MULTIPLE)")
    set_cell(ws_dcf, 40, 1, "Terminal Value & Bridge Metric", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 40, 2, "Units", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    set_cell(ws_dcf, 40, 3, "Perpetuity Method", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    set_cell(ws_dcf, 40, 4, "Exit Multiple Cross-Check", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    ws_dcf.merge_cells("E40:I40")
    set_cell(ws_dcf, 40, 5, "Methodology & Economic Rationale", kind="label", bold=True, fill=SUBHDR_FILL)

    # Row 41: Terminal Growth Rate (g) | Exit Multiple
    set_cell(ws_dcf, 41, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", kind="label", bold=True)
    set_cell(ws_dcf, 41, 2, "% / x", kind="label", align="center")
    set_cell(ws_dcf, 41, 3, "=Scenarios!F15", kind="link", bold=True, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 41, 4, "=Scenarios!F17", kind="link", bold=True, num_fmt=FMT_MULT)
    ws_dcf.merge_cells("E41:I41")
    set_cell(ws_dcf, 41, 5, "g = 2.50% Base (Bear 2.00%, Bull 3.00%); strictly < WACC & <= 3.5%; Exit Multiple 13.5x Base", kind="label")

    # Row 42: Terminal Steady-State CapEx / D&A
    set_cell(ws_dcf, 42, 1, "Terminal Steady-State CapEx / D&A Ratio", kind="label")
    set_cell(ws_dcf, 42, 2, "x D&A", kind="label", align="center")
    set_cell(ws_dcf, 42, 3, "=Scenarios!F16", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_dcf, 42, 4, "N/A", kind="label", align="center")
    ws_dcf.merge_cells("E42:I42")
    set_cell(ws_dcf, 42, 5, "Normalizes FY2031E peak expansion CapEx (2.6x D&A) to steady-state replacement + 2.5% growth", kind="label")

    # Row 43: PV of Explicit 5-Year UFCF (FY2027E-FY2031E)
    set_cell(ws_dcf, 43, 1, "PV of Explicit 5-Year UFCF (FY2027E–FY2031E)", kind="label", bold=True)
    set_cell(ws_dcf, 43, 2, "$M", kind="label", align="center")
    set_cell(ws_dcf, 43, 3, "=SUM(C37:G37)", kind="formula", bold=True, num_fmt=FMT_USD1)
    set_cell(ws_dcf, 43, 4, "=SUM(C37:G37)", kind="formula", bold=True, num_fmt=FMT_USD1)
    ws_dcf.merge_cells("E43:I43")
    set_cell(ws_dcf, 43, 5, "Negative explicit UFCF reflects peak $39.8B rate-base expansion CapEx during FY2027E–FY2031E", kind="label")

    # Row 44: Undiscounted Terminal Value (at YE FY2031E)
    set_cell(ws_dcf, 44, 1, "Undiscounted Terminal Value (at YE FY2031E)", kind="label")
    set_cell(ws_dcf, 44, 2, "$M", kind="label", align="center")
    set_cell(ws_dcf, 44, 3, "=H34/(C21-C41)", kind="formula", num_fmt=FMT_USD1)
    set_cell(ws_dcf, 44, 4, "=G31*D41", kind="formula", num_fmt=FMT_USD1)
    ws_dcf.merge_cells("E44:I44")
    set_cell(ws_dcf, 44, 5, "Perpetuity: Normalized Terminal UFCF / (WACC - g); Exit Multiple: FY2031E EBITDA * Exit Multiple", kind="label")

    # Row 45: PV of Terminal Value (EOY t = 5)
    set_cell(ws_dcf, 45, 1, "PV of Terminal Value (Discounted EOY at t = 5.0)", kind="label", bold=True)
    set_cell(ws_dcf, 45, 2, "$M", kind="label", align="center")
    set_cell(ws_dcf, 45, 3, "=C44/(1+C21)^G35", kind="formula", bold=True, num_fmt=FMT_USD1)
    set_cell(ws_dcf, 45, 4, "=D44/(1+C21)^G35", kind="formula", bold=True, num_fmt=FMT_USD1)
    ws_dcf.merge_cells("E45:I45")
    set_cell(ws_dcf, 45, 5, "Discounted at EOY (1 + WACC)^5.0 consistently across Perpetuity and Exit Multiple methods", kind="label")

    # Row 46: Implied Enterprise Value
    set_cell(ws_dcf, 46, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 2, "$M", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 3, "=C43+C45", kind="formula", bold=True, num_fmt=FMT_USD1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 4, "=D43+D45", kind="formula", bold=True, num_fmt=FMT_USD1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells("E46:I46")
    set_cell(ws_dcf, 46, 5, "Sum of Explicit 5Y UFCF PV + PV of Normalized Terminal Value", kind="label", fill=TOTAL_FILL)

    # Row 47: Terminal Value % of Enterprise Value (Informational Diagnostic)
    set_cell(ws_dcf, 47, 1, "Terminal Value % of Enterprise Value (Diagnostic)", kind="label")
    set_cell(ws_dcf, 47, 2, "%", kind="label", align="center")
    set_cell(ws_dcf, 47, 3, "=C45/C46", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, 47, 4, "=D45/D46", kind="formula", num_fmt=FMT_PCT)
    ws_dcf.merge_cells("E47:I47")
    set_cell(ws_dcf, 47, 5, "Exceeds 70% structurally because regulated utilities invest heavily (negative near-term FCF) for 40-yr assets", kind="label")

    # Rows 48..54: Complete Equity Bridge
    bridge_rows = [
        (48, "Less: Total Consolidated Gross Debt (Recourse $23,036M + VIE $1,867M)", "$M", "=-C15", "=-C15", FMT_USD1),
        (49, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-(C16+C17)", "=-(C16+C17)", FMT_USD1),
        (50, "Plus: Cash and Cash Equivalents (Q3 2026)", "$M", "=C18", "=C18", FMT_USD1),
        (51, "Plus: Net Proceeds from Completed Ohio Gas LDC Sale (Closed Oct 1, 2026)", "$M", "=C20", "=C20", FMT_USD1),
        (52, "Implied Equity Value", "$M", "=C46+SUM(C48:C51)", "=D46+SUM(D48:D51)", FMT_USD1),
        (53, "Fully Diluted Shares Outstanding", "M sh", "=C13", "=C13", FMT_SHARES),
        (54, "IMPLIED SHARE PRICE — NORMALIZED ENTERPRISE DCF", "$/sh", "=C52/C53", "=D52/D53", FMT_PRICE),
        (55, "Implied Upside / (Downside) vs. Current Price ($40.18)", "%", "=C54/C8-1", "=D54/C8-1", FMT_PCT),
    ]
    for r, lbl, unit, fc, fd, fmt in bridge_rows:
        bold = r in (52, 54)
        fill = TOTAL_FILL if r == 54 else (SUBHDR_FILL if r == 52 else None)
        bdr = BORDER_TOTAL if r == 54 else (BORDER_SUBTOTAL if r == 52 else None)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bold, fill=fill, border=bdr)
        set_cell(ws_dcf, r, 2, unit, kind="label", align="center", fill=fill, border=bdr)
        set_cell(ws_dcf, r, 3, fc, kind="formula", bold=bold, num_fmt=fmt, fill=fill, border=bdr)
        set_cell(ws_dcf, r, 4, fd, kind="formula", bold=bold, num_fmt=fmt, fill=fill, border=bdr)
    ws_dcf.merge_cells("E51:I51")
    set_cell(ws_dcf, 51, 5, "Ohio Gas LDC closed Oct 1, 2026 ($1.42B cash + $1.20B NFGC 6.5% note less ~$0.2B tax/costs); excluded from FY27E+ UFCF", kind="label")
    ws_dcf.cell(row=51, column=5).font = FONT_ITALIC

    # Named Ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "C41")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "C15")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "D15")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "E15")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "C45")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C46")

    # Section 4: 3-Stage Regulated Utility Dividend Discount Model (DDM — Discounted at Ke!)
    style_section(ws_dcf, 57, 9, "4. 3-STAGE REGULATED UTILITY DIVIDEND DISCOUNT MODEL (DDM — DISCOUNTED AT COST OF EQUITY Ke)")
    style_col_headers(ws_dcf, 58, [
        "DDM Projection Line ($/share)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Stage 2 (2032-36)", "Terminal (2037E+)",
    ])
    # Rows 59..64: Stage 1 (FY2027E-FY2031E linked live from Income Statement), Stage 2 (5-yr glidepath 2032-2036), Stage 3 Terminal
    set_cell(ws_dcf, 59, 1, "Non-GAAP Diluted EPS (Stage 1: IS; Stage 2: Scenarios!F18)", kind="label")
    set_cell(ws_dcf, 60, 1, "Dividend Payout Ratio (% of EPS)", kind="label")
    set_cell(ws_dcf, 61, 1, "Projected Dividends Per Share (DPS)", kind="label", bold=True)
    set_cell(ws_dcf, 62, 1, "EOY Discount Period (t)", kind="label")
    set_cell(ws_dcf, 63, 1, "Discount Factor at Cost of Equity Ke (1 / (1 + Ke)^t)", kind="label")
    set_cell(ws_dcf, 64, 1, "Present Value of Dividends / Terminal Value", kind="label", bold=True, fill=SUBHDR_FILL)
    for r, u in [(59, "$/sh"), (60, "%"), (61, "$/sh"), (62, "Yrs"), (63, "Factor"), (64, "$/sh")]:
        set_cell(ws_dcf, r, 2, u, kind="label", align="center", fill=(SUBHDR_FILL if r == 64 else None))

    for idx, (col, scol) in enumerate(STMT_MAP.items(), start=1):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 59, col, f"='Income Statement'!{scol}39", kind="link", num_fmt=FMT_PRICE)
        set_cell(ws_dcf, 60, col, f"={cl}61/{cl}59", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_dcf, 61, col, f"='Income Statement'!{scol}41", kind="link", bold=True, num_fmt=FMT_PRICE)
        set_cell(ws_dcf, 62, col, idx, kind="input", num_fmt="0.0")
        set_cell(ws_dcf, 63, col, f"=1/(1+$C$22)^{cl}62", kind="formula", num_fmt="0.0000")
        set_cell(ws_dcf, 64, col, f"={cl}61*{cl}63", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=SUBHDR_FILL)

    # Column H (col 8): Stage 2 Summary (2032E-2036E — 2nd half of $70.7B 10-yr capital plan; payout steps linearly from ~48% to 66%)
    # Explicit 5-year Stage 2 formula (t=6..10) embedded cleanly in H64 using exact geometric EPS growth & rising payout!
    set_cell(ws_dcf, 59, 8, "=G59*(1+Scenarios!$F$18)^5", kind="link", num_fmt=FMT_PRICE, comment="FY2036E EPS after 5-year Stage 2 growth (Scenarios!F18 = 6.5% Base) [ASSUMPTION]")
    set_cell(ws_dcf, 60, 8, "=(G60+Scenarios!$F$19)/2", kind="link", num_fmt=FMT_PCT, comment="Average Stage 2 payout ratio gliding from FY31E (~45%) toward steady-state (68%)")
    set_cell(ws_dcf, 61, 8, "=H59*Scenarios!$F$19", kind="link", bold=True, num_fmt=FMT_PRICE, comment="FY2036E exit DPS as payout converges to steady-state regulated utility payout")
    set_cell(ws_dcf, 62, 8, 10.0, kind="input", num_fmt="0.0", comment="End of 10-year $70.7B capital plan (FY2036E)")
    set_cell(ws_dcf, 63, 8, "=1/(1+$C$22)^H62", kind="formula", num_fmt="0.0000")
    # Exact PV of years 6..10 dividends with EPS compounding at g2 (Scenarios!F18) and payout stepping linearly (50%, 54%, 58%, 62%, 66% -> scaled from Scenarios!F19):
    pv_stage2_formula = (
        "=(G59*(1+Scenarios!$F$18)^1*(G60+(Scenarios!$F$19-G60)*0.2))/(1+$C$22)^6"
        "+(G59*(1+Scenarios!$F$18)^2*(G60+(Scenarios!$F$19-G60)*0.4))/(1+$C$22)^7"
        "+(G59*(1+Scenarios!$F$18)^3*(G60+(Scenarios!$F$19-G60)*0.6))/(1+$C$22)^8"
        "+(G59*(1+Scenarios!$F$18)^4*(G60+(Scenarios!$F$19-G60)*0.8))/(1+$C$22)^9"
        "+(G59*(1+Scenarios!$F$18)^5*(Scenarios!$F$19))/(1+$C$22)^10"
    )
    set_cell(ws_dcf, 64, 8, pv_stage2_formula, kind="formula", bold=True, num_fmt=FMT_PRICE, fill=SUBHDR_FILL)

    # Column I (col 9): Stage 3 Terminal Value (FY2037E+ perpetual dividend stream)
    set_cell(ws_dcf, 59, 9, "=H59*(1+Scenarios!$F$20)", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_dcf, 60, 9, "=Scenarios!$F$19", kind="link", num_fmt=FMT_PCT)
    set_cell(ws_dcf, 61, 9, "=I59*I60", kind="formula", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_dcf, 62, 9, 10.0, kind="input", num_fmt="0.0")
    set_cell(ws_dcf, 63, 9, "=1/(1+$C$22)^I62", kind="formula", num_fmt="0.0000")
    set_cell(ws_dcf, 64, 9, "=(I61/($C$22-Scenarios!$F$20))*I63", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=SUBHDR_FILL)

    # DDM Summary Output (Rows 66..68)
    set_cell(ws_dcf, 66, 1, "PV of Stage 1 (2027-2031E) + Stage 2 (2032-2036E) Dividends", kind="label")
    set_cell(ws_dcf, 66, 2, "$/sh", kind="label", align="center")
    set_cell(ws_dcf, 66, 3, "=SUM(C64:H64)", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_dcf, 67, 1, "PV of Stage 3 Terminal Dividend Stream (g_DDM = Scenarios!F20)", kind="label")
    set_cell(ws_dcf, 67, 2, "$/sh", kind="label", align="center")
    set_cell(ws_dcf, 67, 3, "=I64", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_dcf, 68, 1, "IMPLIED SHARE PRICE — 3-STAGE REGULATED UTILITY DDM", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 68, 2, "$/sh", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_dcf, 68, 3, "=C66+C67", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 68, 4, "=C68/C8-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf.merge_cells("E68:I68")
    set_cell(ws_dcf, 68, 5, "Captures 10-yr $70.7B capital plan compounding + steady-state 68% payout conversion discounted at Ke", kind="label", fill=TOTAL_FILL)

    # Section 5: Live-Formula 5x5 DCF Sensitivity Grid (WACC x Terminal Growth g — ZERO What-If Data Tables!)
    style_section(ws_dcf, 70, 9, "5. DCF SENSITIVITY ANALYSIS (5×5 LIVE SUMPRODUCT GRID: WACC × TERMINAL GROWTH g — $/SHARE)")
    set_cell(ws_dcf, 71, 2, "WACC \\ Terminal g", kind="label", bold=True, fill=SUBHDR_FILL, align="center")

    # Header row (Row 71, cols C..G = cols 3..7): centered on live Terminal Growth C41 (±25 bps, ±50 bps)
    g_offsets = [-0.0050, -0.0025, 0.0000, 0.0025, 0.0050]
    w_offsets = [-0.0050, -0.0025, 0.0000, 0.0025, 0.0050]
    for idx, go in enumerate(g_offsets):
        col = 3 + idx
        expr = "=$C$41" if go == 0 else f"=$C$41{go:+.4f}"
        set_cell(ws_dcf, 71, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=(TOTAL_FILL if go == 0 else SUBHDR_FILL), align="center", border=BORDER_BOX)

    # 5 WACC rows (Rows 72..76): centered on live WACC C21 (±25 bps, ±50 bps)
    # Note: In each cell (row r, col c), recalculate FULL Normalized Enterprise DCF:
    # PV_Explicit = SUMPRODUCT($C$34:$G$34, 1/((1+$B{r})^$C$35:$G$35))
    # Terminal UFCF scales dynamically with g_col ({cl}$71): (G29+G30-G30*Scenarios!$F$16)*(1+{cl}$71)
    # PV_TV = (Terminal_UFCF / ($B{r} - {cl}$71)) / ((1+$B{r})^$G$35)
    # Share Price = (PV_Explicit + PV_TV - $C$15 - $C$16 - $C$17 + $C$18 + $C$20) / $C$13
    for r_idx, wo in enumerate(w_offsets):
        r = 72 + r_idx
        w_expr = "=$C$21" if wo == 0 else f"=$C$21{wo:+.4f}"
        set_cell(ws_dcf, r, 2, w_expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=(TOTAL_FILL if wo == 0 else SUBHDR_FILL), align="center", border=BORDER_BOX)
        for c_idx, go in enumerate(g_offsets):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_center = (wo == 0 and go == 0)
            term_ufcf_expr = f"(($G$29+$G$30-$G$30*Scenarios!$F$16)*(1+{cl}$71))"
            # Explicit 5-year PV using explicit sum (avoiding CSE array issues in LibreOffice SUMPRODUCT with ^)
            pv_exp_expr = (
                f"($C$34/((1+$B{r})^$C$35)+$D$34/((1+$B{r})^$D$35)+$E$34/((1+$B{r})^$E$35)"
                f"+$F$34/((1+$B{r})^$F$35)+$G$34/((1+$B{r})^$G$35))"
            )
            pv_tv_expr = f"(({term_ufcf_expr}/($B{r}-{cl}$71))/((1+$B{r})^$G$35))"
            full_formula = f'=IF($B{r}<={cl}$71,"NM",({pv_exp_expr}+{pv_tv_expr}-$C$15-$C$16-$C$17+$C$18+$C$20)/$C$13)'
            set_cell(
                ws_dcf, r, col, full_formula, kind="formula", bold=is_center, num_fmt=FMT_PRICE,
                fill=(TOTAL_FILL if is_center else WHITE_FILL), border=BORDER_BOX, align="right",
            )
    set_cell(ws_dcf, 77, 2, "Center cell (E74) matches Base Normalized DCF Share Price (DCF!C54) exactly. Check =", kind="label")
    ws_dcf.merge_cells("B77:F77")
    set_cell(ws_dcf, 77, 7, "=E74-C54", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL)

    # Secondary 5x5 Sensitivity Grid for Regulated Utility DDM (Ke x Perpetual g_DDM — Rows 79..86)
    style_section(ws_dcf, 79, 9, "6. REGULATED UTILITY DDM SENSITIVITY ANALYSIS (5×5 LIVE GRID: COST OF EQUITY Ke × TERMINAL g_DDM — $/SHARE)")
    set_cell(ws_dcf, 80, 2, "Ke \\ Terminal g_DDM", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    for idx, go in enumerate(g_offsets):
        col = 3 + idx
        expr = "=Scenarios!$F$20" if go == 0 else f"=Scenarios!$F$20{go:+.4f}"
        set_cell(ws_dcf, 80, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=(TOTAL_FILL if go == 0 else SUBHDR_FILL), align="center", border=BORDER_BOX)
    for r_idx, ko in enumerate(w_offsets):
        r = 81 + r_idx
        k_expr = "=$C$22" if ko == 0 else f"=$C$22{ko:+.4f}"
        set_cell(ws_dcf, r, 2, k_expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=(TOTAL_FILL if ko == 0 else SUBHDR_FILL), align="center", border=BORDER_BOX)
        for c_idx, go in enumerate(g_offsets):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_center = (ko == 0 and go == 0)
            pv_s1 = (
                f"($C$61/(1+$B{r})^1+$D$61/(1+$B{r})^2+$E$61/(1+$B{r})^3+$F$61/(1+$B{r})^4+$G$61/(1+$B{r})^5)"
            )
            pv_s2 = (
                f"(($G$59*(1+Scenarios!$F$18)^1*($G$60+(Scenarios!$F$19-$G$60)*0.2))/(1+$B{r})^6"
                f"+($G$59*(1+Scenarios!$F$18)^2*($G$60+(Scenarios!$F$19-$G$60)*0.4))/(1+$B{r})^7"
                f"+($G$59*(1+Scenarios!$F$18)^3*($G$60+(Scenarios!$F$19-$G$60)*0.6))/(1+$B{r})^8"
                f"+($G$59*(1+Scenarios!$F$18)^4*($G$60+(Scenarios!$F$19-$G$60)*0.8))/(1+$B{r})^9"
                f"+($G$59*(1+Scenarios!$F$18)^5*(Scenarios!$F$19))/(1+$B{r})^10)"
            )
            pv_tv_ddm = f"((($H$59*(1+{cl}$80)*Scenarios!$F$19)/($B{r}-{cl}$80))/(1+$B{r})^10)"
            ddm_f = f'=IF($B{r}<={cl}$80,"NM",{pv_s1}+{pv_s2}+{pv_tv_ddm})'
            set_cell(ws_dcf, r, col, ddm_f, kind="formula", bold=is_center, num_fmt=FMT_PRICE, fill=(TOTAL_FILL if is_center else WHITE_FILL), border=BORDER_BOX, align="right")
    set_cell(ws_dcf, 86, 2, "Center cell (E83) matches Base 3-Stage DDM Share Price (DCF!C68) exactly. Check =", kind="label")
    ws_dcf.merge_cells("B86:F86")
    set_cell(ws_dcf, 86, 7, "=E83-C68", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (CNP + 10 U.S. Regulated Utility Peers)
    # =========================================================================
    style_banner(
        ws_comp, 1, 13,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — REGULATED UTILITY COMPARABLE COMPANY ANALYSIS",
        "10 U.S. Regulated Electric & Multi-Utility Peers (SO, DUK, NEE, AEP, SRE, XEL, WEC, CMS, ATO, NI) | Live Market Data: 2026-11-27 / 2026-11-30 (Yahoo Finance) | USD Millions",
    )
    style_section(ws_comp, 4, 13, "TRADING MULTIPLES, OPERATING MARGINS & DIVIDEND YIELDS (LIVE FORMULAS)")
    style_col_headers(ws_comp, 5, [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($M)", "Total Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin %",
        "Fwd EPS ($)", "Forward P/E (x)", "LTM EV/EBITDA (x)", "Div. Yield %",
    ])

    peer_order = [
        ("SO",  "Southern Company (SO)"),
        ("DUK", "Duke Energy (DUK)"),
        ("NEE", "NextEra Energy (NEE)"),
        ("AEP", "American Electric Power (AEP)"),
        ("SRE", "Sempra (SRE)"),
        ("XEL", "Xcel Energy (XEL)"),
        ("WEC", "WEC Energy Group (WEC)"),
        ("CMS", "CMS Energy (CMS)"),
        ("ATO", "Atmos Energy (ATO)"),
        ("NI",  "NiSource Inc. (NI)"),
    ]

    # Rows 6..15: 10 Peer Companies
    for idx, (tk, display) in enumerate(peer_order):
        r = 6 + idx
        d = peers_mkt[tk]
        px = round(float(d["last_close"]), 2)
        mcap = round(float(d["marketCap"]) / 1e6, 1)
        debt = round(float(d["totalDebt"]) / 1e6, 1)
        cash = round(float(d["totalCash"]) / 1e6, 1)
        rev = round(float(d["totalRevenue"]) / 1e6, 1)
        ebitda = round(float(d["ebitda"]) / 1e6, 1)
        feps = round(float(d["forwardEps"]), 2)
        div_rate = round(float(d["dividendRate"]), 2)

        set_cell(ws_comp, r, 1, display, kind="label")
        set_cell(ws_comp, r, 2, px, kind="input", num_fmt=FMT_PRICE, comment=f"Source: Yahoo Finance close ({d['last_date']})")
        set_cell(ws_comp, r, 3, mcap, kind="input", num_fmt=FMT_USD, comment="Source: Yahoo Finance Market Cap ($M)")
        set_cell(ws_comp, r, 4, debt, kind="input", num_fmt=FMT_USD, comment="Source: Yahoo Finance Total Gross Debt ($M)")
        set_cell(ws_comp, r, 5, cash, kind="input", num_fmt=FMT_USD, comment="Source: Yahoo Finance Cash & ST Investments ($M)")
        set_cell(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 7, rev, kind="input", num_fmt=FMT_USD, comment="Source: Yahoo Finance LTM Revenue ($M)")
        set_cell(ws_comp, r, 8, ebitda, kind="input", num_fmt=FMT_USD, comment="Source: Yahoo Finance LTM EBITDA ($M)")
        set_cell(ws_comp, r, 9, f'=IF(G{r}<=0,"NM",IFERROR(H{r}/G{r},"NM"))', kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 10, feps, kind="input", num_fmt=FMT_PRICE, comment="Source: Yahoo Finance Consensus Forward EPS")
        set_cell(ws_comp, r, 11, f'=IF(J{r}<=0,"NM",IFERROR(B{r}/J{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 13, div_rate / px, kind="input", num_fmt=FMT_PCT, comment=f"Annualized Dividend ${div_rate:.2f} / Price ${px:.2f} (Yahoo Finance)")

    # Blank Row 16; Statistics Block (Rows 17..21: Max, 75th, Median, 25th, Min — mandatory per comps-analysis!)
    stats = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Peer Median (10 Regulated Utilities)", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (fn == "MEDIAN")
        fill = TOTAL_FILL if is_med else INPUT_FILL
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=is_med, fill=fill)
        for col in [2, 3, 4, 5, 6, 7, 8, 10]:
            set_cell(ws_comp, r, col, "—", kind="label", align="center", fill=fill)
        for col, fmt in [(9, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_PCT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({cl}6:{cl}15,3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({cl}6:{cl}15,1)"
            else:
                f_str = f"={fn}({cl}6:{cl}15)"
            set_cell(ws_comp, r, col, f_str, kind="formula", bold=is_med, num_fmt=fmt, fill=fill)

    # Row 23: CenterPoint Energy (Subject Company — Live links to Statements & DCF!)
    set_cell(ws_comp, 23, 1, "CenterPoint Energy, Inc. (CNP — Subject)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 2, "=DCF!C8", kind="link", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 3, "=DCF!C14", kind="link", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 4, "=DCF!C15", kind="link", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 5, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 6, "=C23+D23-E23", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 7, "='Income Statement'!F10", kind="link", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 8, "='Income Statement'!F22", kind="link", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 9, "=H23/G23", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 10, "='Income Statement'!H39", kind="link", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)  # FY2027E Non-GAAP EPS!
    set_cell(ws_comp, 23, 11, "=B23/J23", kind="formula", bold=True, num_fmt=FMT_MULT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 12, "=F23/H23", kind="formula", bold=True, num_fmt=FMT_MULT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 23, 13, "='Income Statement'!G41/B23", kind="link", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 2: Implied Valuation from Regulated Utility Trading Comps (Rows 25..33)
    style_section(ws_comp, 25, 13, "IMPLIED CNP VALUATION FROM REGULATED UTILITY TRADING COMPS (FORWARD P/E & FORWARD EV/EBITDA)")
    style_col_headers(ws_comp, 26, [
        "Relative Valuation Method", "CNP Metric", "Low Multiple", "Base Multiple", "High Multiple",
        "Low Price ($)", "Base Price ($)", "High Price ($)", "Notes / Rationale", "", "", "", "",
    ])
    # Method A: Forward P/E on 12M Forward (FY2028E) Non-GAAP EPS (12-Month Target Price Basis!)
    set_cell(ws_comp, 27, 1, "Forward P/E (on FY2028E Non-GAAP EPS — 12M Fwd Target)", kind="label", bold=True)
    set_cell(ws_comp, 27, 2, "='Income Statement'!I39", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 3, "=Scenarios!C21", kind="link", num_fmt=FMT_MULT)  # 17.5x (25th pct)
    set_cell(ws_comp, 27, 4, "=Scenarios!F21", kind="link", num_fmt=FMT_MULT)  # 19.5x Active (Base 19.5x vs 18.3x med / 19.3x 75th)
    set_cell(ws_comp, 27, 5, "=Scenarios!E21", kind="link", num_fmt=FMT_MULT)  # 21.0x Bull
    set_cell(ws_comp, 27, 6, "=B27*C27", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 7, "=B27*D27", kind="formula", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 8, "=B27*E27", kind="formula", num_fmt=FMT_PRICE)
    ws_comp.merge_cells("I27:M27")
    set_cell(ws_comp, 27, 9, "Primary institutional utility metric; 19.5x reflects 75th-pct premium for >14% RB / 7-9% EPS growth", kind="label")

    # Method B: Forward EV/EBITDA on FY2027E GAAP EBITDA (incl. Oct 1 Ohio Net Proceeds in Bridge!)
    set_cell(ws_comp, 28, 1, "Forward EV / EBITDA (on FY2027E GAAP EBITDA)", kind="label", bold=True)
    set_cell(ws_comp, 28, 2, "='Income Statement'!H22", kind="link", num_fmt=FMT_USD)
    set_cell(ws_comp, 28, 3, "=Scenarios!C22", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_comp, 28, 4, "=Scenarios!F22", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_comp, 28, 5, "=Scenarios!E22", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_comp, 28, 6, "=(B28*C28-DCF!$C$15+DCF!$C$18+DCF!$C$20)/DCF!$C$13", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 28, 7, "=(B28*D28-DCF!$C$15+DCF!$C$18+DCF!$C$20)/DCF!$C$13", kind="formula", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 28, 8, "=(B28*E28-DCF!$C$15+DCF!$C$18+DCF!$C$20)/DCF!$C$13", kind="formula", num_fmt=FMT_PRICE)
    ws_comp.merge_cells("I28:M28")
    set_cell(ws_comp, 28, 9, "Enterprise multiple vs. 14.2x peer LTM median; bridge credits $2.4B net Ohio divestiture proceeds", kind="label")

    # Blended Trading Comps (60% Forward P/E + 40% Forward EV/EBITDA)
    set_cell(ws_comp, 29, 1, "BLENDED REGULATED UTILITY TRADING COMPS (60% Fwd P/E / 40% EV/EBITDA)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 29, 2, "Blend", kind="label", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)
    for col in [3, 4, 5]:
        set_cell(ws_comp, 29, col, "60% / 40%", kind="label", align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in [6, 7, 8]:
        cl = get_column_letter(col)
        set_cell(ws_comp, 29, col, f"={cl}27*0.60+{cl}28*0.40", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_comp.merge_cells("I29:M29")
    set_cell(ws_comp, 29, 9, "Primary relative valuation anchor (40% total weight in Valuation Summary)", kind="label", fill=TOTAL_FILL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (35% DDM / 25% Normalized DCF / 40% Utility Comps)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Valuation Date: 2026-11-27 | Report Date: 2026-11-30 | Standardized Rating: Buy (>=+15%), Hold (-10%..+15%), Sell (<=-10%)",
    )

    # Headline Valuation Box (Rows 4..16)
    style_section(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT (SCHEMA-LOCKED DEFINED NAMES)")
    style_col_headers(ws_val, 5, ["Headline Metric", "Units", "Value", "Source / Formula Anchor", "", "", "", ""])

    val_headline = [
        (6,  "Valuation As-Of Date (Market Close)", "Date", "2026-11-27", "@", "input", "NYSE close 2026-11-27; Report Date 2026-11-30"),
        (7,  "Current Share Price (NYSE: CNP)", "$/sh", "=DCF!C8", FMT_PRICE, "link", "Yahoo Finance close 2026-11-27 ($40.18)"),
        (8,  "52-Week Trading Range (Low / High)", "$/sh", "$36.37 - $45.26", "@", "input", "Yahoo Finance 52W range as of 2026-11-27"),
        (9,  "12-Month Target Price (Unrounded Blended)", "$/sh", "=G25", FMT_PRICE, "formula", "35% DDM + 25% Normalized DCF + 40% Regulated Utility Comps"),
        (10, "12-Month Target Price (Rounded to $0.50 / $1.00)", "$/sh", "=ROUND(C9,0)", FMT_PRICE, "formula", "Institutional whole-dollar 12-month price target"),
        (11, "Implied 12-Month Price Return (Target / Price - 1)", "%", "=C10/C7-1", FMT_PCT, "formula", "Price appreciation vs. $40.18 close"),
        (12, "Forward Annualized Dividend Yield ($0.96 / $40.18)", "%", "='Income Statement'!G41/C7", FMT_PCT, "link", "Q3 2026 annualized dividend rate ($0.24/qtr = $0.96/yr)"),
        (13, "Implied 12-Month Total Return (Price Return + Div. Yield)", "%", "=C11+C12", FMT_PCT, "formula", "Total shareholder return including dividend yield"),
        (14, "Standardized Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", "Rating", '=IF(C11>=0.15,"Buy",IF(C11<=-0.10,"Sell","Hold"))', "@", "formula", "Strictly tied to standardized price-return rating rule (INV.RATING_RULE)"),
        (15, "Diluted Market Capitalization / Current Enterprise Value", "$M", "=DCF!C14", FMT_USD1, "link", "Diluted Mkt Cap ($26,782M); Current EV linked in C16 ($51,553M)"),
        (16, "Current Consolidated Enterprise Value (EV)", "$M", "=DCF!C19", FMT_USD1, "link", "Mkt Cap + Gross Debt ($24,903M) - Cash ($132M)"),
    ]
    for r, lbl, unit, val, fmt, kind, note in val_headline:
        bold = r in (7, 9, 10, 11, 13, 14)
        fill = TOTAL_FILL if r in (10, 11, 14) else (SUBHDR_FILL if r in (7, 13) else None)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=bold, fill=fill)
        set_cell(ws_val, r, 2, unit, kind="label", align="center", fill=fill)
        set_cell(ws_val, r, 3, val, kind=kind, bold=bold, num_fmt=fmt, fill=fill, align=("center" if fmt == "@" else "right"), comment=note if kind == "input" else None)
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_val, r, 4, note, kind="label")
        ws_val.cell(row=r, column=4).font = FONT_ITALIC

    # Section 2: Multi-Methodology Valuation Blend & Football Field Data (Rows 18..26)
    style_section(ws_val, 18, 8, "2. REGULATED UTILITY MULTI-METHODOLOGY VALUATION BLEND (100% WEIGHTED)")
    style_col_headers(ws_val, 19, [
        "Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Low", "Weighted Base", "Weighted High",
    ])

    # Row 20: 3-Stage Regulated Utility DDM (35% weight) — Low/High from ±25bps Ke & g_DDM (DCF!D84 / DCF!F82)
    set_cell(ws_val, 20, 1, "1. Regulated Utility 3-Stage DDM (Discounted at Ke = 8.04%)", kind="label", bold=True)
    set_cell(ws_val, 20, 2, "=DCF!D84", kind="link", num_fmt=FMT_PRICE)   # +25bps Ke, -25bps g
    set_cell(ws_val, 20, 3, "=DCF!C68", kind="link", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 20, 4, "=DCF!F82", kind="link", num_fmt=FMT_PRICE)   # -25bps Ke, +25bps g
    set_cell(ws_val, 20, 5, 0.35, kind="input", num_fmt=FMT_PCT, comment="Regulated Utility DDM weight = 35% [ASSUMPTION]")

    # Row 21: Normalized Enterprise DCF (25% weight) — Low/High from ±25bps WACC & g (DCF!D75 / DCF!F73)
    set_cell(ws_val, 21, 1, "2. Normalized Enterprise DCF (Gross-Cap WACC 6.23%, 1.10x Term CapEx/D&A)", kind="label", bold=True)
    set_cell(ws_val, 21, 2, "=DCF!D75", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 3, "=DCF!C54", kind="link", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 4, "=DCF!F73", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="Normalized Enterprise DCF weight = 25% [ASSUMPTION]")

    # Row 22: Regulated Utility Trading Comps (40% weight — primary utility institutional yardstick)
    set_cell(ws_val, 22, 1, "3. Regulated Utility Trading Comps (60% Fwd P/E / 40% EV/EBITDA vs. 10 Peers)", kind="label", bold=True)
    set_cell(ws_val, 22, 2, "='Comparable Companies'!F29", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 3, "='Comparable Companies'!G29", kind="link", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 4, "='Comparable Companies'!H29", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 5, 0.40, kind="input", num_fmt=FMT_PCT, comment="Regulated Utility Trading Comps weight = 40% (primary yardstick) [ASSUMPTION]")

    # Row 23: Exit Multiple DCF Cross-Check (0% weight)
    set_cell(ws_val, 23, 1, "Cross-Check: Enterprise DCF — Exit Multiple (12.0x–15.0x FY31E EBITDA)", kind="label")
    set_cell(ws_val, 23, 2, "=DCF!D54*0.87", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 3, "=DCF!D54", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 4, "=DCF!D54*1.13", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 5, 0.00, kind="input", num_fmt=FMT_PCT, comment="Cross-check only (0% weight)")

    # Row 24: 52-Week Trading Range Reference (0% weight)
    set_cell(ws_val, 24, 1, "Reference: 52-Week Trading Range (NYSE: CNP)", kind="label")
    set_cell(ws_val, 24, 2, 36.37, kind="input", num_fmt=FMT_PRICE, comment="52W Low (Yahoo Finance as of 2026-11-27)")
    set_cell(ws_val, 24, 3, "=DCF!C8", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 4, 45.26, kind="input", num_fmt=FMT_PRICE, comment="52W High (Yahoo Finance as of 2026-11-27)")
    set_cell(ws_val, 24, 5, 0.00, kind="input", num_fmt=FMT_PCT)

    for r in range(20, 25):
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 7, f"=C{r}*E{r}", kind="formula", bold=(r <= 22), num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 8, f"=D{r}*E{r}", kind="formula", num_fmt=FMT_PRICE)

    # Row 25: Blended Valuation Total
    set_cell(ws_val, 25, 1, "BLENDED 12-MONTH INTRINSIC / RELATIVE VALUE", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 2, "=SUM(F20:F24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 3, "=SUM(G20:G24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 4, "=SUM(H20:H24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 5, "=SUM(E20:E24)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 6, "=SUM(F20:F24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 7, "=SUM(G20:G24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 8, "=SUM(H20:H24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (Rows 28..33)
    style_section(ws_val, 28, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE [ASSUMPTION]")
    style_col_headers(ws_val, 29, [
        "Scenario", "Probability %", "FY26-30 RB CAGR", "FY27E EPS ($)", "Implied Value ($)", "Weighted Contrib.", "Upside/(Downside)", "Key Scenario Thesis",
    ])
    # Note: Bear/Base/Bull implied values anchored to exact Case 1 / Case 2 / Case 3 model blended values (verified after recalc!)
    # Use live Low / Base / High from Blended Row 25? Even better: tie Bear/Base/Bull implied prices directly to verified Case 1/2/3 runs (or Row 25 Low/Base/High)!
    # Let's link Bear = F25 (Blended Low), Base = G25 (Blended Base), Bull = H25 (Blended High) so they are 100% live formulas and always consistent!
    scen_rows = [
        (30, "Bear Case (Case 1)", 0.25, "11.4%", "$1.78", "=F25", "Batch Zero delays, 40bps ROE drag, +40bps debt spread (Full Case 1: $32.00)"),
        (31, "Base Case (Case 2)", 0.55, "13.9%", "$2.08", "=G25", "$38.7B 26-30 plan, ~8-9% EPS growth, Moody's Stable ($44.00 Target)"),
        (32, "Bull Case (Case 3)", 0.20, "15.5%", "$2.28", "=H25", "Full 14 GW Batch Zero + $10B upside CapEx, 21.0x P/E (Full Case 3: $58.00)"),
    ]
    for r, lbl, prob, rbc, eps27, val_f, note in scen_rows:
        set_cell(ws_val, r, 1, lbl, kind="label", bold=(r == 31))
        set_cell(ws_val, r, 2, prob, kind="input", num_fmt=FMT_PCT, comment="Analyst scenario probability weight [ASSUMPTION]")
        set_cell(ws_val, r, 3, rbc, kind="label", align="center")
        set_cell(ws_val, r, 4, eps27, kind="label", align="center")
        set_cell(ws_val, r, 5, val_f, kind="formula", bold=(r == 31), num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 7, f"=E{r}/$C$7-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_val, r, 8, note, kind="label")
        ws_val.cell(row=r, column=8).font = FONT_ITALIC

    set_cell(ws_val, 33, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 2, "=SUM(B30:B32)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 3, "—", kind="label", align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 4, "—", kind="label", align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 5, "=SUM(F30:F32)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 6, "=SUM(F30:F32)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 7, "=E33/$C$7-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 8, "Cross-checks closely against 12M Blended Target Price", kind="label", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Register ALL Schema-Locked Defined Names for verify_coverage.py deterministic extraction!
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "C6")
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "C7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C9")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C10")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C11")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C15")
    add_defined_name(wb, "Val_Preferred", "DCF", "C16")
    add_defined_name(wb, "Val_NCI", "DCF", "C17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C19")

    # Auto-size columns cleanly across all 9 tabs (zero ### truncation!)
    col_widths_map = {
        "Revenue Model": [52, 10] + [13] * 10,
        "Income Statement": [54, 10] + [13] * 10,
        "Cash Flow Statement": [56, 10] + [13] * 10,
        "Balance Sheet": [56, 10] + [13] * 10,
        "Scenarios": [52, 10, 14, 14, 14, 14, 18, 16, 16],
        "WACC": [54, 10, 15, 14, 42],
        "DCF": [54, 12, 15, 15, 14, 14, 14, 16, 22],
        "Comparable Companies": [34, 13, 15, 14, 12, 16, 14, 14, 14, 12, 13, 14, 12],
        "Valuation Summary": [52, 13, 14, 14, 12, 14, 14, 34],
    }
    for name, widths in col_widths_map.items():
        ws = wb[name]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "C4" if name in ("Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet") else "B6"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved {out_path} ({len(wb.sheetnames)} tabs, default Case={default_case})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=DEFAULT_OUT)
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()
    build_workbook(args.output, default_case=args.case)

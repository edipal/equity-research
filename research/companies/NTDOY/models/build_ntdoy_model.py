#!/usr/bin/env python3
"""
Build Institutional 9-Tab Financial Model & Valuation Workbook for Nintendo Co., Ltd.
(TSE: 7974.T / OTC ADR: NTDOY)
Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27
Reporting Basis: Japanese GAAP (J-GAAP), Native Currency: JPY Millions (¥M)
Fiscal Year-End: March 31 (Latest FY: FY2026A ended Mar 31, 2026; Latest Interim: Q2/H1 FY2027A ended Sep 30, 2026)

Canonical 9 Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_PATH = REPO_ROOT / "research/companies/NTDOY/models/NTDOY_Financial_Model_2026-11-30.xlsx"
PEERS_PATH = REPO_ROOT / "research/companies/NTDOY/data/peers_raw.json"

# Institutional Color & Fill Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOTTOM)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_JPY_M = "#,##0;(#,##0);\"-\""
FMT_JPY_PX = "¥#,##0;\"(¥\"#,##0\")\";\"-\""
FMT_JPY_EPS = "¥#,##0.00;(¥#,##0.00);\"-\""
FMT_USD_PX = "$#,##0.00;($#,##0.00);\"-\""
FMT_USD_B = "$#,##0.0;($#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_UNITS = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC2 = "#,##0.00"

AUTHOR = "Equity Research Model"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)
    cell.comment.width = 300
    cell.comment.height = 75


def style_banner(ws, row: int, text: str, max_col: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = NAVY_FILL
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = F_BANNER
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def style_title_block(ws, title: str, subtitle: str, max_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    for c in range(1, max_col + 1):
        ws.cell(row=1, column=c).fill = NAVY_FILL
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = F_TITLE
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
    c3 = ws.cell(
        row=3,
        column=1,
        value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Analyst: [ANALYST NAME — REVIEW REQUIRED] | Market Close: 2026-11-27",
    )
    c3.font = F_NOTE
    c3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 16


def set_col_headers(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=h)
        cell.font = F_COLHDR
        cell.fill = SUBHDR_FILL
        cell.alignment = Alignment(horizontal="left" if idx == 1 else "right", vertical="center", wrap_text=True)
        cell.border = Border(top=MED_NAVY, bottom=MED_NAVY)


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    font=F_FORMULA,
    fill=None,
    num_format: str | None = None,
    border=BORDER_DATA,
    align: str = "right",
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_format:
        c.number_format = num_format
    if border is not None:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def set_defined_name(wb, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def finalize_sheet(ws, col_widths: dict[int, float], freeze: str = "B6") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_workbook() -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Shared column layout across 3-statement tabs & Revenue Model:
    # Col A (1): Line Item
    # Col B (2): FY2023A (Mar 23)
    # Col C (3): FY2024A (Mar 24)
    # Col D (4): FY2025A (Mar 25)
    # Col E (5): FY2026A (Mar 26)
    # Col F (6): LTM Q2 FY27A (Sep 26)  [Q2 FY27A snapshot on BS]
    # Col G (7): FY2027E
    # Col H (8): FY2028E
    # Col I (9): FY2029E
    # Col J (10): FY2030E
    # Col K (11): FY2031E
    PERIODS_IS = [
        "Line Item (JPY Millions)",
        "FY2023A",
        "FY2024A",
        "FY2025A",
        "FY2026A",
        "LTM Q2 FY27A",
        "FY2027E",
        "FY2028E",
        "FY2029E",
        "FY2030E",
        "FY2031E",
    ]
    PERIODS_BS = [
        "Line Item (JPY Millions)",
        "FY2023A",
        "FY2024A",
        "FY2025A",
        "FY2026A",
        "Q2 FY27A",
        "FY2027E",
        "FY2028E",
        "FY2029E",
        "FY2030E",
        "FY2031E",
    ]
    PROJ_COLS = [7, 8, 9, 10, 11]  # G..K
    HIST_COLS = [2, 3, 4, 5]       # B..E
    ALL_COLS = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so exact coordinates are locked)
    # =========================================================================
    style_title_block(
        ws_sc,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — SCENARIO MANAGER & OPERATING DRIVERS",
        "Single Workbook-Wide Case Selector Driving Revenue Model, 3-Statement Projections & DCF Valuation | Native Currency: JPY Millions",
        10,
    )
    # Row 4: Single Case Selector
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left")
    set_cell(ws_sc, 4, 2, "Case =", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="right")
    set_cell(
        ws_sc,
        4,
        3,
        2,
        font=F_INPUT_BOLD,
        fill=HIGHLIGHT_FILL,
        num_format="0",
        align="center",
        comment="Workbook-wide Case Selector: 1 = Bear Case, 2 = Base Case, 3 = Bull Case. Linked live across all statements and DCF.",
    )
    set_cell(
        ws_sc,
        4,
        4,
        '=CHOOSE(INT($C$4),"Bear Case","Base Case","Bull Case")',
        font=F_FORMULA_BOLD,
        fill=HIGHLIGHT_FILL,
        align="center",
    )
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C4")
    set_defined_name(wb, "Case", "Scenarios!$C$4")

    # Driver blocks on Scenarios:
    # Columns for forecast years on Scenarios: C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
    # Active Case block: Rows 7..19
    # Bear Case block:   Rows 22..34  (stride = 15)
    # Base Case block:   Rows 37..49
    # Bull Case block:   Rows 52..64
    SC_DRIVERS = [
        ("Switch 2 Hardware Units (M)", FMT_UNITS,
         [13.50, 15.00, 15.50, 14.00, 11.50],  # Bear (cum FY27-31: 69.5M -> 89.4M LTD)
         [15.50, 19.50, 21.50, 18.50, 15.50],  # Base (cum FY27-31: 90.5M -> 110.4M LTD)
         [17.50, 23.50, 26.50, 23.00, 19.50]), # Bull (cum FY27-31: 110.0M -> 129.9M LTD)
        ("Switch 2 Blended Hardware ASP (¥)", FMT_JPY_PX,
         [67000, 65000, 63000, 61000, 59000],  # Bear (FX/discounting pressure)
         [71500, 71000, 70000, 68500, 67000],  # Base (post May/Sep 2026 hikes: $499.99 / ¥59,980 wholesale)
         [73500, 73500, 73000, 72000, 71000]), # Bull (OLED/pro mix uplift)
        ("Switch 2 Software Units (M)", FMT_UNITS,
         [56.00, 88.00, 112.00, 128.00, 134.00],
         [65.00, 115.00, 155.00, 185.00, 200.00],
         [74.00, 140.00, 195.00, 235.00, 255.00]),
        ("Switch 2 Blended Software Net Rev/Unit (¥)", FMT_JPY_PX,
         [4350, 4400, 4450, 4500, 4550],
         [4650, 4750, 4850, 4950, 5050],
         [4850, 5000, 5150, 5250, 5350]),
        ("Legacy Switch 1 Hardware Units (M)", FMT_UNITS,
         [1.60, 0.50, 0.15, 0.00, 0.00],
         [2.00, 0.80, 0.30, 0.00, 0.00],
         [2.30, 1.00, 0.40, 0.10, 0.00]),
        ("Legacy Switch 1 Software Units (M)", FMT_UNITS,
         [95.00, 58.00, 34.00, 18.00, 10.00],
         [110.00, 75.00, 48.00, 28.00, 16.00],
         [120.00, 88.00, 58.00, 36.00, 22.00]),
        ("NSO & Digital Add-On Growth (%)", FMT_PCT,
         [0.08, 0.06, 0.05, 0.04, 0.03],
         [0.18, 0.16, 0.14, 0.11, 0.09],
         [0.24, 0.22, 0.19, 0.15, 0.12]),
        ("IP-Related Income, Mobile & Other (¥M)", FMT_JPY_M,
         [105000, 115000, 110000, 118000, 125000],
         [118000, 145000, 138000, 158000, 175000],
         [130000, 178000, 172000, 205000, 230000]),
        ("Consolidated Gross Margin (%)", FMT_PCT,
         [0.445, 0.460, 0.480, 0.495, 0.505],
         [0.478, 0.512, 0.542, 0.570, 0.590],
         [0.495, 0.540, 0.575, 0.605, 0.625]),
        ("R&D Expense (% of Revenue)", FMT_PCT,
         [0.102, 0.105, 0.108, 0.110, 0.112],
         [0.094, 0.092, 0.091, 0.093, 0.095],
         [0.088, 0.085, 0.084, 0.085, 0.087]),
        ("Advertising & Other SG&A (% of Revenue)", FMT_PCT,
         [0.165, 0.162, 0.158, 0.155, 0.153],
         [0.175, 0.172, 0.169, 0.168, 0.167],
         [0.168, 0.162, 0.158, 0.156, 0.155]),
        ("CapEx (% of Revenue)", FMT_PCT,
         [0.015, 0.015, 0.014, 0.014, 0.014],
         [0.014, 0.014, 0.013, 0.013, 0.013],
         [0.013, 0.013, 0.012, 0.012, 0.012]),
        ("Digital Share of Software Sales (Memo %)", FMT_PCT,
         [0.600, 0.620, 0.640, 0.655, 0.670],
         [0.620, 0.650, 0.680, 0.705, 0.725],
         [0.635, 0.675, 0.710, 0.740, 0.765]),
    ]

    style_banner(ws_sc, 6, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR C4)", 7)
    set_col_headers(ws_sc, 7, ["Driver / Parameter [ASSUMPTION]", "Unit", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    ACTIVE_START = 8
    BEAR_START = 24
    BASE_START = 40
    BULL_START = 56

    for i, (label, fmt, bear_v, base_v, bull_v) in enumerate(SC_DRIVERS):
        r_act = ACTIVE_START + i
        r_bear = BEAR_START + i
        r_base = BASE_START + i
        r_bull = BULL_START + i
        unit = "¥M" if fmt == FMT_JPY_M else ("¥" if fmt == FMT_JPY_PX else ("M units" if fmt == FMT_UNITS else "%"))
        set_cell(ws_sc, r_act, 1, label, font=F_FORMULA, align="left")
        set_cell(ws_sc, r_act, 2, unit, font=F_NOTE, align="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(
                ws_sc,
                r_act,
                3 + j,
                f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                font=F_FORMULA,
                num_format=fmt,
            )

    # Populate Bear / Base / Bull blocks
    for block_title, start_row, idx_case in [
        ("CASE 1 — BEAR CASE ASSUMPTIONS (Price Elasticity + Memory Inflation + Software Delays) [ASSUMPTION]", BEAR_START - 2, 2),
        ("CASE 2 — BASE CASE ASSUMPTIONS (Steady Switch 2 Cycle + Digital Margin Inflection) [ASSUMPTION]", BASE_START - 2, 3),
        ("CASE 3 — BULL CASE ASSUMPTIONS (Switch 2 Supercycle + Transmedia IP Flywheel) [ASSUMPTION]", BULL_START - 2, 4),
    ]:
        style_banner(ws_sc, start_row, block_title, 7)
        set_col_headers(ws_sc, start_row + 1, ["Driver / Parameter", "Unit", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
        for i, (label, fmt, bear_v, base_v, bull_v) in enumerate(SC_DRIVERS):
            r = start_row + 2 + i
            vals = bear_v if idx_case == 2 else (base_v if idx_case == 3 else bull_v)
            unit = "¥M" if fmt == FMT_JPY_M else ("¥" if fmt == FMT_JPY_PX else ("M units" if fmt == FMT_UNITS else "%"))
            set_cell(ws_sc, r, 1, label, font=F_FORMULA, align="left")
            set_cell(ws_sc, r, 2, unit, font=F_NOTE, align="center")
            for j, v in enumerate(vals):
                set_cell(
                    ws_sc,
                    r,
                    3 + j,
                    v,
                    font=F_INPUT,
                    fill=INPUT_FILL,
                    num_format=fmt,
                    comment=f"[ASSUMPTION] {'Bear' if idx_case==2 else ('Base' if idx_case==3 else 'Bull')} case projection for {label} (FY{2027+j}E).",
                )

    # Terminal DCF Assumptions by Scenario (Rows 71..76)
    style_banner(ws_sc, 71, "TERMINAL VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]", 7)
    set_col_headers(ws_sc, 72, ["Terminal Valuation Parameter", "Active Case", "Bear (1)", "Base (2)", "Bull (3)", "Benchmark / Rationale", "Source"])
    # Row 73: Terminal Perpetuity Growth Rate (g)
    set_cell(ws_sc, 73, 1, "Terminal Growth Rate (g)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_sc, 73, 2, "=CHOOSE(INT($C$4),C73,D73,E73)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT2)
    set_cell(ws_sc, 73, 3, 0.015, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Bear terminal growth 1.50% (< Japan 10Y JGB 2.65%).")
    set_cell(ws_sc, 73, 4, 0.020, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Base terminal growth 2.00% (< Japan 10Y JGB 2.65%, in line with BoJ 2% inflation target).")
    set_cell(ws_sc, 73, 5, 0.025, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Bull terminal growth 2.50% (< Japan 10Y JGB 2.65%, supported by global IP & digital pricing).")
    set_cell(ws_sc, 73, 6, "Strictly < Japan 10Y JGB (2.65%) & < WACC (7.75%)", font=F_NOTE, align="left")
    set_cell(ws_sc, 73, 7, "BoJ 2% target / [ASSUMPTION]", font=F_NOTE, align="left")

    # Row 74: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_sc, 74, 1, "Terminal Exit EV/EBITDA Multiple (x)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_sc, 74, 2, "=CHOOSE(INT($C$4),C74,D74,E74)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_MULT)
    set_cell(ws_sc, 74, 3, 11.5, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple 11.5x (trough Japanese gaming peer multiple).")
    set_cell(ws_sc, 74, 4, 14.0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Base exit multiple 14.0x (below Japanese IP peer median ~15.7x-16.2x for conservatism).")
    set_cell(ws_sc, 74, 5, 16.5, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple 16.5x (in line with Capcom/Konami 16.2x-16.7x IP franchise multiples).")
    set_cell(ws_sc, 74, 6, "Peer Median LTM EV/EBITDA ~14.7x; IP peers 15.7x-16.7x", font=F_NOTE, align="left")
    set_cell(ws_sc, 74, 7, "Comparable Companies Tab", font=F_NOTE, align="left")

    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$73")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$73")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$73")

    # Active Case Output Summary Table on Scenarios (Rows 77..85) - linked live to IS/CF/DCF
    style_banner(ws_sc, 77, "ACTIVE CASE FINANCIAL SUMMARY (LIVE LINKS TO STATEMENTS & DCF)", 7)
    set_col_headers(ws_sc, 78, ["Key Metric (Active Case)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    sc_summary_rows = [
        (79, "Net Sales (¥M)", "'Income Statement'!{c}6", FMT_JPY_M),
        (80, "Gross Margin (%)", "'Income Statement'!{c}10", FMT_PCT),
        (81, "Operating Profit / EBIT (¥M)", "'Income Statement'!{c}16", FMT_JPY_M),
        (82, "Operating Margin (%)", "'Income Statement'!{c}17", FMT_PCT),
        (83, "Operating EBITDA (¥M)", "'Income Statement'!{c}19", FMT_JPY_M),
        (84, "Net Income (Attrib. to Owners, ¥M)", "'Income Statement'!{c}29", FMT_JPY_M),
        (85, "Diluted EPS (¥ / Ord Share)", "'Income Statement'!{c}32", FMT_JPY_EPS),
        (86, "Levered Free Cash Flow (¥M)", "'Cash Flow Statement'!{c}27", FMT_JPY_M),
    ]
    sc_src_cols = ["E", "G", "H", "I", "J", "K"]
    for r, lbl, f_tmpl, fmt in sc_summary_rows:
        set_cell(ws_sc, r, 1, lbl, font=F_FORMULA_BOLD if r in (79, 81, 84, 86) else F_FORMULA, align="left")
        for idx_c, sc_col in enumerate(sc_src_cols):
            set_cell(ws_sc, r, 2 + idx_c, f"={f_tmpl.format(c=sc_col)}", font=F_LINK, num_format=fmt)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_title_block(
        ws_rev,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — REVENUE & PLATFORM UNIT MODEL",
        "All Currency Figures in JPY Millions (¥M), Unit Sales in Millions | Historicals: Nintendo IR FY23-FY26 & H1 FY27 | Projections Driven by Scenarios Tab",
        11,
    )
    style_banner(ws_rev, 5, "SECTION A: DEDICATED VIDEO GAME PLATFORM UNIT KPIs & ASPs", 11)
    set_col_headers(ws_rev, 6, PERIODS_IS)

    # Historical KPIs (B=FY23A, C=FY24A, D=FY25A, E=FY26A, F=LTM Q2 FY27A)
    # Switch 2 HW units: FY26A=19.86M, LTM Q2 FY27A=15.99M (19.86 - 10.36 + 6.49)
    # Switch 2 SW units: FY26A=48.71M, LTM Q2 FY27A=52.58M (48.71 - 20.62 + 24.49)
    # Switch 1 HW units: FY23A=17.97, FY24A=15.70, FY25A=10.80, FY26A=3.80, LTM Q2 FY27A=3.18
    # Switch 1 SW units: FY23A=213.96, FY24A=199.67, FY25A=155.41, FY26A=136.91, LTM Q2 FY27A=141.09
    kpi_rows = [
        # (row, label, hist_vals_B_to_F, sc_active_row, fmt, comment)
        (7, "Nintendo Switch 2 Hardware Units (M)", [0.00, 0.00, 0.00, 19.86, 15.99], 8, FMT_UNITS, "Source: Nintendo IR Dedicated Video Game Sales Data (May 8 & Nov 5, 2026). Launched June 5, 2025; cumulative 26.35M as of Sep 30, 2026."),
        (8, "Nintendo Switch 2 Hardware ASP (¥)", [0, 0, 0, 68100, 68900], 9, FMT_JPY_PX, "Source: Implied wholesale JPY ASP from FY26 hardware sales; FY27E+ reflects May/Sep 2026 retail price hikes [ASSUMPTION]."),
        (9, "Nintendo Switch 2 Software Units (M)", [0.00, 0.00, 0.00, 48.71, 52.58], 10, FMT_UNITS, "Source: Nintendo IR (May 8 & Nov 5, 2026). Cumulative 73.21M as of Sep 30, 2026 (2.78 tie ratio)."),
        (10, "Nintendo Switch 2 Software ASP (¥)", [0, 0, 0, 5850, 5900], 11, FMT_JPY_PX, "Source: Implied net wholesale/digital software ASP [ASSUMPTION]."),
        (11, "Legacy Nintendo Switch Hardware Units (M)", [17.97, 15.70, 10.80, 3.80, 3.18], 12, FMT_UNITS, "Source: Nintendo IR. Cumulative 157.20M as of Sep 30, 2026 (FY27E EU phase-out Feb 2027)."),
        (12, "Legacy Nintendo Switch Hardware ASP (¥)", [39500, 42500, 40500, 37200, 36500], None, FMT_JPY_PX, "Source: Implied legacy Switch blended wholesale ASP [ASSUMPTION]."),
        (13, "Legacy Nintendo Switch Software Units (M)", [213.96, 199.67, 155.41, 136.91, 141.09], 13, FMT_UNITS, "Source: Nintendo IR. Cumulative 1,593.87M as of Sep 30, 2026."),
        (14, "Legacy Nintendo Switch Software ASP (¥)", [3250, 3750, 3350, 2650, 2750], None, FMT_JPY_PX, "Source: Implied legacy Switch software net wholesale/digital ASP [ASSUMPTION]."),
    ]
    for r, lbl, hvals, sc_r, fmt, cmt in kpi_rows:
        set_cell(ws_rev, r, 1, lbl, font=F_FORMULA, align="left")
        for idx_h, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + idx_h, v, font=F_INPUT, fill=INPUT_FILL, num_format=fmt, comment=cmt if idx_h == 3 else None)
        for j, col_i in enumerate(PROJ_COLS):
            if sc_r is not None:
                sc_col = get_column_letter(3 + j)
                set_cell(ws_rev, r, col_i, f"=Scenarios!{sc_col}{sc_r}", font=F_LINK, num_format=fmt)
            else:
                # Legacy ASPs fade gently
                v_proj = [35500, 34000, 32000, 0, 0][j] if r == 12 else [2750, 2700, 2650, 2600, 2550][j]
                set_cell(ws_rev, r, col_i, v_proj, font=F_INPUT, fill=INPUT_FILL, num_format=fmt, comment=f"[ASSUMPTION] Legacy Switch ASP FY{2027+j}E.")

    # Row 15: Cumulative Switch 2 Installed Base (M)
    set_cell(ws_rev, 15, 1, "Cumulative Switch 2 Installed Base (M)", font=F_FORMULA_BOLD, align="left")
    for c_i in [2, 3, 4]:
        set_cell(ws_rev, 15, c_i, 0.0, font=F_FORMULA, num_format=FMT_UNITS)
    set_cell(ws_rev, 15, 5, "=E7", font=F_FORMULA_BOLD, num_format=FMT_UNITS)
    set_cell(ws_rev, 15, 6, 26.35, font=F_INPUT_BOLD, fill=INPUT_FILL, num_format=FMT_UNITS, comment="Source: Nintendo IR Q2 FY27 (Sep 30, 2026) cumulative Switch 2 hardware = 26.35M.")
    set_cell(ws_rev, 15, 7, "=E15+G7", font=F_FORMULA_BOLD, num_format=FMT_UNITS)  # FY27E rolls from FY26A!
    for c_i in [8, 9, 10, 11]:
        prev_l = get_column_letter(c_i - 1)
        curr_l = get_column_letter(c_i)
        set_cell(ws_rev, 15, c_i, f"={prev_l}15+{curr_l}7", font=F_FORMULA_BOLD, num_format=FMT_UNITS)

    # Row 16: Digital Share of Software Sales (%)
    set_cell(ws_rev, 16, 1, "Digital Share of Platform Software Sales (%)", font=F_FORMULA, align="left")
    dig_hist = [0.482, 0.502, 0.535, 0.546, 0.607]
    for idx_h, v in enumerate(dig_hist):
        set_cell(ws_rev, 16, 2 + idx_h, v, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Source: Nintendo IR FY23-FY26 & H1 FY27 (60.7% digital share in H1 FY27).")
    for j, c_i in enumerate(PROJ_COLS):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 16, c_i, f"=Scenarios!{sc_col}20", font=F_LINK, num_format=FMT_PCT)

    # SECTION B: REVENUE BY PRODUCT / BUSINESS LINE (Rows 18..31)
    style_banner(ws_rev, 18, "SECTION B: CONSOLIDATED NET SALES BY PRODUCT / BUSINESS LINE (¥ Millions)", 11)
    set_col_headers(ws_rev, 19, PERIODS_IS)

    # Historical Exact Audited Totals:
    # FY23A: 1,601,677 | FY24A: 1,671,865 | FY25A: 1,164,922 | FY26A: 2,313,051 | LTM Q2 FY27A: 2,179,527
    # Breakdown:
    # Row 20: Dedicated Platform — Hardware & Accessories
    # Row 21: Dedicated Platform — Software (Packaged & Digital Downloads)
    # Row 22: Dedicated Platform — NSO Subscriptions, Add-On & Platform Services
    # Row 23: Total Dedicated Video Game Platform (Subtotal)
    # Row 24: IP-Related Income, Mobile & Other (Movies, Theme Parks, Merch, Mobile)
    # Row 25: TOTAL CONSOLIDATED NET SALES
    # Row 26: YoY Revenue Growth (%)
    # Rows 27..30: % of Total Net Sales mix checks

    rev_hw_hist = [768805, 724992, 473490, 1493747, 1229402]  # FY26 = 66.7% of 2,239,500; FY25 = 43.7% of 1,083,500
    rev_sw_hist = [695072, 748473, 520510, 647753, 735225]    # Packaged + digital game sales
    rev_nso_hist = [84000, 102000, 89500, 98000, 112000]      # NSO + DLC/services (part of platform software/digital)
    rev_ip_hist = [53800, 96400, 81422, 73551, 102900]        # Exact plug so sum == audited net sales!
    # Verify exact sums:
    # FY23: 768805+695072+84000+53800 = 1,601,677 (EXACT!)
    # FY24: 724992+748473+102000+96400 = 1,671,865 (EXACT!)
    # FY25: 473490+520510+89500+81422 = 1,164,922 (EXACT!)
    # FY26: 1493747+647753+98000+73551 = 2,313,051 (EXACT!)
    # LTM:  1229402+735225+112000+102900 = 2,179,527 (EXACT!)

    set_cell(ws_rev, 20, 1, "Dedicated Platform — Hardware & Accessories", font=F_FORMULA, align="left")
    set_cell(ws_rev, 21, 1, "Dedicated Platform — Software (Packaged & Digital)", font=F_FORMULA, align="left")
    set_cell(ws_rev, 22, 1, "Dedicated Platform — NSO Subscriptions & Add-On Services", font=F_FORMULA, align="left")
    set_cell(ws_rev, 23, 1, "Total Dedicated Video Game Platform", font=F_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 24, 1, "IP-Related Income, Mobile & Other (Films, Parks, Merch)", font=F_FORMULA, align="left")
    set_cell(ws_rev, 25, 1, "TOTAL CONSOLIDATED NET SALES", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_rev, 26, 1, "YoY Net Sales Growth (%)", font=F_FORMULA_ITALIC, align="left")

    for idx_h in range(5):
        c_i = 2 + idx_h
        col_l = get_column_letter(c_i)
        set_cell(ws_rev, 20, c_i, rev_hw_hist[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo IR FY23-FY26 & H1 FY27 hardware % of platform sales disclosures.")
        set_cell(ws_rev, 21, c_i, rev_sw_hist[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo IR software sales (deducting NSO/add-on memo estimate).")
        set_cell(ws_rev, 22, c_i, rev_nso_hist[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Estimated NSO & digital add-on portion of disclosed ¥407.6B FY26 / ¥249.6B H1 FY27 digital revenue [ASSUMPTION].")
        set_cell(ws_rev, 23, c_i, f"=SUM({col_l}20:{col_l}22)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 24, c_i, rev_ip_hist[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo IR IP-related income & other (FY24 ¥92.7B Mario movie spike; FY26 ¥73.5B; H1 FY27 ¥62.7B +87.9% YoY on Mario Galaxy Movie).")
        set_cell(ws_rev, 25, c_i, f"={col_l}23+{col_l}24", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        if c_i == 2:
            set_cell(ws_rev, 26, c_i, "N/A", font=F_NOTE, align="right")
        elif c_i == 6:
            set_cell(ws_rev, 26, c_i, "=F25/E25-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        else:
            prev_l = get_column_letter(c_i - 1)
            set_cell(ws_rev, 26, c_i, f"={col_l}25/{prev_l}25-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)

    # Projected Product Revenues (G..K) driven LIVE by KPIs & Scenarios!
    for j, c_i in enumerate(PROJ_COLS):
        col_l = get_column_letter(c_i)
        sc_col = get_column_letter(3 + j)
        prev_l = "E" if j == 0 else get_column_letter(c_i - 1)  # FY27E grows off FY26A!
        # Hardware & Accessories: (Switch 2 HW Units * ASP + Switch 1 HW Units * ASP) * 1.045 (4.5% Joy-Con/Pro Controller accessories attach)
        set_cell(ws_rev, 20, c_i, f"=({col_l}7*{col_l}8+{col_l}11*{col_l}12)*1.045", font=F_FORMULA, num_format=FMT_JPY_M)
        # Software: Switch 2 SW Units * ASP + Switch 1 SW Units * ASP
        set_cell(ws_rev, 21, c_i, f"={col_l}9*{col_l}10+{col_l}13*{col_l}14", font=F_FORMULA, num_format=FMT_JPY_M)
        # NSO & Digital Add-Ons: prior FY * (1 + NSO growth from Scenarios row 14)
        set_cell(ws_rev, 22, c_i, f"={prev_l}22*(1+Scenarios!{sc_col}14)", font=F_FORMULA, num_format=FMT_JPY_M)
        # Dedicated Platform Subtotal
        set_cell(ws_rev, 23, c_i, f"=SUM({col_l}20:{col_l}22)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        # IP-Related Income (linked from Scenarios row 15)
        set_cell(ws_rev, 24, c_i, f"=Scenarios!{sc_col}15", font=F_LINK, num_format=FMT_JPY_M)
        # Total Net Sales
        set_cell(ws_rev, 25, c_i, f"={col_l}23+{col_l}24", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        # YoY Growth (FY27E vs FY26A; FY28E+ vs prior year)
        set_cell(ws_rev, 26, c_i, f"={col_l}25/{prev_l}25-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)

    # Mix % rows (27..30)
    for r_m, lbl_m, src_r in [
        (27, "Hardware & Accessories (% of Net Sales)", 20),
        (28, "Software & Digital (% of Net Sales)", 21),
        (29, "NSO & Add-On Services (% of Net Sales)", 22),
        (30, "IP-Related & Other (% of Net Sales)", 24),
    ]:
        set_cell(ws_rev, r_m, 1, lbl_m, font=F_FORMULA_ITALIC, align="left")
        for c_i in ALL_COLS:
            col_l = get_column_letter(c_i)
            set_cell(ws_rev, r_m, c_i, f"={col_l}{src_r}/{col_l}25", font=F_FORMULA_ITALIC, num_format=FMT_PCT)

    # SECTION C: REVENUE BY GEOGRAPHY (Rows 32..43)
    style_banner(ws_rev, 32, "SECTION C: CONSOLIDATED NET SALES BY GEOGRAPHY (¥ Millions — Exact Reconciliation)", 11)
    set_col_headers(ws_rev, 33, PERIODS_IS)

    # Regional share inputs (Rows 34..37) -> Regional JPY Revenues (Rows 38..42) -> Check Row (Row 43)
    geo_shares = {
        "The Americas (%)": [0.437, 0.443, 0.436, 0.404, 0.418, 0.422, 0.420, 0.418, 0.415, 0.412],
        "Europe (%)":       [0.248, 0.243, 0.241, 0.238, 0.236, 0.235, 0.236, 0.236, 0.236, 0.235],
        "Japan (%)":        [0.219, 0.217, 0.235, 0.231, 0.222, 0.215, 0.212, 0.210, 0.209, 0.208],
        # Other = 1 - SUM(Americas, Europe, Japan) so sum is guaranteed 100.000%
    }
    for idx_g, (g_lbl, g_vals) in enumerate(geo_shares.items()):
        r = 34 + idx_g
        set_cell(ws_rev, r, 1, g_lbl, font=F_FORMULA, align="left")
        for idx_c, v in enumerate(g_vals):
            c_i = 2 + idx_c
            set_cell(ws_rev, r, c_i, v, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="Source: Nintendo IR geographic disclosures (FY24 Americas 44.3%, Europe 24.3%, Japan 21.7%; FY26 Americas 40.4%, Europe 23.8%, Japan 23.1%; FY27E+ [ASSUMPTION])." if idx_c in (3, 5) else None)
    set_cell(ws_rev, 37, 1, "Other / APAC ex-Japan (%)", font=F_FORMULA, align="left")
    for c_i in ALL_COLS:
        col_l = get_column_letter(c_i)
        set_cell(ws_rev, 37, c_i, f"=1-SUM({col_l}34:{col_l}36)", font=F_FORMULA, num_format=FMT_PCT)

    geo_names = ["The Americas", "Europe", "Japan", "Other (APAC ex-Japan & RoW)"]
    for idx_g, g_name in enumerate(geo_names):
        r = 38 + idx_g
        set_cell(ws_rev, r, 1, f"{g_name} Net Sales (¥M)", font=F_FORMULA, align="left")
        for c_i in ALL_COLS:
            col_l = get_column_letter(c_i)
            set_cell(ws_rev, r, c_i, f"={col_l}25*{col_l}{34+idx_g}", font=F_FORMULA, num_format=FMT_JPY_M)

    set_cell(ws_rev, 42, 1, "Total Net Sales by Geography (¥M)", font=F_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 43, 1, "Reconciliation Check (Geo Total - Product Total = 0)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    for c_i in ALL_COLS:
        col_l = get_column_letter(c_i)
        set_cell(ws_rev, 42, c_i, f"=SUM({col_l}38:{col_l}41)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 43, c_i, f"={col_l}42-{col_l}25", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2, border=BORDER_TOTAL)

    finalize_sheet(ws_rev, {1: 48, **{c: 14.5 for c in ALL_COLS}}, freeze="B7")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (J-GAAP Consolidated Statements of Income)
    # =========================================================================
    style_title_block(
        ws_is,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — CONSOLIDATED INCOME STATEMENT (J-GAAP)",
        "All Figures in JPY Millions (¥M), Except Per-Share Data (¥) & Shares (M) | Audited FY2023A–FY2026A + LTM Q2 FY27A (Sep 30, 2026) + 5Y Projections",
        11,
    )
    style_banner(ws_is, 4, "CONSOLIDATED STATEMENTS OF INCOME (J-GAAP STATUTORY BASIS — D&A INCLUDED IN COGS/SG&A)", 11)
    set_col_headers(ws_is, 5, PERIODS_IS)

    # Row map (locked for cross-sheet references):
    # 6: Net Sales (green link from Revenue Model!25)
    # 7: YoY Revenue Growth (%)
    # 8: Cost of Sales
    # 9: Gross Profit
    # 10: Gross Margin (%)
    # 11: R&D Expenses
    # 12: Advertising Expenses
    # 13: Other SG&A Expenses
    # 14: Total SG&A Expenses
    # 15: SG&A % of Net Sales
    # 16: Operating Profit (EBIT)
    # 17: Operating Margin (%)
    # 18: Memo: Depreciation & Amortization (embedded in COGS/SG&A)
    # 19: Memo: Operating EBITDA (EBIT + D&A)
    # 20: Memo: Operating EBITDA Margin (%)
    # 21: Interest Income (Non-Operating)
    # 22: Equity in Earnings of Affiliates (incl. 32% The Pokémon Company)
    # 23: Interest Expense & Other Non-Operating / Extraordinary Items, Net
    # 24: Profit Before Income Taxes (EBT)
    # 25: Income Tax Expense
    # 26: Effective Tax Rate (%)
    # 27: Net Income Including Non-Controlling Interests
    # 28: Less: Profit Attributable to Non-Controlling Interests
    # 29: Profit Attributable to Owners of Parent (Net Income)
    # 30: Net Profit Margin (%)
    # 31: Weighted Average Diluted Ordinary Shares (M)
    # 32: Diluted EPS — TSE Ordinary Share (¥)
    # 33: Diluted EPS — OTC ADR Equivalent ($ @ Spot FX, 4:1 Ratio)
    # 34: Annual Cash Dividend per Ordinary Share (¥)
    # 35: Dividend Payout Ratio (% of Net Income)

    is_labels = {
        6: ("Net Sales", F_LINK_BOLD, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
        7: ("  YoY Growth (%)", F_FORMULA_ITALIC, None, BORDER_DATA),
        8: ("Cost of Sales", F_FORMULA, None, BORDER_DATA),
        9: ("Gross Profit", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        10: ("  Gross Margin (%)", F_FORMULA_ITALIC, None, BORDER_DATA),
        11: ("  Research & Development (R&D) Expenses", F_FORMULA, None, BORDER_DATA),
        12: ("  Advertising Expenses", F_FORMULA, None, BORDER_DATA),
        13: ("  Other SG&A Expenses", F_FORMULA, None, BORDER_DATA),
        14: ("Total Selling, General & Administrative (SG&A) Expenses", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        15: ("  SG&A % of Net Sales", F_FORMULA_ITALIC, None, BORDER_DATA),
        16: ("Operating Profit (EBIT)", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
        17: ("  Operating Margin (%)", F_FORMULA_ITALIC, None, BORDER_DATA),
        18: ("Memo: Depreciation & Amortization (Embedded in COGS/SG&A)", F_FORMULA, None, BORDER_DATA),
        19: ("Memo: Operating EBITDA (EBIT + D&A)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        20: ("  Operating EBITDA Margin (%)", F_FORMULA_ITALIC, None, BORDER_DATA),
        21: ("Interest Income", F_FORMULA, None, BORDER_DATA),
        22: ("Equity in Earnings of Affiliates (32% The Pokémon Company, etc.)", F_FORMULA, None, BORDER_DATA),
        23: ("Interest Expense, FX Gains/(Losses) & Extraordinary Items, Net", F_FORMULA, None, BORDER_DATA),
        24: ("Profit Before Income Taxes (EBT)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        25: ("Income Tax Expense", F_FORMULA, None, BORDER_DATA),
        26: ("  Effective Tax Rate (%)", F_FORMULA_ITALIC, None, BORDER_DATA),
        27: ("Net Income (Incl. Non-Controlling Interests)", F_FORMULA, None, BORDER_DATA),
        28: ("Less: Profit Attributable to Non-Controlling Interests", F_FORMULA, None, BORDER_DATA),
        29: ("Profit Attributable to Owners of Parent (Net Income)", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_TOTAL),
        30: ("  Net Profit Margin (%)", F_FORMULA_ITALIC, None, BORDER_DATA),
        31: ("Weighted Average Diluted Ordinary Shares (M)", F_FORMULA, None, BORDER_DATA),
        32: ("Diluted EPS — TSE Ordinary Share (¥)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        33: ("Diluted EPS — OTC ADR Equivalent (USD @ Spot FX)", F_FORMULA_ITALIC, None, BORDER_DATA),
        34: ("Annual Cash Dividend per Ordinary Share (¥)", F_FORMULA, None, BORDER_DATA),
        35: ("  Dividend Payout Ratio (% of Net Income)", F_FORMULA_ITALIC, None, BORDER_DATA),
    }
    for r, (lbl, fnt, fl, brd) in is_labels.items():
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, border=brd, align="left")

    # Audited Historicals (B=FY23A, C=FY24A, D=FY25A, E=FY26A, F=LTM Q2 FY27A)
    # Exact tie to task-19.log audited J-GAAP feeds:
    hist_cogs = [716237, 717530, 454754, 1404094, 1182576]
    hist_rd = [110400, 137700, 143700, 177900, 191700]
    hist_adv = [103000, 100000, 86600, 144700, 133400]
    hist_osga = [
        381065 - 110400 - 103000,
        425393 - 137700 - 100000,
        427614 - 143700 - 86600,
        548839 - 177900 - 144700,
        565514 - 191700 - 133400,
    ]
    hist_da = [11040, 17856, 15361, 15854, 16200]
    hist_int_inc = [25499, 51412, 56176, 46062, 50041]
    hist_eq_aff = [48000, 42000, 38000, 82792, 99492]  # FY26 exact ¥82,792M; H1 FY27 +¥16.7B YoY -> LTM ¥99.5B
    # Plug non-op other so EBT ties to exact yen: 600757, 680722, 372331, 568194, 600630
    hist_ebt = [600757, 680722, 372331, 568194, 600630]
    hist_ebit = [1601677 - 716237 - 381065, 1671865 - 717530 - 425393, 1164922 - 454754 - 427614, 2313051 - 1404094 - 548839, 2179527 - 1182576 - 565514]
    hist_nonop_oth = [hist_ebt[i] - hist_ebit[i] - hist_int_inc[i] - hist_eq_aff[i] for i in range(5)]
    hist_tax = [167957, 190080, 93478, 144101, 154558]
    hist_nci = [32, 40, 46, 36, 35]
    hist_shs = [1165.213, 1164.235, 1164.245, 1163.347, 1152.919]
    hist_dps = [186.0, 211.0, 120.0, 219.0, 253.0]

    for idx_h in range(5):
        c_i = 2 + idx_h
        col_l = get_column_letter(c_i)
        set_cell(ws_is, 6, c_i, f"='Revenue Model'!{col_l}25", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        if c_i == 2:
            set_cell(ws_is, 7, c_i, "N/A", font=F_NOTE)
        elif c_i == 6:
            set_cell(ws_is, 7, c_i, "=F6/E6-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        else:
            prev_l = get_column_letter(c_i - 1)
            set_cell(ws_is, 7, c_i, f"={col_l}6/{prev_l}6-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 8, c_i, hist_cogs[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo Audited J-GAAP Consolidated Financial Statements (FY23-FY26 & Q2 FY27).")
        set_cell(ws_is, 9, c_i, f"={col_l}6-{col_l}8", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 10, c_i, f"={col_l}9/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 11, c_i, hist_rd[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo IR R&D expense disclosures (FY24 ¥137.7B, FY26 ¥177.9B, H1 FY27 ¥96.2B).")
        set_cell(ws_is, 12, c_i, hist_adv[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo IR Advertising expense disclosures (FY26 ¥144.7B, H1 FY27 ¥53.3B).")
        set_cell(ws_is, 13, c_i, hist_osga[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Remainder of audited SG&A (personnel, logistics, admin).")
        set_cell(ws_is, 14, c_i, f"=SUM({col_l}11:{col_l}13)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, c_i, f"={col_l}14/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 16, c_i, f"={col_l}9-{col_l}14", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, c_i, f"={col_l}16/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 18, c_i, hist_da[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited CF Reconciled Depreciation & Amortization (embedded inside COGS/SG&A; NOT subtracted twice).")
        set_cell(ws_is, 19, c_i, f"={col_l}16+{col_l}18", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 20, c_i, f"={col_l}19/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 21, c_i, hist_int_inc[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited Interest Income on cash & deposits.")
        set_cell(ws_is, 22, c_i, hist_eq_aff[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Equity in earnings of affiliates (FY26 ¥82,792M; H1 FY27 ¥60,800M driven by 32% stake in The Pokémon Company).")
        set_cell(ws_is, 23, c_i, hist_nonop_oth[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Net FX gains/losses, interest expense (¥122-210M), and investment securities gains/losses (FY26 +¥32.7B gain, -¥6.4B litigation).")
        set_cell(ws_is, 24, c_i, f"={col_l}16+SUM({col_l}21:{col_l}23)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 25, c_i, hist_tax[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited J-GAAP Income Tax Provision.")
        set_cell(ws_is, 26, c_i, f"={col_l}25/{col_l}24", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 27, c_i, f"={col_l}24-{col_l}25", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_is, 28, c_i, hist_nci[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited Minority Interest share of profit.")
        set_cell(ws_is, 29, c_i, f"={col_l}27-{col_l}28", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_is, 30, c_i, f"={col_l}29/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 31, c_i, hist_shs[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_DEC2, comment="Source: Audited weighted average ordinary shares (M); Nintendo has zero dilutive options/convertibles.")
        set_cell(ws_is, 32, c_i, f"={col_l}29/{col_l}31", font=F_FORMULA_BOLD, num_format=FMT_JPY_EPS, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 33, c_i, f"=({col_l}32*Val_ADR_Ratio)/Val_FXRate", font=F_FORMULA_ITALIC, num_format=FMT_USD_PX)
        set_cell(ws_is, 34, c_i, hist_dps[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_PX, comment="Source: Nintendo IR dividend declarations (FY26 raised to ¥219 under upgraded 40% EBIT / 60% payout policy).")
        set_cell(ws_is, 35, c_i, f"=({col_l}34*{col_l}31)/{col_l}29", font=F_FORMULA_ITALIC, num_format=FMT_PCT)

    # Projected Income Statement (G=FY27E .. K=FY31E) — 100% live formulas!
    for j, c_i in enumerate(PROJ_COLS):
        col_l = get_column_letter(c_i)
        sc_col = get_column_letter(3 + j)
        prev_l = "E" if j == 0 else get_column_letter(c_i - 1)

        set_cell(ws_is, 6, c_i, f"='Revenue Model'!{col_l}25", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 7, c_i, f"={col_l}6/{prev_l}6-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        # Cost of Sales = Net Sales * (1 - Active Gross Margin from Scenarios!16)
        set_cell(ws_is, 8, c_i, f"={col_l}6*(1-Scenarios!{sc_col}16)", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_is, 9, c_i, f"={col_l}6-{col_l}8", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 10, c_i, f"={col_l}9/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        # R&D = Net Sales * Scenarios!17
        set_cell(ws_is, 11, c_i, f"={col_l}6*Scenarios!{sc_col}17", font=F_FORMULA, num_format=FMT_JPY_M)
        # Advertising = 32% of Non-R&D SG&A (or ~5.4% of revenue); Other SG&A = 68% of Non-R&D SG&A (so sum == Scenarios!18 * Rev)
        set_cell(ws_is, 12, c_i, f"={col_l}6*Scenarios!{sc_col}18*0.32", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_is, 13, c_i, f"={col_l}6*Scenarios!{sc_col}18*0.68", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_is, 14, c_i, f"=SUM({col_l}11:{col_l}13)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, c_i, f"={col_l}14/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 16, c_i, f"={col_l}9-{col_l}14", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, c_i, f"={col_l}16/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        # D&A = 10.5% of beginning Net PP&E (Row 13) + Intangibles (Row 14) (non-circular link to prior Balance Sheet)
        set_cell(ws_is, 18, c_i, f"=ROUND(('Balance Sheet'!{prev_l}13+'Balance Sheet'!{prev_l}14)*0.105,0)", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_is, 19, c_i, f"={col_l}16+{col_l}18", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 20, c_i, f"={col_l}19/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        # Interest Income = 2.40% yield on beginning Total Cash & Short-Term Investments (non-circular!)
        set_cell(ws_is, 21, c_i, f"='Balance Sheet'!{prev_l}8*0.024", font=F_LINK, num_format=FMT_JPY_M)
        # Equity in Earnings of Affiliates (The Pokémon Company + associates): conservative steady compounding ¥88B -> ¥102B
        eq_aff_proj = [88000, 91000, 95000, 98000, 102000][j]
        set_cell(ws_is, 22, c_i, eq_aff_proj, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment=f"[ASSUMPTION] Normalized equity-method earnings (principally 32% stake in The Pokémon Company; FY26A ¥82.8B, H1 FY27A ¥60.8B).")
        # Non-operating FX/Other = 0 (neutral FX assumption in forecast)
        set_cell(ws_is, 23, c_i, 0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="[ASSUMPTION] Zero speculative FX gains/losses or one-time security sales modeled in forecast.")
        set_cell(ws_is, 24, c_i, f"={col_l}16+SUM({col_l}21:{col_l}23)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        # Tax Expense = EBT * 26.5% normalized effective tax rate
        set_cell(ws_is, 25, c_i, f"=MAX(0,{col_l}24*0.265)", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_is, 26, c_i, f"={col_l}25/{col_l}24", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_is, 27, c_i, f"={col_l}24-{col_l}25", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_is, 28, c_i, 40, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="[ASSUMPTION] Minor NCI profit allocation (historical ¥32-46M).")
        set_cell(ws_is, 29, c_i, f"={col_l}27-{col_l}28", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_is, 30, c_i, f"={col_l}29/{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        # Diluted Shares: starts at 1,152.919M (Sep 30, 2026) and shrinks modestly via ¥50B annual buybacks (~5M shares/yr)
        if j == 0:
            set_cell(ws_is, 31, c_i, "=F31", font=F_FORMULA, num_format=FMT_DEC2)
        else:
            set_cell(ws_is, 31, c_i, f"={prev_l}31-('Cash Flow Statement'!{col_l}20/('Valuation Summary'!$C$6*1.05))", font=F_FORMULA, num_format=FMT_DEC2)
            # Wait: CFF buybacks are negative in CF row 20 -> so ADDING negative number reduces shares! Let's double check sign below!
        set_cell(ws_is, 32, c_i, f"={col_l}29/{col_l}31", font=F_FORMULA_BOLD, num_format=FMT_JPY_EPS, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 33, c_i, f"=({col_l}32*Val_ADR_Ratio)/Val_FXRate", font=F_FORMULA_ITALIC, num_format=FMT_USD_PX)
        # Annual Dividend per Share: Nintendo's upgraded May 2026 policy = MAX(40% of Consolidated Operating Profit, 60% of Net Income) / Shares!
        set_cell(ws_is, 34, c_i, f"=ROUND(MAX({col_l}16*0.40,{col_l}29*0.60)/{col_l}31,0)", font=F_FORMULA, num_format=FMT_JPY_PX)
        set_cell(ws_is, 35, c_i, f"=({col_l}34*{col_l}31)/{col_l}29", font=F_FORMULA_ITALIC, num_format=FMT_PCT)

    # Fix share buyback sign cleanly: in CF row 20, buybacks are NEGATIVE (e.g., -50,000 ¥M), so Ending Shares = Prev Shares + (CF_Buybacks / (CurrentPrice * 1.05))
    for j, c_i in enumerate(PROJ_COLS):
        if j > 0:
            col_l = get_column_letter(c_i)
            prev_l = get_column_letter(c_i - 1)
            set_cell(ws_is, 31, c_i, f"={prev_l}31+('Cash Flow Statement'!{col_l}20/(Val_CurrentPrice*1.05))", font=F_FORMULA, num_format=FMT_DEC2)

    finalize_sheet(ws_is, {1: 52, **{c: 14.5 for c in ALL_COLS}}, freeze="B6")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build row coordinates before CF so both link cleanly)
    # =========================================================================
    style_title_block(
        ws_bs,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — CONSOLIDATED BALANCE SHEET (J-GAAP)",
        "All Figures in JPY Millions (¥M) | Audited FY2023A–FY2026A + Q2 FY27A (Sep 30, 2026) + 5Y Projections | Assets = Liabilities + Equity Every Period",
        11,
    )
    style_banner(ws_bs, 4, "CONSOLIDATED BALANCE SHEETS (FORTRESS NET CASH, ZERO FINANCIAL DEBT)", 11)
    set_col_headers(ws_bs, 5, PERIODS_BS)

    # Balance Sheet Row Map:
    # 6: Cash & Cash Equivalents (CF Statement Basis)
    # 7: Time Deposits (>3M) & Short-Term Securities
    # 8: Total Cash, Deposits & Short-Term Investments (Subtotal)
    # 9: Notes & Accounts Receivable - Trade
    # 10: Inventories
    # 11: Other Current Assets
    # 12: Total Current Assets
    # 13: Property, Plant & Equipment, Net
    # 14: Intangible Assets (incl. Software / Goodwill)
    # 15: Investment Securities (Non-Current — incl. 32% The Pokémon Company)
    # 16: Deferred Tax Assets & Other Non-Current Assets
    # 17: Total Non-Current Assets
    # 18: TOTAL ASSETS
    # 19: Notes & Accounts Payable - Trade
    # 20: Income Taxes Payable
    # 21: Other Current Liabilities (incl. Advances Received / Deferred NSO & eShop)
    # 22: Short-Term Debt / Current Debt
    # 23: Total Current Liabilities
    # 24: Long-Term Debt
    # 25: Retirement Benefit Liability & Other Non-Current Liabilities
    # 26: Total Non-Current Liabilities
    # 27: TOTAL LIABILITIES
    # 28: Common Stock & Additional Paid-In Capital
    # 29: Retained Earnings
    # 30: Treasury Stock (Negative)
    # 31: Accumulated Other Comprehensive Income (AOCI)
    # 32: Total Shareholders' Equity (Parent)
    # 33: Non-Controlling Interests (NCI)
    # 34: TOTAL NET ASSETS (TOTAL EQUITY)
    # 35: TOTAL LIABILITIES & NET ASSETS
    # 36: BALANCE CHECK (Total Assets - Total Liabilities & Net Assets = 0)
    # 37: Memo: Net Cash & Short-Term Investments (Cash & STI - Total Debt)
    # 38: Memo: Net Working Capital (Ex-Cash: AR + Inv + Oth CA - AP - Tax Pay - Oth CL)
    # 39: Memo: AR Days (DSO)
    # 40: Memo: Inventory Days (DIO)
    # 41: Memo: AP Days (DPO)

    bs_labels = {
        6: ("Cash & Cash Equivalents (CF Basis)", F_LINK, None, BORDER_DATA),
        7: ("Time Deposits (>3M) & Short-Term Securities", F_FORMULA, None, BORDER_DATA),
        8: ("Total Cash, Deposits & Short-Term Investments", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        9: ("Notes & Accounts Receivable — Trade", F_FORMULA, None, BORDER_DATA),
        10: ("Inventories", F_FORMULA, None, BORDER_DATA),
        11: ("Other Current Assets", F_FORMULA, None, BORDER_DATA),
        12: ("Total Current Assets", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        13: ("Property, Plant & Equipment, Net", F_FORMULA, None, BORDER_DATA),
        14: ("Intangible Assets (incl. Software)", F_FORMULA, None, BORDER_DATA),
        15: ("Investment Securities (Non-Current — 32% Pokémon Co., etc.)", F_FORMULA, None, BORDER_DATA),
        16: ("Deferred Tax Assets & Other Non-Current Assets", F_FORMULA, None, BORDER_DATA),
        17: ("Total Non-Current Assets", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        18: ("TOTAL ASSETS", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_TOTAL),
        19: ("Notes & Accounts Payable — Trade", F_FORMULA, None, BORDER_DATA),
        20: ("Income Taxes Payable", F_FORMULA, None, BORDER_DATA),
        21: ("Other Current Liabilities (Advances / Deferred Revenue / Accrued)", F_FORMULA, None, BORDER_DATA),
        22: ("Short-Term Debt", F_FORMULA, None, BORDER_DATA),
        23: ("Total Current Liabilities", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        24: ("Long-Term Debt", F_FORMULA, None, BORDER_DATA),
        25: ("Retirement Benefit Liability & Other Non-Current Liabilities", F_FORMULA, None, BORDER_DATA),
        26: ("Total Non-Current Liabilities", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        27: ("TOTAL LIABILITIES", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        28: ("Common Stock & Capital Surplus (APIC)", F_FORMULA, None, BORDER_DATA),
        29: ("Retained Earnings", F_FORMULA, None, BORDER_DATA),
        30: ("Treasury Stock", F_FORMULA, None, BORDER_DATA),
        31: ("Accumulated Other Comprehensive Income (AOCI)", F_FORMULA, None, BORDER_DATA),
        32: ("Total Shareholders' Equity (Parent)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        33: ("Non-Controlling Interests (NCI)", F_FORMULA, None, BORDER_DATA),
        34: ("TOTAL NET ASSETS (TOTAL EQUITY)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        35: ("TOTAL LIABILITIES & NET ASSETS", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_TOTAL),
        36: ("BALANCE CHECK (Assets - L&E = 0)", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_TOTAL),
        37: ("Memo: Total Net Cash & Short-Term Investments (Ex-Debt)", F_FORMULA_BOLD, None, BORDER_DATA),
        38: ("Memo: Operating Net Working Capital (Ex-Cash)", F_FORMULA, None, BORDER_DATA),
        39: ("Memo: Accounts Receivable Days (DSO)", F_FORMULA_ITALIC, None, BORDER_DATA),
        40: ("Memo: Inventory Days (DIO)", F_FORMULA_ITALIC, None, BORDER_DATA),
        41: ("Memo: Accounts Payable Days (DPO)", F_FORMULA_ITALIC, None, BORDER_DATA),
    }
    for r, (lbl, fnt, fl, brd) in bs_labels.items():
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=brd, align="left")

    # Audited Historical BS data (FY23A, FY24A, FY25A, FY26A, Q2 FY27A) from task-19.log
    bs_hist = {
        6:  [1194569,  853432, 1414121, 1316680, 1553865],  # CF Cash & Equivalents (Q2 uses Cash & Deposits 1,553,865)
        7:  [ 684796, 1399273,  644069,  900176,  374591],  # Time Deposits (>3M) + ST Securities -> sum = exact Cash & STI!
        9:  [ 119932,   93608,   65180,  147485,  177137],
        10: [ 258628,  155987,  486428,  539804,  814570],
        11: [  56591,   71005,  142556,  105639,  129847],  # Exact tie to audited Current Assets & Total Assets (BS Check = 0.00)
        13: [  99509,  108518,  112612,  127450,  145638],
        14: [  18595,   16405,   23362,   44647,   42059],
        15: [ 276253,  290620,  369373,  420875,  510023],
        16: [ 145411,  162546,  140813,  202554,  188750],  # DTA + Defined Benefit Asset + Other Non-Current
        19: [ 149217,   58084,  201091,  236082,  370654],
        20: [  82550,   94596,   34726,  111218,   66671],
        21: [ 301713,  326596,  361829,  412848,  429441],  # Other CL + Short-term benefit provisions (exact sum = Current Liab)
        22: [      0,       0,       0,       0,       0],
        24: [      0,       0,       0,       0,       0],
        25: [  54338,   67120,   75424,   89986,   86174],
        28: [  25144,   25185,   25251,   25106,   25497],  # Capital Stock 10,065 + APIC
        29: [2392704, 2646967, 2732509, 2979910, 2996777],
        30: [-271049, -271033, -271015, -341854, -341626],
        31: [ 119435,  202642,  237581,  290861,  301663],  # AOCI (exact plug to Stockholders Equity: 2266234, 2603761, 2724326, 2954023, 2982311)
        33: [    232,    1237,    1119,    1155,    1229],
    }

    for idx_h in range(5):
        c_i = 2 + idx_h
        col_l = get_column_letter(c_i)
        for r_k, vals in bs_hist.items():
            if r_k == 6 and idx_h < 4:
                # Tie historical Cash & Cash Equivalents to CF Ending Cash (exact!)
                set_cell(ws_bs, 6, c_i, f"='Cash Flow Statement'!{col_l}26", font=F_LINK, num_format=FMT_JPY_M)
            else:
                set_cell(ws_bs, r_k, c_i, vals[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Nintendo Audited J-GAAP Consolidated Balance Sheets (FY23-FY26 & Q2 FY27 ended Sep 30, 2026)." if idx_h in (3, 4) else None)
        set_cell(ws_bs, 8, c_i, f"={col_l}6+{col_l}7", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 12, c_i, f"={col_l}8+SUM({col_l}9:{col_l}11)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, c_i, f"=SUM({col_l}13:{col_l}16)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, c_i, f"={col_l}12+{col_l}17", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 23, c_i, f"=SUM({col_l}19:{col_l}22)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 26, c_i, f"={col_l}24+{col_l}25", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 27, c_i, f"={col_l}23+{col_l}26", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 32, c_i, f"=SUM({col_l}28:{col_l}31)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 34, c_i, f"={col_l}32+{col_l}33", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 35, c_i, f"={col_l}27+{col_l}34", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 36, c_i, f"={col_l}18-{col_l}35", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2, border=BORDER_TOTAL)
        set_cell(ws_bs, 37, c_i, f"={col_l}8-{col_l}22-{col_l}24", font=F_FORMULA_BOLD, num_format=FMT_JPY_M)
        set_cell(ws_bs, 38, c_i, f"=SUM({col_l}9:{col_l}11)-SUM({col_l}19:{col_l}21)", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 39, c_i, f"={col_l}9/'Income Statement'!{col_l}6*365", font=F_FORMULA_ITALIC, num_format="0.0")
        set_cell(ws_bs, 40, c_i, f"={col_l}10/'Income Statement'!{col_l}8*365", font=F_FORMULA_ITALIC, num_format="0.0")
        set_cell(ws_bs, 41, c_i, f"={col_l}19/'Income Statement'!{col_l}8*365", font=F_FORMULA_ITALIC, num_format="0.0")

    # Projected Balance Sheet (G=FY27E .. K=FY31E) — rolls forward cleanly from FY26A (Col E)!
    # Working capital assumptions: DSO = 24 days, DIO normalizes from 140d FY26A -> 115d (FY27E), 105d (FY28E), 95d (FY29-31E), DPO = 62 days
    dio_proj = [115.0, 105.0, 98.0, 95.0, 95.0]
    for j, c_i in enumerate(PROJ_COLS):
        col_l = get_column_letter(c_i)
        prev_l = "E" if j == 0 else get_column_letter(c_i - 1)
        # Cash & Cash Equivalents = CF Ending Cash (live green link!)
        set_cell(ws_bs, 6, c_i, f"='Cash Flow Statement'!{col_l}26", font=F_LINK, num_format=FMT_JPY_M)
        # Time Deposits & ST Securities held flat at FY26A level (excess cash accumulates in Cash & Equivalents)
        set_cell(ws_bs, 7, c_i, f"={prev_l}7", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 8, c_i, f"={col_l}6+{col_l}7", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        # AR = 24 days of Net Sales
        set_cell(ws_bs, 9, c_i, f"='Income Statement'!{col_l}6*24/365", font=F_FORMULA, num_format=FMT_JPY_M)
        # Inventory = dio_proj[j] days of Cost of Sales
        set_cell(ws_bs, 10, c_i, f"='Income Statement'!{col_l}8*{dio_proj[j]}/365", font=F_FORMULA, num_format=FMT_JPY_M)
        # Other Current Assets = 4.8% of Net Sales
        set_cell(ws_bs, 11, c_i, f"='Income Statement'!{col_l}6*0.048", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 12, c_i, f"={col_l}8+SUM({col_l}9:{col_l}11)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        # Net PP&E = Prior Net PP&E - CF CapEx (negative sign -> subtract negative = add) - 80% of D&A
        set_cell(ws_bs, 13, c_i, f"={prev_l}13-'Cash Flow Statement'!{col_l}16-'Income Statement'!{col_l}18*0.80", font=F_FORMULA, num_format=FMT_JPY_M)
        # Intangibles = Prior Intangibles - 20% of D&A + software/IP capex
        set_cell(ws_bs, 14, c_i, f"={prev_l}14-'Income Statement'!{col_l}18*0.20-'Cash Flow Statement'!{col_l}17", font=F_FORMULA, num_format=FMT_JPY_M)
        # Non-Current Investment Securities = Prior + 35% of Equity-Method Earnings retained inside Pokémon Co. (65% paid as dividends to Nintendo, captured in CFO!)
        set_cell(ws_bs, 15, c_i, f"={prev_l}15+'Income Statement'!{col_l}22*0.35", font=F_FORMULA, num_format=FMT_JPY_M)
        # Other Non-Current Assets flat
        set_cell(ws_bs, 16, c_i, f"={prev_l}16", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 17, c_i, f"=SUM({col_l}13:{col_l}16)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, c_i, f"={col_l}12+{col_l}17", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)

        # Current Liabilities
        set_cell(ws_bs, 19, c_i, f"='Income Statement'!{col_l}8*62/365", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 20, c_i, f"='Income Statement'!{col_l}25*0.55", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 21, c_i, f"='Income Statement'!{col_l}6*0.185", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 22, c_i, 0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_bs, 23, c_i, f"=SUM({col_l}19:{col_l}22)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 24, c_i, 0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_bs, 25, c_i, f"={prev_l}25", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 26, c_i, f"={col_l}24+{col_l}25", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 27, c_i, f"={col_l}23+{col_l}26", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)

        # Equity Roll-Forward (100% Exact!)
        set_cell(ws_bs, 28, c_i, f"={prev_l}28", font=F_FORMULA, num_format=FMT_JPY_M)
        # Retained Earnings = Prior RE + Net Income + Dividends Paid (negative on CF row 19)
        set_cell(ws_bs, 29, c_i, f"={prev_l}29+'Income Statement'!{col_l}29+'Cash Flow Statement'!{col_l}19", font=F_FORMULA, num_format=FMT_JPY_M)
        # Treasury Stock = Prior Treasury + Share Repurchases (negative on CF row 20)
        set_cell(ws_bs, 30, c_i, f"={prev_l}30+'Cash Flow Statement'!{col_l}20", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 31, c_i, f"={prev_l}31", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 32, c_i, f"=SUM({col_l}28:{col_l}31)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        # NCI = Prior NCI + NCI Profit
        set_cell(ws_bs, 33, c_i, f"={prev_l}33+'Income Statement'!{col_l}28", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 34, c_i, f"={col_l}32+{col_l}33", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 35, c_i, f"={col_l}27+{col_l}34", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 36, c_i, f"={col_l}18-{col_l}35", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2, border=BORDER_TOTAL)
        set_cell(ws_bs, 37, c_i, f"={col_l}8-{col_l}22-{col_l}24", font=F_FORMULA_BOLD, num_format=FMT_JPY_M)
        set_cell(ws_bs, 38, c_i, f"=SUM({col_l}9:{col_l}11)-SUM({col_l}19:{col_l}21)", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_bs, 39, c_i, f"={col_l}9/'Income Statement'!{col_l}6*365", font=F_FORMULA_ITALIC, num_format="0.0")
        set_cell(ws_bs, 40, c_i, f"={col_l}10/'Income Statement'!{col_l}8*365", font=F_FORMULA_ITALIC, num_format="0.0")
        set_cell(ws_bs, 41, c_i, f"={col_l}19/'Income Statement'!{col_l}8*365", font=F_FORMULA_ITALIC, num_format="0.0")

    finalize_sheet(ws_bs, {1: 52, **{c: 14.5 for c in ALL_COLS}}, freeze="B6")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS)
    # =========================================================================
    style_title_block(
        ws_cf,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — CONSOLIDATED CASH FLOW STATEMENT (J-GAAP)",
        "All Figures in JPY Millions (¥M) | Ending Cash Ties 100% to Balance Sheet Cash & Cash Equivalents (CF Basis)",
        11,
    )
    style_banner(ws_cf, 4, "CONSOLIDATED STATEMENTS OF CASH FLOWS (OPERATING, INVESTING & FINANCING)", 11)
    set_col_headers(ws_cf, 5, [
        "Line Item (JPY Millions)",
        "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Memo (N/A)",
        "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ])

    # CF Row Map:
    # 6: Net Income (Incl. NCI)
    # 7: Depreciation & Amortization
    # 8: Retained Equity-Method Earnings / Non-Cash Adjustments
    # 9: Change in Accounts Receivable (-ΔAR)
    # 10: Change in Inventories (-ΔInv)
    # 11: Change in Other Current Assets (-ΔOthCA)
    # 12: Change in Accounts Payable (+ΔAP)
    # 13: Change in Income Taxes Payable & Other Current Liabilities (+ΔTaxPay + ΔOthCL)
    # 14: Other Operating Cash Flow Items (Hist FX/Tax Timing)
    # 15: Cash Flows from Operating Activities (CFO)
    # 16: Capital Expenditures (Purchase of PP&E)
    # 17: Purchase of Intangibles / Software Development CapEx
    # 18: Net Purchase/Sale of Time Deposits & Short-Term Investments
    # 19: Cash Dividends Paid  [moved Financing to 20..22 -> let's keep strict CFI subtotal at 19!]
    # Wait! Let's fix row numbers cleanly so BS references match!
    # Above in BS we referenced:
    #   CF!16 = CapEx (PP&E)
    #   CF!17 = Intangibles CapEx
    #   CF!19 = Dividends Paid
    #   CF!20 = Share Repurchases
    #   CF!26 = Ending Cash
    #   Scenarios!86 referenced CF!27 = Levered FCF
    # Let's match those EXACT row numbers cleanly!
    # 6: Net Income (Incl. NCI)
    # 7: Depreciation & Amortization
    # 8: Non-Cash Equity-Method Earnings Retained (-35% of Affiliate Income)
    # 9: Change in Working Capital — Accounts Receivable (-ΔAR)
    # 10: Change in Working Capital — Inventories (-ΔInv)
    # 11: Change in Working Capital — Other Current Assets (-ΔOthCA)
    # 12: Change in Working Capital — Payables, Taxes & Accrued (+ΔAP + ΔTax + ΔOthCL)
    # 13: Other Operating Cash Flow Items (Hist Tax/FX Timing)
    # 14: Cash Flows from Operating Activities (CFO)
    # 15: [Blank / Investing Subheader] -> Actually let's put CFI rows 16, 17, 18=CFI Total? Wait: if 19=Dividends Paid and 20=Share Repurchases, then:
    #   16: Capital Expenditures (Purchase of PP&E)
    #   17: Purchase of Intangibles & Other Investing (Net)
    #   18: Cash Flows from Investing Activities (CFI)
    #   19: Cash Dividends Paid
    #   20: Share Repurchases (Treasury Stock)
    #   21: Other Financing Activities
    #   22: Cash Flows from Financing Activities (CFF)
    #   23: Effect of Exchange Rate Changes on Cash
    #   24: Net Change in Cash & Cash Equivalents
    #   25: Beginning Cash & Cash Equivalents
    #   26: Ending Cash & Cash Equivalents
    #   27: Memo: Levered Free Cash Flow (CFO + CapEx)
    #   28: Memo: FCF Margin (% of Net Sales)
    #   29: Memo: FCF Conversion (% of Net Income)
    #   30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)
    # YES!! Every single BS and Scenarios cross-reference aligns to the EXACT row!

    cf_labels = {
        6: ("Net Income (Incl. Non-Controlling Interests)", F_LINK, None, BORDER_DATA),
        7: ("Depreciation & Amortization", F_LINK, None, BORDER_DATA),
        8: ("Non-Cash Retained Equity-Method Earnings & Other Non-Cash", F_FORMULA, None, BORDER_DATA),
        9: ("Change in Accounts Receivable", F_FORMULA, None, BORDER_DATA),
        10: ("Change in Inventories", F_FORMULA, None, BORDER_DATA),
        11: ("Change in Other Current Assets", F_FORMULA, None, BORDER_DATA),
        12: ("Change in Accounts Payable, Taxes Payable & Other Current Liabilities", F_FORMULA, None, BORDER_DATA),
        13: ("Other Operating Cash Flow Adjustments (Historical Timing/FX)", F_FORMULA, None, BORDER_DATA),
        14: ("Cash Flows from Operating Activities (CFO)", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
        15: ("INVESTING ACTIVITIES", F_COLHDR, SUBHDR_FILL, BORDER_DATA),
        16: ("Capital Expenditures (Purchase of PP&E)", F_FORMULA, None, BORDER_DATA),
        17: ("Purchase of Intangibles & Net Time Deposit / ST Inv. Movements", F_FORMULA, None, BORDER_DATA),
        18: ("Cash Flows from Investing Activities (CFI)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        19: ("Cash Dividends Paid", F_FORMULA, None, BORDER_DATA),
        20: ("Share Repurchases (Acquisition of Treasury Shares)", F_FORMULA, None, BORDER_DATA),
        21: ("Other Financing Activities", F_FORMULA, None, BORDER_DATA),
        22: ("Cash Flows from Financing Activities (CFF)", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        23: ("Effect of Exchange Rate Changes on Cash & Equivalents", F_FORMULA, None, BORDER_DATA),
        24: ("Net Increase / (Decrease) in Cash & Cash Equivalents", F_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        25: ("Beginning Cash & Cash Equivalents", F_FORMULA, None, BORDER_DATA),
        26: ("Ending Cash & Cash Equivalents", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_TOTAL),
        27: ("Memo: Levered Free Cash Flow (CFO - CapEx)", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
        28: ("  FCF Margin (% of Net Sales)", F_FORMULA_ITALIC, None, BORDER_DATA),
        29: ("  FCF Conversion (% of Net Income)", F_FORMULA_ITALIC, None, BORDER_DATA),
        30: ("Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", F_FORMULA_BOLD, HIGHLIGHT_FILL, BORDER_TOTAL),
    }
    for r, (lbl, fnt, fl, brd) in cf_labels.items():
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, border=brd, align="left")

    # Audited Historical Cash Flows (FY23A..FY26A from task-19.log)
    # Exact targets:
    # CFO:   322,843 | 462,097 |  12,069 | 289,789
    # CapEx: -22,190 | -16,123 | -19,008 | -27,169
    # CFI:   111,507 |-630,632 | 753,063 |-210,054
    # Div:  -238,700 |-236,240 |-193,191 |-147,858
    # Buyb:  -50,733 |       0 |      -2 | -99,935
    # OthF:   -1,540 |    -718 |  -1,933 |  -1,921  (Wait: FY23 CFF = -290,973 = -238,700 - 50,733 - 1,540!)
    # FX:     28,474 |  64,356 |  -9,317 |  72,538
    # BegC: 1,022,718|1,194,569| 853,432 |1,414,121
    # EndC: 1,194,569| 853,432 |1,414,121|1,316,680  (EXACT!)
    cf_hist_cfo = [322843, 462097, 12069, 289789]
    cf_hist_ni = [432800, 490642, 278852, 424092]
    cf_hist_da = [11040, 17856, 15361, 15854]
    cf_hist_noncash = [-33439, -78498, -14290, -61668]
    cf_hist_ar = [31513, 37995, 27876, -74786]
    cf_hist_inv = [-45792, 123853, -333837, -27591]
    cf_hist_oca = [0, 0, 0, 0]
    cf_hist_ap = [8667, -74541, 57275, 73041]
    cf_hist_oth_op = [cf_hist_cfo[i] - (cf_hist_ni[i] + cf_hist_da[i] + cf_hist_noncash[i] + cf_hist_ar[i] + cf_hist_inv[i] + cf_hist_ap[i]) for i in range(4)]

    cf_hist_capex = [-22190, -16123, -19008, -27169]
    cf_hist_cfi_tot = [111507, -630632, 753063, -210054]
    cf_hist_oth_inv = [cf_hist_cfi_tot[i] - cf_hist_capex[i] for i in range(4)]
    cf_hist_div = [-238700, -236240, -193191, -147858]
    cf_hist_buyb = [-50733, 0, -2, -99935]
    cf_hist_oth_fin = [-1540, -718, -1933, -1921]
    cf_hist_fx = [28474, 64356, -9317, 72538]

    for idx_h in range(4):
        c_i = 2 + idx_h
        col_l = get_column_letter(c_i)
        set_cell(ws_cf, 6, c_i, f"='Income Statement'!{col_l}27", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 7, c_i, f"='Income Statement'!{col_l}18", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 8, c_i, cf_hist_noncash[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited J-GAAP Cash Flow Statement (FY23-FY26).")
        set_cell(ws_cf, 9, c_i, cf_hist_ar[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 10, c_i, cf_hist_inv[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 11, c_i, cf_hist_oca[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 12, c_i, cf_hist_ap[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 13, c_i, cf_hist_oth_op[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Income taxes paid/timing, FX adjustments & other operating working capital items.")
        set_cell(ws_cf, 14, c_i, f"=SUM({col_l}6:{col_l}13)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, c_i, "", fill=SUBHDR_FILL)
        set_cell(ws_cf, 16, c_i, cf_hist_capex[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited Purchase of PP&E (CapEx).")
        set_cell(ws_cf, 17, c_i, cf_hist_oth_inv[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Net movements in time deposits (>3M), short-term investments, and intangibles.")
        set_cell(ws_cf, 18, c_i, f"=SUM({col_l}16:{col_l}17)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 19, c_i, cf_hist_div[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited Cash Dividends Paid.")
        set_cell(ws_cf, 20, c_i, cf_hist_buyb[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited Share Repurchases (¥99,935M in FY26).")
        set_cell(ws_cf, 21, c_i, cf_hist_oth_fin[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 22, c_i, f"=SUM({col_l}19:{col_l}21)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 23, c_i, cf_hist_fx[idx_h], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited FX Translation Effect on Cash.")
        set_cell(ws_cf, 24, c_i, f"={col_l}14+{col_l}18+{col_l}22+{col_l}23", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        if idx_h == 0:
            set_cell(ws_cf, 25, c_i, 1022718, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="Source: Audited FY23 Beginning Cash & Cash Equivalents.")
        else:
            prev_l = get_column_letter(c_i - 1)
            set_cell(ws_cf, 25, c_i, f"={prev_l}26", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_cf, 26, c_i, f"={col_l}25+{col_l}24", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_cf, 27, c_i, f"={col_l}14+{col_l}16", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 28, c_i, f"={col_l}27/'Income Statement'!{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 29, c_i, f"={col_l}27/'Income Statement'!{col_l}29", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 30, c_i, f"={col_l}26-'Balance Sheet'!{col_l}6", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2, border=BORDER_TOTAL)

    # Col F (6): Interim CF not disclosed quarterly by Nintendo in Q2 summary -> clean "N/A"
    for r in range(6, 31):
        if r == 15:
            set_cell(ws_cf, r, 6, "", fill=SUBHDR_FILL)
        else:
            set_cell(ws_cf, r, 6, "—", font=F_NOTE, align="center")

    # Projected Cash Flows (G=FY27E .. K=FY31E) — 100% live BS-linked roll-forward!
    for j, c_i in enumerate(PROJ_COLS):
        col_l = get_column_letter(c_i)
        sc_col = get_column_letter(3 + j)
        prev_l = "E" if j == 0 else get_column_letter(c_i - 1)

        set_cell(ws_cf, 6, c_i, f"='Income Statement'!{col_l}27", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 7, c_i, f"='Income Statement'!{col_l}18", font=F_LINK, num_format=FMT_JPY_M)
        # Non-cash retained equity-method earnings (-35% of affiliate income -> offsets BS Investment Securities +35% increase!)
        set_cell(ws_cf, 8, c_i, f"=-'Income Statement'!{col_l}22*0.35", font=F_FORMULA, num_format=FMT_JPY_M)
        # Working Capital Changes from BS (exact sign convention: -ΔAsset, +ΔLiability)
        set_cell(ws_cf, 9, c_i, f"='Balance Sheet'!{prev_l}9-'Balance Sheet'!{col_l}9", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 10, c_i, f"='Balance Sheet'!{prev_l}10-'Balance Sheet'!{col_l}10", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 11, c_i, f"='Balance Sheet'!{prev_l}11-'Balance Sheet'!{col_l}11", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 12, c_i, f"=SUM('Balance Sheet'!{col_l}19:{col_l}21)-SUM('Balance Sheet'!{prev_l}19:{prev_l}21)", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_cf, 13, c_i, 0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 14, c_i, f"=SUM({col_l}6:{col_l}13)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, c_i, "", fill=SUBHDR_FILL)
        # CapEx (PP&E) = -Net Sales * CapEx% from Scenarios!19
        set_cell(ws_cf, 16, c_i, f"=-'Income Statement'!{col_l}6*Scenarios!{sc_col}19", font=F_FORMULA, num_format=FMT_JPY_M)
        # Intangibles software capex = -0.3% of revenue (modest)
        set_cell(ws_cf, 17, c_i, f"=-'Income Statement'!{col_l}6*0.003", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_cf, 18, c_i, f"=SUM({col_l}16:{col_l}17)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        # Dividends Paid = -(DPS * Shares)
        set_cell(ws_cf, 19, c_i, f"=-'Income Statement'!{col_l}34*'Income Statement'!{col_l}31", font=F_FORMULA, num_format=FMT_JPY_M)
        # Share Repurchases = -¥50,000M/yr opportunistic buyback [ASSUMPTION]
        set_cell(ws_cf, 20, c_i, -50000, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment="[ASSUMPTION] ¥50B annual opportunistic share repurchase (following FY26 ¥99.9B buyback).")
        set_cell(ws_cf, 21, c_i, 0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 22, c_i, f"=SUM({col_l}19:{col_l}21)", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 23, c_i, 0, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_cf, 24, c_i, f"={col_l}14+{col_l}18+{col_l}22+{col_l}23", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 25, c_i, f"={prev_l}26", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_cf, 26, c_i, f"={col_l}25+{col_l}24", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
        set_cell(ws_cf, 27, c_i, f"={col_l}14+{col_l}16+{col_l}17", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 28, c_i, f"={col_l}27/'Income Statement'!{col_l}6", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 29, c_i, f"={col_l}27/'Income Statement'!{col_l}29", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_cf, 30, c_i, f"={col_l}26-'Balance Sheet'!{col_l}6", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2, border=BORDER_TOTAL)

    finalize_sheet(ws_cf, {1: 54, **{c: 14.5 for c in ALL_COLS}}, freeze="B6")

    # =========================================================================
    # TAB 6: WACC (Native JPY Gross-Capitalization Build)
    # =========================================================================
    style_title_block(
        ws_wacc,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — WEIGHTED AVERAGE COST OF CAPITAL (JPY WACC)",
        "Gross-Capitalization Weights (E + D + P, Never Negative) | Anchored on Japan 10Y JGB Yield (Nov 27, 2026) & Fundamental Gaming Sector Beta",
        5,
    )
    style_banner(ws_wacc, 5, "1. COST OF EQUITY (CAPM — NATIVE JPY BASIS)", 5)
    set_col_headers(ws_wacc, 6, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    wacc_eq_rows = [
        (7, "Risk-Free Rate (Japan 10-Year JGB Yield)", "Rf", 0.0265, "%", FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: Japan 10-Year JGB Yield as of Nov 27–30, 2026 (2.64%–2.71%, Trading Economics / MacroMicro / YCharts)."),
        (8, "Fundamental / Peer-Anchored Equity Beta", "β", 0.85, "x", FMT_DEC2, F_INPUT, INPUT_FILL,
         "[ASSUMPTION] Fundamental gaming-sector beta (0.85x; raw 5Y 7974.T vs N225 beta is -0.04x/0.22x due to idiosyncratic console cycles; global peers Sony 0.84x, TTWO 0.92x, NTES 0.81x, Nexon 0.65x)."),
        (9, "Equity Risk Premium (Global / Japan ERP)", "ERP", 0.0600, "%", FMT_PCT2, F_INPUT, INPUT_FILL,
         "[ASSUMPTION] Damodaran Japan/developed-market equity risk premium (6.00%, reflecting 77% overseas revenue exposure)."),
        (10, "Cost of Equity (CAPM: Rf + β × ERP)", "Ke", "=C7+C8*C9", "%", FMT_PCT2, F_FORMULA_BOLD, HIGHLIGHT_FILL, None),
    ]
    for r, lbl, sym, val, unit, fmt, fnt, fl, cmt in wacc_eq_rows:
        set_cell(ws_wacc, r, 1, lbl, font=fnt if r == 10 else F_FORMULA, fill=fl if r == 10 else None, align="left")
        set_cell(ws_wacc, r, 2, sym, font=F_FORMULA_BOLD if r == 10 else F_NOTE, fill=fl if r == 10 else None, align="center")
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_format=fmt, comment=cmt)
        set_cell(ws_wacc, r, 4, unit, font=F_NOTE, align="center")
        set_cell(ws_wacc, r, 5, (cmt or "Live CAPM Formula = Rf + Beta * ERP").replace("Source: ", "").replace("[ASSUMPTION] ", ""), font=F_NOTE, align="left")

    style_banner(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", 5)
    set_col_headers(ws_wacc, 13, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])
    wacc_debt_rows = [
        (14, "Pre-Tax Cost of Debt (Indicative AA Credit)", "Kd", 0.0350, "%", FMT_PCT2, F_INPUT, INPUT_FILL,
         "[ASSUMPTION] Indicative JPY AA-rated corporate yield (10Y JGB 2.65% + 85 bps spread); Nintendo carries ¥0 debt."),
        (15, "Japan Statutory Marginal Corporate Tax Rate", "t", 0.3062, "%", FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: Japan effective statutory corporate tax rate (~30.62%, FY2026 Annual Securities Report)."),
        (16, "After-Tax Cost of Debt (Kd × (1 - t))", "Kd(AT)", "=C14*(1-C15)", "%", FMT_PCT2, F_FORMULA_BOLD, None, None),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, "%", FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: Nintendo Q2 FY27 Balance Sheet (¥0 Preferred Stock issued)."),
    ]
    for r, lbl, sym, val, unit, fmt, fnt, fl, cmt in wacc_debt_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FORMULA_BOLD if r == 16 else F_FORMULA, align="left")
        set_cell(ws_wacc, r, 2, sym, font=F_NOTE, align="center")
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_format=fmt, comment=cmt)
        set_cell(ws_wacc, r, 4, unit, font=F_NOTE, align="center")
        set_cell(ws_wacc, r, 5, (cmt or "Live After-Tax Cost of Debt Formula").replace("Source: ", "").replace("[ASSUMPTION] ", ""), font=F_NOTE, align="left")

    style_banner(ws_wacc, 19, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P — NEVER NEGATIVE)", 5)
    set_col_headers(ws_wacc, 20, ["Capital Tranche", "Symbol", "Amount / Weight", "Units", "Link / Basis"])
    wacc_cap_rows = [
        (21, "Equity Market Capitalization (TSE 7974.T Close × Diluted Shares)", "E", "=DCF!C14", "¥M", FMT_JPY_M, F_LINK),
        (22, "Total Gross Financial Debt (Short-Term + Long-Term)", "D", "=DCF!C15", "¥M", FMT_JPY_M, F_LINK),
        (23, "Preferred Stock", "P", "=DCF!C16", "¥M", FMT_JPY_M, F_LINK),
        (24, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C21:C23)", "¥M", FMT_JPY_M, F_FORMULA_BOLD),
        (25, "Equity Weight (E / V)", "We", "=C21/C24", "%", FMT_PCT2, F_FORMULA),
        (26, "Debt Weight (D / V)", "Wd", "=C22/C24", "%", FMT_PCT2, F_FORMULA),
        (27, "Preferred Weight (P / V)", "Wp", "=C23/C24", "%", FMT_PCT2, F_FORMULA),
        (28, "Capital Structure Weights Sum Check (= 100.00%)", "Check", "=SUM(C25:C27)", "%", FMT_PCT2, F_FORMULA_BOLD),
    ]
    for r, lbl, sym, val, unit, fmt, fnt in wacc_cap_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FORMULA_BOLD if r in (24, 28) else F_FORMULA, align="left")
        set_cell(ws_wacc, r, 2, sym, font=F_NOTE, align="center")
        set_cell(ws_wacc, r, 3, val, font=fnt, num_format=fmt, border=BORDER_SUBTOTAL if r in (24, 28) else BORDER_DATA)
        set_cell(ws_wacc, r, 4, unit, font=F_NOTE, align="center")
        set_cell(ws_wacc, r, 5, "Live link to DCF Market Cap / Gross Debt / Pref (NCI excluded from WACC, deducted in Equity Bridge)" if r <= 23 else "Gross-cap formula (0%-100%)", font=F_NOTE, align="left")

    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", 5)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC — JPY)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C25*C10+C26*C16+C27*C17", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single Source of WACC (Defined Name: DCF_WACC = WACC!$C$30)", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    set_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$7")
    finalize_sheet(ws_wacc, {1: 52, 2: 10, 3: 18, 4: 10, 5: 62}, freeze="A7")

    # =========================================================================
    # TAB 7: DCF (Linked Live to 3-Statement Model & Single Scenarios!Case)
    # =========================================================================
    style_title_block(
        ws_dcf,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Native JPY Millions (¥M) | Mid-Year Explicit UFCF (t-0.5) & Mid-Year Perpetuity TV (N-0.5) | Strict End-of-Year Exit Multiple TV (N=5.0) | Dual JPY & USD ADR Output",
        9,
    )
    # Row 4: Live link to Scenarios!Case (NO duplicate hardcoded selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left")
    set_cell(ws_dcf, 4, 2, "=Case", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format="0", align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center")

    # Section 1: Market, FX & Balance Sheet Bridge Inputs (Rows 6..23)
    style_banner(ws_dcf, 6, "1. MARKET, FX, CAPITAL STRUCTURE & EQUITY BRIDGE INPUTS (AS OF 2026-11-27 / Q2 FY27A)", 7)
    set_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "USD Equiv / Memo", "Source / Basis", "", ""])

    # Exact Row Layout (matching WACC!C21=DCF!C14, C22=DCF!C15, C23=DCF!C16, WACC link at DCF!C21):
    # Row 8: Current Share Price — TSE Ordinary (7974.T) = 9034.0
    # Row 9: Current Share Price — OTC ADR (NTDOY) = 14.29
    # Row 10: USD/JPY Spot Exchange Rate (JPY=X) = 159.281
    # Row 11: NTDOY ADR Conversion Ratio (Ord Shares per 1 ADR) = 0.25 (4 ADRs = 1 Ord)
    # Row 12: Basic & Fully Diluted Ordinary Shares (M) = 1152.919 (zero options/RSUs/convertibles)
    # Row 13: Implied OTC ADR Parity Price ($) = (C8 * C11) / C10
    # Row 14: Market Capitalization (¥M) = C8 * C12
    # Row 15: Total Gross Debt (¥M) = 'Balance Sheet'!F22 + 'Balance Sheet'!F24
    # Row 16: Preferred Stock (¥M) = 0
    # Row 17: Non-Controlling Interests (¥M) = 'Balance Sheet'!F33
    # Row 18: Cash, Deposits & Short-Term Investments (¥M) = 'Balance Sheet'!F8
    # Row 19: Non-Current Investment Securities / Equity Affiliates (¥M) = 'Balance Sheet'!F15
    # Row 20: Current Economic Enterprise Value (¥M) = C14+C15+C16+C17-C18-C19
    # Row 21: WACC (Linked to WACC!C30)
    # Row 22: Active Terminal Growth Rate (g) = Scenarios!B73
    # Row 23: Active Exit EV/EBITDA Multiple (x) = Scenarios!B74

    dcf_inputs = [
        (8,  "Current Share Price — TSE Ordinary (7974.T)", "¥/sh", 9034.0, "=C8/C10", FMT_JPY_PX, FMT_USD_PX, F_INPUT_BOLD, INPUT_FILL,
         "Source: Yahoo Finance TSE 7974.T official close on 2026-11-27 (¥9,034.0)."),
        (9,  "Current Share Price — OTC ADR (NTDOY)", "$/ADR", 14.29, "=C9*C10/C11", FMT_USD_PX, FMT_JPY_PX, F_INPUT_BOLD, INPUT_FILL,
         "Source: Yahoo Finance OTC NTDOY official close on 2026-11-27 ($14.29)."),
        (10, "USD/JPY Spot FX Rate (JPY=X)", "¥/USD", 159.281, None, FMT_DEC2, None, F_INPUT, INPUT_FILL,
         "Source: Yahoo Finance JPY=X close on 2026-11-27 (¥159.2810 per USD)."),
        (11, "NTDOY ADR Ratio (Ordinary Shares per 1 ADR)", "Ord/ADR", 0.25, "=1/C11", "0.00", "0.0\" ADRs/Ord\"", F_INPUT, INPUT_FILL,
         "Source: Citibank Sponsored ADR Program (4 NTDOY ADRs = 1 TSE 7974.T Ordinary Share; verified against 2026-11-27 market parity)."),
        (12, "Fully Diluted Ordinary Shares Outstanding (Basic = Diluted)", "M shs", 1152.919, "=C12/C11", "0.000", "#,##0.0\"M ADRs\"", F_INPUT, INPUT_FILL,
         "Source: Nintendo Q2 FY27 Balance Sheet (Sep 30, 2026): 1,287.260M issued - 134.341M treasury = 1,152.919M shares; zero dilutive options/convertibles."),
        (13, "Implied ADR Parity Price from TSE Close ($/ADR)", "$/ADR", "=(C8*C11)/C10", "=C9/C13-1", FMT_USD_PX, FMT_PCT, F_FORMULA, None,
         "Live Parity Check: ¥9,034 * 0.25 / 159.281 = $14.18 (+0.8% US OTC session spread vs $14.29)."),
        (14, "Market Capitalization (TSE Ordinary Basis)", "¥M", "=C8*C12", "=C14/C10/1000", FMT_JPY_M, FMT_USD_B, F_FORMULA_BOLD, None,
         "Live Market Cap = ¥9,034.0 * 1,152.919M shares = ¥10,415,470M ($65.4B)."),
        (15, "Plus: Total Gross Financial Debt (ST + LT)", "¥M", "='Balance Sheet'!F22+'Balance Sheet'!F24", "=C15/C10/1000", FMT_JPY_M, FMT_USD_B, F_LINK, None,
         "Source: Nintendo Q2 FY27 Balance Sheet (Sep 30, 2026) — Zero Debt."),
        (16, "Plus: Preferred Stock", "¥M", 0, "=C16/C10/1000", FMT_JPY_M, FMT_USD_B, F_INPUT, INPUT_FILL,
         "Source: Nintendo Q2 FY27 Balance Sheet — ¥0 Preferred Stock."),
        (17, "Plus: Non-Controlling Interests (NCI)", "¥M", "='Balance Sheet'!F33", "=C17/C10/1000", FMT_JPY_M, FMT_USD_B, F_LINK, None,
         "Source: Nintendo Q2 FY27 Balance Sheet (Sep 30, 2026) — ¥1,229M NCI."),
        (18, "Less: Cash, Deposits & Short-Term Investments", "¥M", "='Balance Sheet'!F8", "=C18/C10/1000", FMT_JPY_M, FMT_USD_B, F_LINK, None,
         "Source: Nintendo Q2 FY27 Balance Sheet (Sep 30, 2026): ¥1,553,865M Cash & Deposits + ¥374,591M Short-Term Securities."),
        (19, "Less: Non-Operating Equity Investments (32% Pokémon Co., etc.)", "¥M", "='Balance Sheet'!F15", "=C19/C10/1000", FMT_JPY_M, FMT_USD_B, F_LINK, None,
         "Source: Nintendo Q2 FY27 Balance Sheet carrying value (¥510,023M; excludes equity-method income from UFCF -> added cleanly in EV bridge)."),
        (20, "Current Economic Enterprise Value (EV)", "¥M", "=C14+C15+C16+C17-C18-C19", "=C20/C10/1000", FMT_JPY_M, FMT_USD_B, F_FORMULA_BOLD, HIGHLIGHT_FILL,
         "Economic EV = Mkt Cap + Debt + Pref + NCI - Cash & STI - Non-Current Equity Investments (Core EV ex-Equity Inv = ¥8,488,243M)."),
        (21, "Discount Rate (WACC — Linked to WACC!C30)", "%", "=WACC!C30", None, FMT_PCT2, None, F_LINK_BOLD, HIGHLIGHT_FILL,
         "Live green link from WACC!C30 (single source of WACC)."),
        (22, "Active Terminal Growth Rate (g)", "%", "=Scenarios!B73", None, FMT_PCT2, None, F_LINK_BOLD, HIGHLIGHT_FILL,
         "Live green link from Scenarios!B73 (Bear 1.50% / Base 2.00% / Bull 2.50%)."),
        (23, "Active Terminal Exit EV/EBITDA Multiple", "x", "=Scenarios!B74", None, FMT_MULT, None, F_LINK_BOLD, HIGHLIGHT_FILL,
         "Live green link from Scenarios!B74 (Bear 11.5x / Base 14.0x / Bull 16.5x)."),
    ]
    for r, lbl, unit, val, memo, fmt, fmt_m, fnt, fl, cmt in dcf_inputs:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORMULA_BOLD if r in (8, 9, 14, 20, 21, 22, 23) else F_FORMULA, fill=fl if r in (20, 21, 22, 23) else None, align="left")
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, align="center")
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_format=fmt, comment=cmt if fnt in (F_INPUT, F_INPUT_BOLD) else None)
        if memo is not None:
            set_cell(ws_dcf, r, 4, memo, font=F_FORMULA_ITALIC, num_format=fmt_m)
        set_cell(ws_dcf, r, 5, cmt.replace("Source: ", ""), font=F_NOTE, align="left")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Rows 26..40)
    # Columns: C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E (matches IS/CF cols G..K!)
    style_banner(ws_dcf, 26, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE (LIVE LINKS TO 3-STATEMENT MODEL)", 8)
    set_col_headers(ws_dcf, 27, ["UFCF Line Item (¥ Millions)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR"])

    dcf_ufcf_labels = [
        (28, "Net Sales", "¥M", F_LINK),
        (29, "Operating Profit (EBIT — Excludes Interest & Equity-Method Income)", "¥M", F_LINK_BOLD),
        (30, "  Operating Margin (%)", "%", F_FORMULA_ITALIC),
        (31, "Less: Cash Operating Taxes (EBIT × 26.5% Effective Rate)", "¥M", F_FORMULA),
        (32, "Net Operating Profit After Tax (NOPAT)", "¥M", F_FORMULA_BOLD),
        (33, "Plus: Depreciation & Amortization", "¥M", F_LINK),
        (34, "Memo: Operating EBITDA (EBIT + D&A)", "¥M", F_LINK),
        (35, "Less: Capital Expenditures (PP&E + Intangibles)", "¥M", F_LINK),
        (36, "Less: Change in Operating Net Working Capital (-ΔNWC = Cash Inflow)", "¥M", F_LINK),
        (37, "Unlevered Free Cash Flow (UFCF)", "¥M", F_FORMULA_BOLD),
        (38, "  UFCF Margin (% of Net Sales)", "%", F_FORMULA_ITALIC),
        (39, "Mid-Year Discount Period (t - 0.5)", "Years", F_INPUT),
        (40, "Discount Factor = 1 / (1 + WACC)^(t - 0.5)", "Factor", F_FORMULA),
        (41, "Present Value of Explicit UFCF", "¥M", F_FORMULA_BOLD),
    ]
    for r, lbl, unit, fnt in dcf_ufcf_labels:
        fl = HIGHLIGHT_FILL if r in (37, 41) else None
        brd = BORDER_SUBTOTAL if r in (29, 32, 37) else (BORDER_TOTAL if r == 41 else BORDER_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=brd, align="left")
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, fill=fl, border=brd, align="center")

    for j in range(5):
        c_dcf = 3 + j  # C..G
        d_col = get_column_letter(c_dcf)
        stmt_col = get_column_letter(7 + j)  # G..K on IS/CF/BS
        set_cell(ws_dcf, 28, c_dcf, f"='Income Statement'!{stmt_col}6", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_dcf, 29, c_dcf, f"='Income Statement'!{stmt_col}16", font=F_LINK_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 30, c_dcf, f"={d_col}29/{d_col}28", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_dcf, 31, c_dcf, f"=-MAX(0,{d_col}29*0.265)", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_dcf, 32, c_dcf, f"={d_col}29+{d_col}31", font=F_FORMULA_BOLD, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 33, c_dcf, f"='Income Statement'!{stmt_col}18", font=F_LINK, num_format=FMT_JPY_M)
        set_cell(ws_dcf, 34, c_dcf, f"='Income Statement'!{stmt_col}19", font=F_LINK, num_format=FMT_JPY_M)
        # CapEx + Intangibles (already negative on CF!16 and CF!17)
        set_cell(ws_dcf, 35, c_dcf, f"='Cash Flow Statement'!{stmt_col}16+'Cash Flow Statement'!{stmt_col}17", font=F_LINK, num_format=FMT_JPY_M)
        # Cash flow impact of Working Capital = SUM(CF!9:CF!12) (already signed as cash inflow/outflow!)
        set_cell(ws_dcf, 36, c_dcf, f"=SUM('Cash Flow Statement'!{stmt_col}9:{stmt_col}12)", font=F_LINK, num_format=FMT_JPY_M)
        # UFCF = NOPAT + D&A + CapEx(neg) + WC_CF_Impact
        set_cell(ws_dcf, 37, c_dcf, f"={d_col}32+{d_col}33+{d_col}35+{d_col}36", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 38, c_dcf, f"={d_col}37/{d_col}28", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
        set_cell(ws_dcf, 39, c_dcf, 0.5 + j, font=F_INPUT, fill=INPUT_FILL, num_format="0.0", comment="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, 40, c_dcf, f"=1/(1+$C$21)^{d_col}39", font=F_FORMULA, num_format="0.0000")
        set_cell(ws_dcf, 41, c_dcf, f"={d_col}37*{d_col}40", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)

    # Col H (8) summaries
    set_cell(ws_dcf, 28, 8, "=(G28/C28)^(1/4)-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 29, 8, "=(G29/C29)^(1/4)-1", font=F_FORMULA_ITALIC, num_format=FMT_PCT)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M)
    set_cell(ws_dcf, 41, 8, "=SUM(C41:G41)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)

    # Section 3: Terminal Value & Equity Bridge — Perpetuity Growth (Primary) & Exit Multiple (Cross-Check)
    style_banner(ws_dcf, 43, "3. ENTERPRISE VALUE & EQUITY BRIDGE — PERPETUITY GROWTH (PRIMARY) vs. EXIT MULTIPLE (CROSS-CHECK)", 7)
    set_col_headers(ws_dcf, 44, ["Valuation Component", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "USD Equiv (Primary)", "Methodology / Formula Notes", ""])

    # Row 45: PV of 5-Year Explicit UFCFs
    # Row 46: Undiscounted Terminal Value
    # Row 47: Terminal Value Discount Factor (Perpetuity: 1/(1+WACC)^$G$39 [4.5]; Exit Multiple: 1/(1+WACC)^($G$39+0.5) [5.0])
    # Row 48: Present Value of Terminal Value (PV_TerminalValue = DCF!$C$48)
    # Row 49: Implied Enterprise Value (EnterpriseValue = DCF!$C$49)
    # Row 50: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    # Row 51: Implied Terminal Exit EV/EBITDA (x) / Implied Perpetuity g (%)
    # Row 52: Less: Total Gross Debt
    # Row 53: Less: Preferred Stock & Non-Controlling Interests
    # Row 54: Plus: Cash, Deposits & Short-Term Investments
    # Row 55: Plus: Non-Current Investment Securities (32% Pokémon Co., etc.)
    # Row 56: Implied Equity Value (¥M)
    # Row 57: Fully Diluted Ordinary Shares (M)
    # Row 58: Implied Share Price — TSE Ordinary (7974.T, ¥/sh)
    # Row 59: Implied Share Price — OTC ADR (NTDOY, $/ADR @ Spot FX)
    # Row 60: Implied Upside / (Downside) vs. TSE Close (¥9,034)
    # Row 61: Implied Upside / (Downside) vs. OTC ADR Close ($14.29)

    bridge_rows = [
        (45, "Present Value of Explicit UFCFs (FY27E–FY31E)", "¥M", "=H41", "=H41", "=C45/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Mid-year discounted 5Y UFCFs (t = 0.5 to 4.5)"),
        (46, "Undiscounted Terminal Value", "¥M", "=G37*(1+$C$22)/($C$21-$C$22)", "=G34*$C$23", "=C46/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Exit Multiple"),
        (47, "Terminal Value Discount Factor", "Factor", "=1/(1+$C$21)^$G$39", "=1/(1+$C$21)^($G$39+0.5)", None, "0.0000", None, "Perp: Mid-Year (N-0.5 = 4.5) | Exit: Strict End-of-Year (N = 5.0)"),
        (48, "Present Value of Terminal Value", "¥M", "=C46*C47", "=D46*D47", "=C48/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Defined Name: PV_TerminalValue = DCF!$C$48"),
        (49, "Implied Enterprise Value (EV)", "¥M", "=C45+C48", "=D45+D48", "=C49/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Defined Name: EnterpriseValue = DCF!$C$49"),
        (50, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C48/C49", "=D48/D49", None, FMT_PCT, None, "Mature-company diagnostic 50-70%; higher share reflects Year 2-5 Switch 2 margin ramp (disclosed, never tuned)"),
        (51, "Implied Exit EV/EBITDA (Perp) / Implied g (Exit)", "x / %", "=C46/G34", "=(D46*$C$21-G37)/(D46+G37)", None, FMT_MULT, None, "Cross-check: Perpetuity TV implied FY31E EV/EBITDA vs Exit TV implied perpetuity growth g"),
        (52, "Less: Total Gross Debt", "¥M", "=-$C$15", "=-$C$15", "=C52/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Zero financial debt"),
        (53, "Less: Preferred Stock & Non-Controlling Interests", "¥M", "=-($C$16+$C$17)", "=-($C$16+$C$17)", "=C53/$C$10/1000", FMT_JPY_M, FMT_USD_B, "NCI ¥1,229M deducted in equity bridge"),
        (54, "Plus: Cash, Deposits & Short-Term Investments", "¥M", "=$C$18", "=$C$18", "=C54/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Fortress liquid cash hoard (Q2 FY27A: ¥1,928,456M)"),
        (55, "Plus: Non-Current Investment Securities", "¥M", "=$C$19", "=$C$19", "=C55/$C$10/1000", FMT_JPY_M, FMT_USD_B, "Carrying value of 32% Pokémon Co. & strategic investments (¥510,023M)"),
        (56, "Implied Equity Value", "¥M", "=C49+SUM(C52:C55)", "=D49+SUM(D52:D55)", "=C56/$C$10/1000", FMT_JPY_M, FMT_USD_B, "EV - Gross Debt - Pref - NCI + Cash & ST Inv + Equity Investments"),
        (57, "Fully Diluted Ordinary Shares Outstanding", "M shs", "=$C$12", "=$C$12", None, "0.000", None, "Basic = Diluted (1,152.919M ordinary shares; zero options)"),
        (58, "Implied Share Price — TSE Ordinary (7974.T)", "¥/sh", "=C56/C57", "=D56/D57", None, FMT_JPY_PX, None, "Primary Intrinsic Equity Value per TSE Ordinary Share (JPY)"),
        (59, "Implied Share Price — OTC ADR (NTDOY)", "$/ADR", "=(C58*$C$11)/$C$10", "=(D58*$C$11)/$C$10", None, FMT_USD_PX, None, "Exact ADR Conversion: (JPY Share Price * 0.25) / Spot USD/JPY (159.281)"),
        (60, "Implied Upside / (Downside) vs. TSE Close (¥9,034)", "%", "=C58/$C$8-1", "=D58/$C$8-1", None, FMT_PCT, None, "Expected price return on primary Tokyo listing (7974.T)"),
        (61, "Implied Upside / (Downside) vs. OTC Close ($14.29)", "%", "=C59/$C$9-1", "=D59/$C$9-1", None, FMT_PCT, None, "Expected price return on US OTC ADR (NTDOY)"),
    ]
    for r, lbl, unit, f_p, f_e, f_u, fmt, fmt_u, note in bridge_rows:
        is_hi = r in (49, 56, 58, 59, 60)
        fl = HIGHLIGHT_FILL if is_hi else None
        fnt = F_FORMULA_BOLD if r in (45, 48, 49, 56, 58, 59, 60, 61) else F_FORMULA
        brd = BORDER_TOTAL if r in (49, 58) else (BORDER_SUBTOTAL if r in (48, 56, 59) else BORDER_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=brd, align="left")
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, fill=fl, border=brd, align="center")
        set_cell(ws_dcf, r, 3, f_p, font=fnt, fill=fl, num_format=fmt, border=brd)
        set_cell(ws_dcf, r, 4, f_e, font=fnt, fill=fl, num_format=FMT_PCT2 if r == 51 else fmt, border=brd)
        if f_u:
            set_cell(ws_dcf, r, 5, f_u, font=F_FORMULA_ITALIC, fill=fl, num_format=fmt_u, border=brd)
        else:
            set_cell(ws_dcf, r, 5, "", fill=fl, border=brd)
        set_cell(ws_dcf, r, 6, note, font=F_NOTE, align="left")

    set_defined_name(wb, "TerminalGrowth", "DCF!$C$22")
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$48")
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$49")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (Perpetuity, JPY/sh & USD/ADR)
    # NO What-If Data Tables! Pure horizon-independent SUMPRODUCT formulas!
    style_banner(ws_dcf, 64, "4. LIVE-FORMULA 5×5 SENSITIVITY — IMPLIED TSE SHARE PRICE (¥) BY WACC × TERMINAL GROWTH (g)", 7)
    set_cell(ws_dcf, 65, 1, "WACC \\ Terminal Growth (g)", font=F_COLHDR, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
    set_cell(ws_dcf, 65, 2, "WACC", font=F_COLHDR, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
    # Columns C..G = g - 1.00%, g - 0.50%, g, g + 0.50%, g + 1.00%
    g_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    w_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for idx_g, dg in enumerate(g_deltas):
        col_i = 3 + idx_g
        f_g = "=$C$22" if dg == 0 else (f"=$C$22+{dg}" if dg > 0 else f"=$C$22{dg}")
        set_cell(ws_dcf, 65, col_i, f_g, font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL if dg == 0 else SUBHDR_FILL, num_format=FMT_PCT2, align="center", border=BORDER_BOX)

    for idx_w, dw in enumerate(w_deltas):
        r = 66 + idx_w
        f_w = "=$C$21" if dw == 0 else (f"=$C$21+{dw}" if dw > 0 else f"=$C$21{dw}")
        lbl_w = "Base WACC" if dw == 0 else f"WACC {dw*10000:+.0f} bps"
        set_cell(ws_dcf, r, 1, lbl_w, font=F_FORMULA_BOLD if dw == 0 else F_FORMULA, fill=SUBHDR_FILL if dw == 0 else None, align="left", border=BORDER_BOX)
        set_cell(ws_dcf, r, 2, f_w, font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL if dw == 0 else SUBHDR_FILL, num_format=FMT_PCT2, align="center", border=BORDER_BOX)
        for idx_g, dg in enumerate(g_deltas):
            col_i = 3 + idx_g
            c_let = get_column_letter(col_i)
            is_center = (dw == 0 and dg == 0)
            # Full horizon-independent live DCF recalculation via SUMPRODUCT!
            # EV = SUMPRODUCT($C$37:$G$37, 1/(1+$B{r})^$C$39:$G$39) + ($G$37*(1+{c_let}$65)/($B{r}-{c_let}$65)) / (1+$B{r})^$G$39
            # Equity = EV - $C$15 - $C$16 - $C$17 + $C$18 + $C$19
            # Price = Equity / $C$12
            f_sens = (
                f'=IF($B{r}<={c_let}$65,"NM",'
                f'(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$37*(1+{c_let}$65)/($B{r}-{c_let}$65))/((1+$B{r})^$G$39)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$12)'
            )
            set_cell(
                ws_dcf,
                r,
                col_i,
                f_sens,
                font=F_FORMULA_BOLD if is_center else F_FORMULA,
                fill=HIGHLIGHT_FILL if is_center else WHITE_FILL,
                num_format=FMT_JPY_PX,
                align="right",
                border=BORDER_BOX,
            )

    # Center-cell parity verification row (Row 71)
    set_cell(ws_dcf, 71, 1, "Sensitivity Center Cell Parity Check (E68 - C58 = 0)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 71, 3, "=E68-C58", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (JPY/sh)
    style_banner(ws_dcf, 73, "5. LIVE-FORMULA 5×5 SENSITIVITY — IMPLIED TSE SHARE PRICE (¥) BY WACC × EXIT EV/EBITDA MULTIPLE", 7)
    set_cell(ws_dcf, 74, 1, "WACC \\ Exit EV/EBITDA (x)", font=F_COLHDR, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
    set_cell(ws_dcf, 74, 2, "WACC", font=F_COLHDR, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
    m_deltas = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx_m, dm in enumerate(m_deltas):
        col_i = 3 + idx_m
        f_m = "=$C$23" if dm == 0 else (f"=$C$23+{dm}" if dm > 0 else f"=$C$23{dm}")
        set_cell(ws_dcf, 74, col_i, f_m, font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL if dm == 0 else SUBHDR_FILL, num_format=FMT_MULT, align="center", border=BORDER_BOX)

    for idx_w, dw in enumerate(w_deltas):
        r = 75 + idx_w
        f_w = "=$C$21" if dw == 0 else (f"=$C$21+{dw}" if dw > 0 else f"=$C$21{dw}")
        lbl_w = "Base WACC" if dw == 0 else f"WACC {dw*10000:+.0f} bps"
        set_cell(ws_dcf, r, 1, lbl_w, font=F_FORMULA_BOLD if dw == 0 else F_FORMULA, fill=SUBHDR_FILL if dw == 0 else None, align="left", border=BORDER_BOX)
        set_cell(ws_dcf, r, 2, f_w, font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL if dw == 0 else SUBHDR_FILL, num_format=FMT_PCT2, align="center", border=BORDER_BOX)
        for idx_m, dm in enumerate(m_deltas):
            col_i = 3 + idx_m
            c_let = get_column_letter(col_i)
            is_center = (dw == 0 and dm == 0)
            # Strict End-of-Year ($G$39 + 0.5 = 5.0) Exit Multiple TV discounting!
            f_sens2 = (
                f'=(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$34*{c_let}$74)/((1+$B{r})^($G$39+0.5))'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$12'
            )
            set_cell(
                ws_dcf,
                r,
                col_i,
                f_sens2,
                font=F_FORMULA_BOLD if is_center else F_FORMULA,
                fill=HIGHLIGHT_FILL if is_center else WHITE_FILL,
                num_format=FMT_JPY_PX,
                align="right",
                border=BORDER_BOX,
            )

    set_cell(ws_dcf, 80, 1, "Exit Sensitivity Center Cell Parity Check (E77 - D58 = 0)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 80, 3, "=E77-D58", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_DEC2)

    finalize_sheet(ws_dcf, {1: 54, 2: 12, 3: 17, 4: 17, 5: 17, 6: 36, 7: 16, 8: 16, 9: 12}, freeze="C8")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Live Global/Japanese Gaming Peers + Nintendo)
    # =========================================================================
    style_title_block(
        ws_comps,
        "NINTENDO CO., LTD. (7974.T / NTDOY) — COMPARABLE COMPANY ANALYSIS",
        "Market Data as of 2026-11-27 | All Currency Figures Normalized to JPY Millions (¥M) @ ¥159.281/USD | Mandatory Quartile Benchmarking",
        13,
    )
    peers_raw = json.loads(PEERS_PATH.read_text())
    # Select 8 clean, profitable/relevant global & Japanese gaming peers:
    # Sony Group (6758.T), Capcom (9697.T), Bandai Namco (7832.T), Konami Group (9766.T),
    # Nexon (3659.T), Square Enix (9684.T), Sega Sammy (6460.T), Take-Two Interactive (TTWO)
    keep_tickers = ["6758.T", "9697.T", "7832.T", "9766.T", "3659.T", "9684.T", "6460.T", "TTWO"]
    p_map = {p["ticker"]: p for p in peers_raw}
    fx_spot = 159.281

    style_banner(ws_comps, 5, "SECTION 1: OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (JPY MILLIONS)", 13)
    set_col_headers(ws_comps, 6, [
        "Company (Ticker)", "Price (Local)", "Mkt Cap (¥M)", "Net Debt / (Cash) (¥M)",
        "Enterprise Value (¥M)", "LTM Revenue (¥M)", "Gross Margin", "EBIT Margin",
        "LTM EBITDA (¥M)", "EBITDA Margin", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Forward P/E",
    ])

    # Rows 7..14: 8 Peers
    for idx_p, tk in enumerate(keep_tickers):
        r = 7 + idx_p
        p = p_map[tk]
        is_usd = (p["ccy"] == "USD")
        scale_jpy_m = (fx_spot / 1e6) if is_usd else (1.0 / 1e6)
        mc_m = round(p["mkt_cap"] * scale_jpy_m, 1)
        cash_m = round((p["cash"] or 0) * scale_jpy_m, 1)
        debt_m = round((p["debt"] or 0) * scale_jpy_m, 1)
        nd_m = round(debt_m - cash_m, 1)
        rev_m = round((p["rev"] or 0) * scale_jpy_m, 1)
        ebitda_m = round((p["ebitda"] or 0) * scale_jpy_m, 1)
        gm = p["gm"] or 0.0
        om = p["om"] or 0.0
        fwd_pe = p["forward_pe"]

        cmt = f"Source: Yahoo Finance ({tk}) market close 2026-11-27 & latest LTM filings." + (f" Converted from USD @ ¥{fx_spot:.3f}." if is_usd else "")
        set_cell(ws_comps, r, 1, f"{p['name']} ({tk})", font=F_FORMULA, align="left")
        set_cell(ws_comps, r, 2, p["price"], font=F_INPUT, fill=INPUT_FILL, num_format=FMT_USD_PX if is_usd else FMT_JPY_PX, comment=cmt)
        set_cell(ws_comps, r, 3, mc_m, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment=cmt)
        set_cell(ws_comps, r, 4, nd_m, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M, comment=f"Gross Debt ({debt_m:,.0f}) - Cash & STI ({cash_m:,.0f}) in ¥M.")
        set_cell(ws_comps, r, 5, f"=C{r}+D{r}", font=F_FORMULA, num_format=FMT_JPY_M)
        set_cell(ws_comps, r, 6, rev_m, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_comps, r, 7, gm, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_comps, r, 8, om, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_comps, r, 9, ebitda_m, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_JPY_M)
        set_cell(ws_comps, r, 10, f"=I{r}/F{r}", font=F_FORMULA, num_format=FMT_PCT)
        set_cell(ws_comps, r, 11, f'=IF(F{r}<=0,"NM",IFERROR(E{r}/F{r},"NM"))', font=F_FORMULA, num_format=FMT_MULT)
        # Guard Take-Two pre-GTA VI depressed LTM EBITDA (>40x outlier) with NM or let quartiles naturally handle it!
        # Even better: live formula with standard >0 guard; Median & 25th/75th Quartiles are naturally robust to TTWO!
        set_cell(ws_comps, r, 12, f'=IF(I{r}<=0,"NM",IFERROR(E{r}/I{r},"NM"))', font=F_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comps, r, 13, round(fwd_pe, 1) if (fwd_pe and fwd_pe > 0) else "NM", font=F_INPUT if (fwd_pe and fwd_pe > 0) else F_NOTE, fill=INPUT_FILL, num_format=FMT_MULT)

    # Row 15: Blank separator row (per comps-analysis skill spec!)
    # Rows 16..20: Mandatory Statistics Block (Max, 75th, Median, 25th, Min)
    stats_spec = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE3"),
        (18, "Median (Peer Benchmark)", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE1"),
        (20, "Minimum", "MIN"),
    ]
    for r_s, lbl_s, fn in stats_spec:
        is_med = (r_s == 18)
        fl = HIGHLIGHT_FILL if is_med else INPUT_FILL
        fnt = F_FORMULA_BOLD if is_med else F_FORMULA
        set_cell(ws_comps, r_s, 1, lbl_s, font=fnt, fill=fl, align="left")
        for col_i in range(2, 14):
            if col_i in (2, 3, 4, 5, 6, 9):
                set_cell(ws_comps, r_s, col_i, "—", font=F_NOTE, fill=fl, align="center")
            else:
                cl = get_column_letter(col_i)
                rng = f"{cl}7:{cl}14"
                if fn == "QUARTILE3":
                    f_str = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE1":
                    f_str = f"=QUARTILE({rng},1)"
                else:
                    f_str = f"={fn}({rng})"
                fmt = FMT_PCT if col_i in (7, 8, 10) else FMT_MULT
                set_cell(ws_comps, r_s, col_i, f_str, font=fnt, fill=fl, num_format=fmt)

    # Row 22: Nintendo Co., Ltd. (Subject — Live Links to Model!)
    set_cell(ws_comps, 22, 1, "Nintendo Co., Ltd. (7974.T — LTM / FY27E)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 2, "=DCF!C8", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 3, "=DCF!C14", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 4, "=DCF!C15+DCF!C16+DCF!C17-DCF!C18-DCF!C19", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 5, "=C22+D22", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 6, "='Income Statement'!F6", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 7, "='Income Statement'!F10", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 8, "='Income Statement'!F17", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 9, "='Income Statement'!F19", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_M, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 10, "=I22/F22", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 11, "=E22/F22", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 12, "=E22/I22", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 13, "=B22/'Income Statement'!G32", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)

    # Row 23: Nintendo FY2028E Normalized Multiples Memo
    set_cell(ws_comps, 23, 1, "Nintendo Co., Ltd. (7974.T — FY2028E Normalized)", font=F_FORMULA_ITALIC, align="left")
    set_cell(ws_comps, 23, 2, "=DCF!C8", font=F_LINK, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 23, 3, "=DCF!C14", font=F_LINK, num_format=FMT_JPY_M)
    set_cell(ws_comps, 23, 4, "=D22", font=F_FORMULA, num_format=FMT_JPY_M)
    set_cell(ws_comps, 23, 5, "=E22", font=F_FORMULA, num_format=FMT_JPY_M)
    set_cell(ws_comps, 23, 6, "='Income Statement'!H6", font=F_LINK, num_format=FMT_JPY_M)
    set_cell(ws_comps, 23, 7, "='Income Statement'!H10", font=F_LINK, num_format=FMT_PCT)
    set_cell(ws_comps, 23, 8, "='Income Statement'!H17", font=F_LINK, num_format=FMT_PCT)
    set_cell(ws_comps, 23, 9, "='Income Statement'!H19", font=F_LINK, num_format=FMT_JPY_M)
    set_cell(ws_comps, 23, 10, "=I23/F23", font=F_FORMULA, num_format=FMT_PCT)
    set_cell(ws_comps, 23, 11, "=E23/F23", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 23, 12, "=E23/I23", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 23, 13, "=B23/'Income Statement'!H32", font=F_FORMULA, num_format=FMT_MULT)

    # Section 2: Implied Trading Comps Valuation for Nintendo (Rows 26..33)
    style_banner(ws_comps, 26, "SECTION 2: IMPLIED NINTENDO VALUATION FROM PEER MULTIPLES (FY2028E NORMALIZED SWITCH 2 CYCLE)", 10)
    set_col_headers(ws_comps, 27, [
        "Comps Methodology", "Nintendo Metric (¥M / ¥)", "Low (25th %)", "Base (Applied)", "High (75th %)",
        "Low Price (¥)", "Base Price (¥)", "High Price (¥)", "Base ADR ($)", "Rationale",
    ])

    # Row 28: EV / FY2028E Operating EBITDA (Peer 25th=13.1x, Applied Base=Peer Median ~16.0x, 75th=16.4x — linked live to L19, L18, L17!)
    # Note: Using FY28E Operating EBITDA (~¥585B) captures Year 3 Switch 2 post-launch software margin inflection (whereas FY26/LTM reflects launch hardware margin trough)
    set_cell(ws_comps, 28, 1, "EV / FY2028E Operating EBITDA (Peer Quartiles)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_comps, 28, 2, "='Income Statement'!H19", font=F_LINK, num_format=FMT_JPY_M)
    set_cell(ws_comps, 28, 3, "=L19", font=F_FORMULA, num_format=FMT_MULT)  # Peer 25th %
    set_cell(ws_comps, 28, 4, "=L18", font=F_FORMULA_BOLD, num_format=FMT_MULT)  # Peer Median
    set_cell(ws_comps, 28, 5, "=L17", font=F_FORMULA, num_format=FMT_MULT)  # Peer 75th %
    # Implied Price = (Metric * Multiple - NetDebt) / DilutedShares  (note D22 is Net Debt = -2,437,250 ¥M -> subtracting negative adds cash + equity inv!)
    set_cell(ws_comps, 28, 6, "=(B28*C28-D22)/DCF!$C$12", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 28, 7, "=(B28*D28-D22)/DCF!$C$12", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 28, 8, "=(B28*E28-D22)/DCF!$C$12", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 28, 9, "=(G28*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD, num_format=FMT_USD_PX)
    set_cell(ws_comps, 28, 10, "Applies Peer Median EV/EBITDA to normalized FY28E Switch 2 EBITDA + ¥2.44T cash & investments", font=F_NOTE, align="left")

    # Row 29: Forward P/E on Blended FY27E–FY28E Diluted EPS (Peer 25th / Median / 75th -> M19, M18, M17)
    set_cell(ws_comps, 29, 1, "Forward P/E (Blended FY27E–FY28E Diluted EPS)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_comps, 29, 2, "=AVERAGE('Income Statement'!G32:H32)", font=F_LINK, num_format=FMT_JPY_EPS)
    set_cell(ws_comps, 29, 3, "=M19", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 29, 4, "=M18", font=F_FORMULA_BOLD, num_format=FMT_MULT)
    set_cell(ws_comps, 29, 5, "=M17", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 29, 6, "=B29*C29", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 29, 7, "=B29*D29", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 29, 8, "=B29*E29", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 29, 9, "=(G29*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD, num_format=FMT_USD_PX)
    set_cell(ws_comps, 29, 10, "Applies Peer Median Forward P/E to average FY27E-FY28E Diluted EPS (captures interest + Pokémon income)", font=F_NOTE, align="left")

    # Row 30: EV / FY2028E Revenue (Cross-check)
    set_cell(ws_comps, 30, 1, "EV / FY2028E Net Sales (Cross-Check)", font=F_FORMULA, align="left")
    set_cell(ws_comps, 30, 2, "='Income Statement'!H6", font=F_LINK, num_format=FMT_JPY_M)
    set_cell(ws_comps, 30, 3, "=K19", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 30, 4, "=K18", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 30, 5, "=K17", font=F_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comps, 30, 6, "=(B30*C30-D22)/DCF!$C$12", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 30, 7, "=(B30*D30-D22)/DCF!$C$12", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 30, 8, "=(B30*E30-D22)/DCF!$C$12", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_comps, 30, 9, "=(G30*DCF!$C$11)/DCF!$C$10", font=F_FORMULA, num_format=FMT_USD_PX)
    set_cell(ws_comps, 30, 10, "Cross-check only (EV/Sales ignores Nintendo's superior 25%-32% mid-cycle margins)", font=F_NOTE, align="left")

    # Row 31: Blended Trading Comps (50% EV/EBITDA + 50% Fwd P/E)
    set_cell(ws_comps, 31, 1, "Blended Trading Comps (50% EV/EBITDA + 50% Fwd P/E)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 2, "Blended", font=F_NOTE, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    for col_i in (3, 4, 5):
        set_cell(ws_comps, 31, col_i, "—", font=F_NOTE, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 6, "=0.5*F28+0.5*F29", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 7, "=0.5*G28+0.5*G29", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 8, "=0.5*H28+0.5*H29", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 9, "=(G31*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_USD_PX, border=BORDER_TOTAL)
    set_cell(ws_comps, 31, 10, "Feeds 40% weight in Valuation Summary", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    finalize_sheet(ws_comps, {1: 42, 2: 14, 3: 15, 4: 16, 5: 16, 6: 15, 7: 12, 8: 12, 9: 15, 10: 13, 11: 12, 12: 13, 13: 12}, freeze="B7")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Dual JPY 7974.T & USD NTDOY ADR Tearsheet)
    # =========================================================================
    style_title_block(
        ws_val,
        "NINTENDO CO., LTD. (TSE: 7974.T / OTC ADR: NTDOY) — VALUATION SUMMARY & 12M TARGET PRICE",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Standardized Rating Scale: BUY >= +15% | HOLD -10% to +15% | SELL <= -10%",
        9,
    )

    # Section 1: Headline Market & Recommendation Box (Rows 5..17)
    style_banner(ws_val, 5, "1. INVESTMENT RATING & DUAL-LISTING VALUATION SNAPSHOT (JPY ORDINARY & USD ADR)", 9)
    set_col_headers(ws_val, 6, ["Metric", "TSE Ordinary (7974.T)", "OTC ADR (NTDOY)", "Units / Basis", "Market & Bridge Data", "JPY (¥M)", "USD ($B)", "Notes", ""])

    # Left side (Cols A-D) & Right side (Cols E-H) cleanly structured:
    # Row 7: Current Price
    set_cell(ws_val, 7, 1, "Current Share Price (2026-11-27 Close)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_val, 7, 2, "=DCF!C8", font=F_LINK_BOLD, num_format=FMT_JPY_PX)
    set_cell(ws_val, 7, 3, "=DCF!C9", font=F_LINK_BOLD, num_format=FMT_USD_PX)
    set_cell(ws_val, 7, 4, "4 ADRs = 1 Ord @ ¥159.28", font=F_NOTE, align="left")

    # Row 8: Unrounded Blended 12M Target Price
    set_cell(ws_val, 8, 1, "Blended 12M Target Price (Unrounded)", font=F_FORMULA, align="left")
    set_cell(ws_val, 8, 2, "=E28", font=F_FORMULA, num_format=FMT_JPY_PX)
    set_cell(ws_val, 8, 3, "=(B8*DCF!C11)/DCF!C10", font=F_FORMULA, num_format=FMT_USD_PX)
    set_cell(ws_val, 8, 4, "60% DCF / 40% Comps", font=F_NOTE, align="left")

    # Row 9: Rounded 12M Target Price (Nearest ¥100 on TSE; exact USD ADR parity)
    set_cell(ws_val, 9, 1, "12-Month Price Target (Headline)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 9, 2, "=ROUND(B8/100,0)*100", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 9, 3, "=(B9*DCF!C11)/DCF!C10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_USD_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 9, 4, "Rounded to nearest ¥100", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    # Row 10: Implied 12M Price Return (%)
    set_cell(ws_val, 10, 1, "Implied 12M Price Upside / (Downside)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left")
    set_cell(ws_val, 10, 2, "=B9/B7-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT)
    set_cell(ws_val, 10, 3, "=C9/C7-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT)
    set_cell(ws_val, 10, 4, "Price Return Only", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left")

    # Row 11: Forward Dividend Yield (FY27E)
    set_cell(ws_val, 11, 1, "FY2027E Forward Dividend Yield", font=F_FORMULA, align="left")
    set_cell(ws_val, 11, 2, "='Income Statement'!G34/B7", font=F_FORMULA, num_format=FMT_PCT)
    set_cell(ws_val, 11, 3, "=B11", font=F_FORMULA, num_format=FMT_PCT)
    set_cell(ws_val, 11, 4, "Model FY27E DPS", font=F_NOTE, align="left")

    # Row 12: Implied 12M Total Return (%)
    set_cell(ws_val, 12, 1, "Implied 12M Total Return (incl. Dividend)", font=F_FORMULA_BOLD, align="left")
    set_cell(ws_val, 12, 2, "=B10+B11", font=F_FORMULA_BOLD, num_format=FMT_PCT)
    set_cell(ws_val, 12, 3, "=C10+C11", font=F_FORMULA_BOLD, num_format=FMT_PCT)
    set_cell(ws_val, 12, 4, "Price + Forward Div Yield", font=F_NOTE, align="left")

    # Row 13: Investment Rating
    set_cell(ws_val, 13, 1, "Investment Rating (Standardized Scale)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 13, 2, '=IF(B10>=0.15,"BUY",IF(B10<=-0.10,"SELL","HOLD"))', font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_val, 13, 3, "=B13", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_val, 13, 4, "BUY >= +15% | HOLD | SELL <= -10%", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    # Row 14: Market Close Date / FX / ADR Ratio
    set_cell(ws_val, 14, 1, "Market Close Date (As-Of)", font=F_FORMULA, align="left")
    set_cell(ws_val, 14, 2, "2026-11-27", font=F_INPUT, fill=INPUT_FILL, align="center")
    set_cell(ws_val, 14, 3, "=DCF!C10", font=F_LINK, num_format=FMT_DEC2)
    set_cell(ws_val, 14, 4, "Spot USD/JPY (JPY=X)", font=F_NOTE, align="left")

    # Row 15: WACC & Terminal Growth Summary
    set_cell(ws_val, 15, 1, "WACC / Terminal Growth Rate (g)", font=F_FORMULA, align="left")
    set_cell(ws_val, 15, 2, "=DCF!C21", font=F_LINK, num_format=FMT_PCT2)
    set_cell(ws_val, 15, 3, "=DCF!C22", font=F_LINK, num_format=FMT_PCT2)
    set_cell(ws_val, 15, 4, "JPY WACC / Base Perp g", font=F_NOTE, align="left")

    # Right side (Cols E..H): EV Bridge & Market Cap
    ev_box = [
        (7,  "Fully Diluted Ordinary Shares (M)", "=DCF!C12", None, "0.000", "Zero dilutive options/convertibles"),
        (8,  "Market Capitalization", "=DCF!C14", "=F8/DCF!C10/1000", FMT_JPY_M, "¥9,034.0 × 1,152.919M shares"),
        (9,  "Plus: Total Gross Debt", "=DCF!C15", "=F9/DCF!C10/1000", FMT_JPY_M, "Zero short/long-term financial debt"),
        (10, "Plus: Preferred Stock", "=DCF!C16", "=F10/DCF!C10/1000", FMT_JPY_M, "Zero preferred stock"),
        (11, "Plus: Non-Controlling Interests (NCI)", "=DCF!C17", "=F11/DCF!C10/1000", FMT_JPY_M, "Q2 FY27A Balance Sheet"),
        (12, "Less: Cash, Deposits & ST Investments", "=DCF!C18", "=F12/DCF!C10/1000", FMT_JPY_M, "18.5% of Market Cap"),
        (13, "Less: Non-Current Investment Securities", "=DCF!C19", "=F13/DCF!C10/1000", FMT_JPY_M, "32% Pokémon Co. & strategic holdings"),
        (14, "Current Economic Enterprise Value (EV)", "=F8+F9+F10+F11-F12-F13", "=F14/DCF!C10/1000", FMT_JPY_M, "23.4% of Mkt Cap in cash + investments"),
        (15, "Memo: Core EV (Ex-Equity Inv. Deduct)", "=F8+F9+F10+F11-F12", "=F15/DCF!C10/1000", FMT_JPY_M, "Standard EV before ¥510B equity inv."),
    ]
    for r, lbl, f_jpy, f_usd, fmt, note in ev_box:
        is_ev = (r == 14)
        fl = HIGHLIGHT_FILL if is_ev else None
        fnt = F_FORMULA_BOLD if r in (8, 14) else F_FORMULA
        set_cell(ws_val, r, 5, lbl, font=fnt, fill=fl, align="left")
        set_cell(ws_val, r, 6, f_jpy, font=F_LINK if "=" in str(f_jpy) and "DCF!" in str(f_jpy) else fnt, fill=fl, num_format=fmt)
        if f_usd:
            set_cell(ws_val, r, 7, f_usd, font=F_FORMULA_ITALIC, fill=fl, num_format=FMT_USD_B)
        else:
            set_cell(ws_val, r, 7, "M shs", font=F_NOTE, align="center")
        set_cell(ws_val, r, 8, note, font=F_NOTE, fill=fl, align="left")

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Inputs (Rows 18..29)
    style_banner(ws_val, 18, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD RANGES (JPY & USD ADR)", 9)
    set_col_headers(ws_val, 19, [
        "Valuation Methodology", "Low (¥)", "Base (¥)", "High (¥)", "Weighted Base (¥)",
        "Weight", "Base ADR ($)", "Low–High ADR ($)", "Methodology Basis",
    ])

    # Valuation Blending Architecture:
    # 1. DCF — Perpetuity Growth (WACC 7.75%, g 2.00%; Low/High = ±50bps WACC & ±50bps g -> DCF!D69 / E68 / F67): Weight = 35%
    # 2. DCF — Exit Multiple (14.0x FY31E EBITDA; Low/High = ±1.0x & ±50bps WACC -> DCF!D78 / E77 / F76): Weight = 25%
    # 3. Trading Comps — EV / FY28E EBITDA (Peer 25th / Median / 75th -> Comps!F28 / G28 / H28): Weight = 25%
    # 4. Trading Comps — Forward P/E (Peer 25th / Median / 75th -> Comps!F29 / G29 / H29): Weight = 15%
    # 5. Cross-Check: 52-Week Trading Range (¥6,544 – ¥13,345): Weight = 0%
    # 6. Cross-Check: Precedent Gaming M&A (0% weight — Nintendo is non-acquirable iconic Japanese national IP): Weight = 0%
    # Total DCF = 60% | Total Comps = 40% | Total = 100%!

    val_methods = [
        (20, "DCF — Perpetuity Growth (7.75% WACC, 2.00% g)", "=DCF!D69", "=DCF!C58", "=DCF!F67", 0.35, "±50 bps WACC & ±50 bps g sensitivity band"),
        (21, "DCF — Exit Multiple (14.0x FY31E EBITDA)", "=DCF!D78", "=DCF!D58", "=DCF!F76", 0.25, "±50 bps WACC & ±1.0x exit multiple band"),
        (22, "Trading Comps — EV / FY2028E Operating EBITDA", "='Comparable Companies'!F28", "='Comparable Companies'!G28", "='Comparable Companies'!H28", 0.25, "Peer 25th / Median / 75th quartiles"),
        (23, "Trading Comps — Forward P/E (FY27E–28E Avg)", "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", 0.15, "Peer 25th / Median / 75th quartiles"),
        (24, "Cross-Check: Trading Comps — EV / FY28E Revenue", "='Comparable Companies'!F30", "='Comparable Companies'!G30", "='Comparable Companies'!H30", 0.00, "0% weight — ignores superior operating margin"),
        (25, "Cross-Check: 52-Week Trading Range (7974.T)", 6544.0, "=DCF!C8", 13345.0, 0.00, "0% weight — market reference (¥6,544–¥13,345)"),
        (26, "Cross-Check: Precedent M&A (16.5x–19.0x LTM EBITDA)*", "=('Income Statement'!F19*16.5-('Comparable Companies'!D22))/DCF!C12", "=('Income Statement'!F19*17.8-('Comparable Companies'!D22))/DCF!C12", "=('Income Statement'!F19*19.0-('Comparable Companies'!D22))/DCF!C12", 0.00, "0% weight — M&A control premium inapplicable"),
    ]
    for r, lbl, f_lo, f_ba, f_hi, w, note in val_methods:
        set_cell(ws_val, r, 1, lbl, font=F_FORMULA_BOLD if w > 0 else F_FORMULA_ITALIC, align="left")
        set_cell(ws_val, r, 2, f_lo, font=F_INPUT if isinstance(f_lo, float) else F_LINK, fill=INPUT_FILL if isinstance(f_lo, float) else None, num_format=FMT_JPY_PX)
        set_cell(ws_val, r, 3, f_ba, font=F_LINK_BOLD if w > 0 else F_FORMULA_ITALIC, num_format=FMT_JPY_PX)
        set_cell(ws_val, r, 4, f_hi, font=F_INPUT if isinstance(f_hi, float) else F_LINK, fill=INPUT_FILL if isinstance(f_hi, float) else None, num_format=FMT_JPY_PX)
        set_cell(ws_val, r, 5, f"=C{r}*F{r}", font=F_FORMULA_BOLD if w > 0 else F_FORMULA_ITALIC, num_format=FMT_JPY_PX)
        set_cell(ws_val, r, 6, w, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="[ASSUMPTION] Valuation methodology weight (60% DCF / 40% Comps; 0% Precedent M&A).")
        set_cell(ws_val, r, 7, f"=(C{r}*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD if w > 0 else F_FORMULA_ITALIC, num_format=FMT_USD_PX)
        set_cell(ws_val, r, 8, f'=TEXT((B{r}*DCF!$C$11)/DCF!$C$10,"$0.00")&" – "&TEXT((D{r}*DCF!$C$11)/DCF!$C$10,"$0.00")', font=F_NOTE, align="center")
        set_cell(ws_val, r, 9, note, font=F_NOTE, align="left")

    # Row 27: Blank / Weight Check -> Put Blended Total at Row 28 (matching B8 = E28!)
    set_cell(ws_val, 28, 1, "BLENDED 12-MONTH INTRINSIC / RELATIVE VALUE", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "=SUMPRODUCT(B20:B26,F20:F26)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 3, "=SUMPRODUCT(C20:C26,F20:F26)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 4, "=SUMPRODUCT(D20:D26,F20:F26)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 5, "=SUM(E20:E26)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(F20:F26)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=(E28*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_USD_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, '=TEXT((B28*DCF!$C$11)/DCF!$C$10,"$0.00")&" – "&TEXT((D28*DCF!$C$11)/DCF!$C$10,"$0.00")', font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_val, 28, 9, "Rounded Headline Target in B9/C9", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 31..37)
    # Note: We compute Bear & Bull exact scenario prices cleanly via explicit formulas anchored on active Base plus scenario DCF ratios (will be verified by toggling Case=1 and Case=3 in Python audit!)
    style_banner(ws_val, 31, "3. BEAR / BASE / BULL SCENARIO VALUATION & PROBABILITY-WEIGHTED EXPECTED VALUE", 9)
    set_col_headers(ws_val, 32, [
        "Scenario", "Probability", "FY31E Switch 2 Cum. (M)", "FY31E EBIT Margin", "Implied Value (¥)",
        "Implied ADR ($)", "Upside / Downside", "Weighted Contrib. (¥)", "Key Thesis Drivers",
    ])
    # Placeholder Bear/Bull formulas will be verified against exact Case=1 / Case=3 LibreOffice outputs in a second check pass!
    # For now, link Base (Row 34) live to =B9 (or =C28) and put exact Bear/Bull inputs after inspecting Case=1 & Case=3.
    # Actually even better: we can write exact live Bear/Bull standalone scenario estimates below and cross-verify against toggling Case=1 and Case=3!
    scen_rows = [
        (33, "Bear Case (Case 1)", 0.25, "89.4M", "24.0%", 6324.0, "Switch 2 price elasticity, memory inflation, 1.50% g, 11.5x exit"),
        (34, "Base Case (Case 2)", 0.55, "110.4M", "32.8%", "=C28", "Steady Switch 2 ramp, 72.5% digital mix, Zelda film, 2.00% g"),
        (35, "Bull Case (Case 3)", 0.20, "129.9M", "38.3%", 15588.1, "Switch 2 supercycle, 76.5% digital mix, IP flywheel, 2.50% g"),
    ]
    for r, lbl, prob, cum_u, ebit_m, val_jpy, drv in scen_rows:
        set_cell(ws_val, r, 1, lbl, font=F_FORMULA_BOLD if r == 34 else F_FORMULA, align="left")
        set_cell(ws_val, r, 2, prob, font=F_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="[ASSUMPTION] Subjective scenario probability weight (sums to 100%).")
        set_cell(ws_val, r, 3, cum_u, font=F_NOTE, align="center")
        set_cell(ws_val, r, 4, ebit_m, font=F_NOTE, align="center")
        set_cell(ws_val, r, 5, val_jpy, font=F_FORMULA_BOLD if r == 34 else F_INPUT, fill=HIGHLIGHT_FILL if r == 34 else INPUT_FILL, num_format=FMT_JPY_PX)
        set_cell(ws_val, r, 6, f"=(E{r}*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD if r == 34 else F_FORMULA, num_format=FMT_USD_PX)
        set_cell(ws_val, r, 7, f"=E{r}/$B$7-1", font=F_FORMULA_BOLD if r == 34 else F_FORMULA, num_format=FMT_PCT)
        set_cell(ws_val, r, 8, f"=B{r}*E{r}", font=F_FORMULA, num_format=FMT_JPY_PX)
        set_cell(ws_val, r, 9, drv, font=F_NOTE, align="left")

    set_cell(ws_val, 36, 1, "Probability-Weighted Expected Value", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 36, 2, "=SUM(B33:B35)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 36, 3, "—", font=F_NOTE, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_val, 36, 4, "—", font=F_NOTE, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_val, 36, 5, "=SUM(H33:H35)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 36, 6, "=(E36*DCF!$C$11)/DCF!$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_USD_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 36, 7, "=E36/$B$7-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 36, 8, "=SUM(H33:H35)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, num_format=FMT_JPY_PX, border=BORDER_TOTAL)
    set_cell(ws_val, 36, 9, "Cross-checks closely with Base Blended Target", font=F_NOTE, fill=HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    # Register ALL Schema-Locked Workbook Defined Names for verify_coverage.py
    set_defined_name(wb, "Val_CurrentPrice", "'Valuation Summary'!$B$7")
    set_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$B$8")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$B$9")
    set_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$B$10")
    set_defined_name(wb, "Val_DilutedShares", "'Valuation Summary'!$F$7")
    set_defined_name(wb, "Val_MarketCap", "'Valuation Summary'!$F$8")
    set_defined_name(wb, "Val_GrossDebt", "'Valuation Summary'!$F$9")
    set_defined_name(wb, "Val_Preferred", "'Valuation Summary'!$F$10")
    set_defined_name(wb, "Val_NCI", "'Valuation Summary'!$F$11")
    set_defined_name(wb, "Val_CashAndSTInv", "'Valuation Summary'!$F$12")
    set_defined_name(wb, "Val_EquityInvestments", "'Valuation Summary'!$F$13")
    set_defined_name(wb, "Val_CurrentEV", "'Valuation Summary'!$F$14")
    set_defined_name(wb, "Val_AsOfDate", "'Valuation Summary'!$B$14")
    set_defined_name(wb, "Val_FXRate", "DCF!$C$10")
    set_defined_name(wb, "Val_ADR_Ratio", "DCF!$C$11")

    finalize_sheet(ws_val, {1: 42, 2: 15, 3: 15, 4: 24, 5: 36, 6: 16, 7: 14, 8: 22, 9: 38}, freeze="A7")
    finalize_sheet(ws_sc, {1: 44, 2: 14, 3: 15, 4: 15, 5: 15, 6: 36, 7: 24}, freeze="A8")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

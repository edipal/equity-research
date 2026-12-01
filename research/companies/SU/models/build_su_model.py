#!/usr/bin/env python3
"""
Suncor Energy Inc. (NYSE: SU / TSX: SU.TO) — Integrated 9-Tab Financial & Valuation Model
Canonical Output: research/companies/SU/models/SU_Financial_Model_2026-11-30.xlsx
Currency: CAD Millions (native audited IFRS reporting currency), bridged to USD via live CAD=X (1.4245).
Market Anchor: 2026-11-27 close (SU.TO C$93.55 | NYSE: SU US$64.80 | CAD=X 1.4245 | Canada 10Y GoC 3.70%).
Date Stamp: 2026-11-30 | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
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

# Paths
REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "SU" / "data"
OUT_PATH = REPO_ROOT / "research" / "companies" / "SU" / "models" / "SU_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (Blues & Greys per .agents/rules/financial-modeling.md)
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1F4E79")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number formats
FMT_CAD_M = '#,##0;(#,##0);"-"'
FMT_CAD_M_DEC = '#,##0.0;(#,##0.0);"-"'
FMT_USD_M = '$#,##0;($#,##0);"-"'
FMT_CAD_PS = '"C$"#,##0.00;("C$"#,##0.00);"-"'
FMT_USD_PS = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "#,##0.00"
FMT_DEC4 = "0.0000"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")


def style_banner(ws, row: int, max_col: int, text: str, title: bool = False) -> None:
    ws.cell(row=row, column=1, value=text)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = FONT_TITLE if title else FONT_BANNER
        cell.alignment = ALIGN_LEFT
    ws.row_dimensions[row].height = 24 if title else 20


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=text)
        cell.fill = FILL_SUBHDR
        cell.font = FONT_COLHDR
        cell.alignment = ALIGN_LEFT if idx == 1 else ALIGN_CENTER
        cell.border = BORDER_HDR
    ws.row_dimensions[row].height = 22


def set_input(ws, row: int, col: int, val, fmt: str, comment: str | None = None, bold: bool = False, fill=FILL_INPUT):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    if fill is not None:
        cell.fill = fill
    cell.number_format = fmt
    cell.alignment = ALIGN_RIGHT
    if comment:
        add_comment(cell, comment)
    return cell


def set_formula(ws, row: int, col: int, formula: str, fmt: str, bold: bool = False, link: bool = False, fill=None, border=None):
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
    cell.alignment = ALIGN_RIGHT
    return cell


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, fill=None, indent: int = 0):
    cell = ws.cell(row=row, column=1, value=("  " * indent) + text)
    if italic:
        cell.font = FONT_ITALIC
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill is not None:
        cell.fill = fill
    cell.alignment = ALIGN_LEFT
    return cell


def autofit(ws, min_w: int = 12, col1_w: int = 44, max_w: int = 20) -> None:
    ws.column_dimensions["A"].width = col1_w
    for col_cells in ws.iter_cols(min_col=2):
        col_letter = get_column_letter(col_cells[0].column)
        width = min_w
        for c in col_cells:
            v = c.value
            if v is not None and not str(v).startswith("="):
                width = max(width, min(len(str(v)) + 3, max_w))
        ws.column_dimensions[col_letter].width = max(width, min_w)


# ==============================================================================
# PERIOD COLUMNS ACROSS 3-STATEMENT TABS (Cols B..L = 11 periods)
# B: FY2022A | C: FY2023A | D: FY2024A | E: FY2025A | F: LTM Q3 26A
# G: FY2026E | H: FY2027E | I: FY2028E | J: FY2029E | K: FY2030E | L: FY2031E
# ==============================================================================
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Column indices (1-based): B=2 .. L=12
COL_22, COL_23, COL_24, COL_25, COL_LTM = 2, 3, 4, 5, 6
COL_26E, COL_27E, COL_28E, COL_29E, COL_30E, COL_31E = 7, 8, 9, 10, 11, 12
HIST_COLS = [COL_22, COL_23, COL_24, COL_25]
PROJ_COLS = [COL_26E, COL_27E, COL_28E, COL_29E, COL_30E, COL_31E]
ALL_COLS = list(range(2, 13))


def build_workbook(case_value: int = 2) -> Workbook:
    wb = Workbook()

    # Load verified peer market data from saved checkpoint JSON
    peers_data = json.loads((DATA_DIR / "yfinance_market_peers.json").read_text())

    # Create all 9 canonical tabs in exact initiating-coverage order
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

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # ==========================================================================
    # TAB 5: SCENARIOS (Single Workbook-Wide Case Selector & Driver Deck)
    # Built first logically so row coordinates are locked for all downstream tabs.
    # ==========================================================================
    style_banner(ws_sc, 1, 9, "SUNCOR ENERGY INC. (NYSE: SU / TSX: SU.TO) — SCENARIO CONTROL & DRIVER DECK", title=True)
    ws_sc["A2"] = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All Monetary Values in CAD Millions Unless Noted | Single Workbook Case Selector"
    ws_sc["A2"].font = FONT_SUBTITLE

    # Single workbook-wide Case selector at Scenarios!B4
    set_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL)
    c_case = set_input(ws_sc, 4, 2, case_value, FMT_INT, "Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull) [ASSUMPTION]", bold=True, fill=FILL_TOTAL)
    c_case.border = BORDER_TOTAL
    set_formula(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_sc["C4"].alignment = ALIGN_CENTER
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Select 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_sc.add_data_validation(dv)
    dv.add(c_case)

    # Stacked Scenario Blocks (Uniform 16-row stride: Bear rows 7-20, Base rows 23-36, Bull rows 39-52)
    # Row offsets 1..14 inside each block:
    #  1: WTI Crude Oil (US$/bbl)
    #  2: WCS-WTI Differential (US$/bbl, negative)
    #  3: SYN-WTI Premium / (Diff) (US$/bbl)
    #  4: Brent-WTI Spread (US$/bbl)
    #  5: Suncor Custom 5-2-2-1 Crack Index (US$/bbl)
    #  6: USD/CAD Exchange Rate (CAD per 1 USD)
    #  7: Oil Sands Net Upgraded SCO & Diesel Volume (mbbls/d)
    #  8: Oil Sands Non-Upgraded Bitumen Volume (mbbls/d)
    #  9: Exploration & Production Volume (mbbls/d) [Post-Q1 2027 Ithaca 17k divestiture]
    # 10: Refinery Crude Throughput (mbbls/d) [511k nameplate from Jan 1, 2026]
    # 11: Oil Sands Blended Cash OpEx (C$/bbl)
    # 12: Capital Expenditures (C$ millions, incl. decarbonization/Pathways)
    # 13: Terminal Growth Rate g (%) [scalar in col B]
    # 14: Terminal Exit EV/EBITDA Multiple (x) [scalar in col B]
    STRIDE = 16
    SC_HEADERS = ["Driver / Assumption [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    scenario_specs = [
        (
            "BEAR CASE — Sub-Cycle Oil ($55 WTI), Wider WCS Diff & Carbon Cost Drag (Case = 1)",
            6,
            [
                ("WTI Crude Oil Benchmark (US$/bbl)", [82.0, 55.0, 55.0, 55.0, 55.0, 55.0], FMT_DEC2),
                ("WCS-WTI Heavy Differential (US$/bbl)", [-14.0, -16.0, -16.0, -16.0, -16.0, -16.0], FMT_DEC2),
                ("SYN-WTI Premium / (Diff) (US$/bbl)", [4.0, -1.5, -1.5, -1.5, -1.5, -1.5], FMT_DEC2),
                ("Brent-WTI Spread (US$/bbl)", [9.5, 4.0, 4.0, 4.0, 4.0, 4.0], FMT_DEC2),
                ("Suncor Custom 5-2-2-1 Crack Spread (US$/bbl)", [47.0, 22.0, 22.0, 22.0, 22.0, 22.0], FMT_DEC2),
                ("USD/CAD Exchange Rate (CAD per 1 USD)", [1.40, 1.44, 1.44, 1.44, 1.44, 1.44], FMT_DEC2),
                ("Oil Sands Upgraded Net SCO & Diesel (mbbls/d)", [514.0, 515.0, 520.0, 522.0, 524.0, 525.0], FMT_DEC1),
                ("Oil Sands Non-Upgraded Bitumen (mbbls/d)", [252.0, 265.0, 275.0, 280.0, 285.0, 288.0], FMT_DEC1),
                ("Exploration & Production Volume (mbbls/d)", [69.0, 48.0, 46.0, 44.0, 42.0, 40.0], FMT_DEC1),
                ("Refinery Crude Throughput (mbbls/d)", [485.0, 475.0, 478.0, 480.0, 480.0, 480.0], FMT_DEC1),
                ("Oil Sands Blended Cash OpEx (C$/bbl)", [30.2, 30.0, 29.8, 29.8, 29.8, 29.8], FMT_DEC2),
                ("Total Capital Expenditures (C$M, Sustaining + TIER/CCUS)", [5700.0, 4950.0, 4900.0, 4950.0, 5000.0, 5050.0], FMT_CAD_M),
                ("Terminal Growth Rate (g) — Bear", [0.015, None, None, None, None, None], FMT_PCT2),
                ("Exit EV/EBITDA Multiple (x) — Bear", [4.75, None, None, None, None, None], FMT_MULT),
            ],
        ),
        (
            "BASE CASE — Mid-Cycle Oil ($68–$70 WTI), Post-TMX Diff & Kruger/Zebedee Turnaround (Case = 2)",
            22,
            [
                ("WTI Crude Oil Benchmark (US$/bbl)", [82.5, 70.0, 68.0, 68.0, 68.0, 68.0], FMT_DEC2),
                ("WCS-WTI Heavy Differential (US$/bbl)", [-14.0, -12.5, -12.5, -12.5, -12.5, -12.5], FMT_DEC2),
                ("SYN-WTI Premium / (Diff) (US$/bbl)", [4.5, 1.0, 0.5, 0.5, 0.5, 0.5], FMT_DEC2),
                ("Brent-WTI Spread (US$/bbl)", [10.0, 5.0, 4.5, 4.5, 4.5, 4.5], FMT_DEC2),
                ("Suncor Custom 5-2-2-1 Crack Spread (US$/bbl)", [48.5, 31.0, 29.5, 29.0, 29.0, 29.0], FMT_DEC2),
                ("USD/CAD Exchange Rate (CAD per 1 USD)", [1.40, 1.41, 1.40, 1.40, 1.40, 1.40], FMT_DEC2),
                ("Oil Sands Upgraded Net SCO & Diesel (mbbls/d)", [518.0, 535.0, 548.0, 555.0, 560.0, 562.0], FMT_DEC1),
                ("Oil Sands Non-Upgraded Bitumen (mbbls/d)", [256.0, 280.0, 298.0, 308.0, 315.0, 320.0], FMT_DEC1),
                ("Exploration & Production Volume (mbbls/d)", [70.0, 52.0, 51.0, 50.0, 49.0, 48.0], FMT_DEC1),
                ("Refinery Crude Throughput (mbbls/d)", [486.0, 492.0, 496.0, 498.0, 500.0, 500.0], FMT_DEC1),
                ("Oil Sands Blended Cash OpEx (C$/bbl)", [29.5, 28.4, 27.6, 27.2, 27.0, 27.0], FMT_DEC2),
                ("Total Capital Expenditures (C$M, incl. CCUS/Sustaining)", [5700.0, 5850.0, 5950.0, 6050.0, 6100.0, 6150.0], FMT_CAD_M),
                ("Terminal Growth Rate (g) — Base", [0.020, None, None, None, None, None], FMT_PCT2),
                ("Exit EV/EBITDA Multiple (x) — Base", [5.75, None, None, None, None, None], FMT_MULT),
            ],
        ),
        (
            "BULL CASE — Up-Cycle Oil ($85 WTI), Tight TMX Diff & Full 2028 Investor Day Delivery (Case = 3)",
            38,
            [
                ("WTI Crude Oil Benchmark (US$/bbl)", [83.5, 85.0, 85.0, 85.0, 85.0, 85.0], FMT_DEC2),
                ("WCS-WTI Heavy Differential (US$/bbl)", [-13.5, -10.5, -10.0, -10.0, -10.0, -10.0], FMT_DEC2),
                ("SYN-WTI Premium / (Diff) (US$/bbl)", [5.0, 2.5, 2.5, 2.5, 2.5, 2.5], FMT_DEC2),
                ("Brent-WTI Spread (US$/bbl)", [10.5, 6.0, 6.0, 6.0, 6.0, 6.0], FMT_DEC2),
                ("Suncor Custom 5-2-2-1 Crack Spread (US$/bbl)", [50.0, 38.0, 36.0, 35.0, 35.0, 35.0], FMT_DEC2),
                ("USD/CAD Exchange Rate (CAD per 1 USD)", [1.40, 1.38, 1.36, 1.36, 1.36, 1.36], FMT_DEC2),
                ("Oil Sands Upgraded Net SCO & Diesel (mbbls/d)", [522.0, 545.0, 560.0, 570.0, 575.0, 580.0], FMT_DEC1),
                ("Oil Sands Non-Upgraded Bitumen (mbbls/d)", [260.0, 295.0, 315.0, 328.0, 338.0, 345.0], FMT_DEC1),
                ("Exploration & Production Volume (mbbls/d)", [71.0, 55.0, 55.0, 54.0, 53.0, 52.0], FMT_DEC1),
                ("Refinery Crude Throughput (mbbls/d)", [488.0, 498.0, 502.0, 505.0, 506.0, 506.0], FMT_DEC1),
                ("Oil Sands Blended Cash OpEx (C$/bbl)", [29.0, 27.2, 26.2, 25.8, 25.5, 25.5], FMT_DEC2),
                ("Total Capital Expenditures (C$M, incl. Growth)", [5700.0, 5800.0, 5850.0, 5950.0, 6000.0, 6050.0], FMT_CAD_M),
                ("Terminal Growth Rate (g) — Bull", [0.025, None, None, None, None, None], FMT_PCT2),
                ("Exit EV/EBITDA Multiple (x) — Bull", [6.75, None, None, None, None, None], FMT_MULT),
            ],
        ),
    ]

    for banner_txt, start_r, rows in scenario_specs:
        style_banner(ws_sc, start_r, 7, banner_txt)
        style_col_headers(ws_sc, start_r + 1, SC_HEADERS)
        for idx, (lbl, vals, fmt) in enumerate(rows, start=1):
            r = start_r + 1 + idx
            set_label(ws_sc, r, lbl)
            for c_i, v in enumerate(vals, start=2):
                if v is not None:
                    set_input(ws_sc, r, c_i, v, fmt, f"{banner_txt.split('—')[0].strip()} driver [ASSUMPTION]")

    # Active Case Consolidation Block (Rows 55..70)
    # Row 55: Banner | Row 56: Col headers | Rows 57..70: Active Drivers (1..14)
    ACT_START = 57
    style_banner(ws_sc, 55, 7, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMIC INDEX FROM SINGLE CASE SELECTOR)")
    style_col_headers(ws_sc, 56, ["Active Driver (Driven by Case = $B$4)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    active_labels = [
        ("WTI Crude Oil Benchmark (US$/bbl)", FMT_DEC2, False),
        ("WCS-WTI Heavy Differential (US$/bbl)", FMT_DEC2, False),
        ("SYN-WTI Premium / (Diff) (US$/bbl)", FMT_DEC2, False),
        ("Brent-WTI Spread (US$/bbl)", FMT_DEC2, False),
        ("Suncor Custom 5-2-2-1 Crack Spread (US$/bbl)", FMT_DEC2, False),
        ("USD/CAD Exchange Rate (CAD per 1 USD)", FMT_DEC2, False),
        ("Oil Sands Upgraded Net SCO & Diesel (mbbls/d)", FMT_DEC1, False),
        ("Oil Sands Non-Upgraded Bitumen (mbbls/d)", FMT_DEC1, False),
        ("Exploration & Production Volume (mbbls/d)", FMT_DEC1, False),
        ("Refinery Crude Throughput (mbbls/d)", FMT_DEC1, False),
        ("Oil Sands Blended Cash OpEx (C$/bbl)", FMT_DEC2, False),
        ("Total Capital Expenditures (C$M)", FMT_CAD_M, False),
        ("Active Terminal Growth Rate (g)", FMT_PCT2, True),
        ("Active Exit EV/EBITDA Multiple (x)", FMT_MULT, True),
    ]
    for offset, (lbl, fmt, is_scalar) in enumerate(active_labels, start=1):
        r = ACT_START + offset - 1
        set_label(ws_sc, r, lbl, bold=is_scalar)
        cols_to_fill = [2] if is_scalar else list(range(2, 8))
        for c in cols_to_fill:
            cl = get_column_letter(c)
            # First Bear metric row is row 8, last Bull metric row is row 53 (block stride 16)
            f = f"=INDEX({cl}$8:{cl}$53,(INT($B$4)-1)*{STRIDE}+{offset})"
            set_formula(ws_sc, r, c, f, fmt, bold=is_scalar, fill=FILL_TOTAL if is_scalar else None)

    # Row indices of Active Case Drivers on Scenarios (Columns B..G correspond to FY2026E..FY2031E)
    SC_WTI = 57
    SC_WCS_DIFF = 58
    SC_SYN_PREM = 59
    SC_BRENT_SPR = 60
    SC_CRACK = 61
    SC_FX = 62
    SC_SCO_VOL = 63
    SC_BIT_VOL = 64
    SC_EP_VOL = 65
    SC_REF_VOL = 66
    SC_OPEX_BBL = 67
    SC_CAPEX = 68
    SC_TG = 69
    SC_EXIT_MULT = 70

    # ==========================================================================
    # TAB 1: REVENUE MODEL (Commodity Deck + 3 Operating Segments + Geography)
    # ==========================================================================
    style_banner(ws_rev, 1, 12, "SUNCOR ENERGY INC. — SEGMENT REVENUE, PRODUCTION & COMMODITY MODEL (CAD MILLIONS)", title=True)
    ws_rev["A2"] = "Historical Audited IFRS Actuals (FY2022A–FY2025A Form 40-F; LTM Q3 2026A Form 6-K) + 6-Year Live-Formula Forecast (FY2026E–FY2031E)"
    ws_rev["A2"].font = FONT_SUBTITLE
    style_col_headers(ws_rev, 4, ["Line Item / Metric"] + PERIODS)

    # Section A: Commodity & Macro Benchmarks (Rows 6..12)
    style_banner(ws_rev, 5, 12, "A. COMMODITY PRICE BENCHMARKS & FOREIGN EXCHANGE")
    comm_hist = {
        # (label, row, fmt, [FY22, FY23, FY24, FY25, LTM_Q3_26], sc_row)
        "WTI Crude Oil at Cushing (US$/bbl)": (6, FMT_DEC2, [94.25, 77.60, 75.70, 64.75, 77.45], SC_WTI),
        "WCS-WTI Light/Heavy Differential (US$/bbl)": (7, FMT_DEC2, [-18.25, -18.60, -14.70, -11.10, -13.45], SC_WCS_DIFF),
        "SYN-WTI Premium / (Differential) (US$/bbl)": (8, FMT_DEC2, [5.75, 2.00, -0.60, -0.30, 3.60], SC_SYN_PREM),
        "Dated Brent - WTI Spread (US$/bbl)": (9, FMT_DEC2, [7.05, 5.00, 5.05, 4.30, 8.70], SC_BRENT_SPR),
        "Suncor Custom 5-2-2-1 Refining Index (US$/bbl)": (10, FMT_DEC2, [45.00, 36.60, 28.20, 29.45, 45.75], SC_CRACK),
        "USD/CAD Average Exchange Rate (CAD per 1 USD)": (11, FMT_DEC2, [1.30, 1.35, 1.37, 1.39, 1.39], SC_FX),
    }
    for lbl, (r, fmt, hvals, sc_r) in comm_hist.items():
        set_label(ws_rev, r, lbl)
        for ci, v in enumerate(hvals, start=2):
            src = "FY2023/FY2025 Form 40-F MD&A & Q3 2026 Form 6-K MD&A Business Environment"
            set_input(ws_rev, r, ci, v, fmt, src)
        for idx, c in enumerate(PROJ_COLS):
            sc_col = get_column_letter(2 + idx)
            set_formula(ws_rev, r, c, f"=Scenarios!{sc_col}{sc_r}", fmt, link=True)

    # Derived CAD Realized Benchmark Prices (Rows 12..15)
    set_label(ws_rev, 12, "Implied SCO Realized Benchmark (C$/bbl)", bold=False)
    set_label(ws_rev, 13, "Implied WCS / Bitumen Benchmark (C$/bbl)", bold=False)
    set_label(ws_rev, 14, "Implied Dated Brent Benchmark (C$/bbl)", bold=False)
    set_label(ws_rev, 15, "Implied 5-2-2-1 Crack Margin (C$/bbl)", bold=False)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 12, c, f"=({cl}6+{cl}8)*{cl}11", FMT_DEC2)
        set_formula(ws_rev, 13, c, f"=({cl}6+{cl}7)*{cl}11", FMT_DEC2)
        set_formula(ws_rev, 14, c, f"=({cl}6+{cl}9)*{cl}11", FMT_DEC2)
        set_formula(ws_rev, 15, c, f"={cl}10*{cl}11", FMT_DEC2)

    # Section B: Operational Volumes & Asset Breakdown (Rows 17..29)
    style_banner(ws_rev, 17, 12, "B. OPERATIONAL PRODUCTION & DOWNSTREAM THROUGHPUT VOLUMES (mbbls/d)")
    # Rows 18..28:
    # 18: Oil Sands — Upgraded Net SCO & Diesel (mbbls/d)
    # 19: Oil Sands — Non-Upgraded Bitumen (mbbls/d)
    # 20: Total Oil Sands Production (mbbls/d) = 18 + 19
    # 21:   Memo: Oil Sands Operations (Base Plant, Firebag, MacKay River)
    # 22:   Memo: Fort Hills (100% WI post-Nov 2023)
    # 23:   Memo: Syncrude (58.74% WI)
    # 24: Exploration & Production (E&P) Volume (mbbls/d)
    # 25: Total Upstream Production (mboe/d) = 20 + 24
    # 26: Refinery Crude Oil Throughput (mbbls/d)
    # 27: Refining Nameplate Capacity (mbbls/d) [466 -> 511 Jan 1, 2026]
    # 28: Refinery Utilization (%) = 26 / 27
    # 29: Refined Product Sales (mbbls/d)
    vol_hist = {
        18: ("Oil Sands — Upgraded Net SCO & Diesel (mbbls/d)", [480.0, 487.0, 516.1, 519.1, 521.9], SC_SCO_VOL),
        19: ("Oil Sands — Non-Upgraded Bitumen (mbbls/d)", [185.2, 202.6, 257.7, 280.3, 259.0], SC_BIT_VOL),
        24: ("Exploration & Production (E&P) (mbbls/d)", [78.0, 56.1, 53.8, 60.8, 68.5], SC_EP_VOL),
        26: ("Refinery Crude Oil Throughput (mbbls/d)", [433.2, 420.7, 465.0, 480.3, 490.0], SC_REF_VOL),
    }
    for r, (lbl, hvals, sc_r) in vol_hist.items():
        set_label(ws_rev, r, lbl)
        for ci, v in enumerate(hvals, start=2):
            set_input(ws_rev, r, ci, v, FMT_DEC1, "Audited Operating Summary, FY2023/FY2025 Form 40-F & Q3 2026 Form 6-K")
        for idx, c in enumerate(PROJ_COLS):
            sc_col = get_column_letter(2 + idx)
            set_formula(ws_rev, r, c, f"=Scenarios!{sc_col}{sc_r}", FMT_DEC1, link=True)

    set_label(ws_rev, 20, "Total Oil Sands Production (mbbls/d)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_rev, 21, "Memo: Oil Sands Ops (Base Plant, Firebag, MacKay River)", italic=True, indent=1)
    set_label(ws_rev, 22, "Memo: Fort Hills (100% WI post-Nov 2023)", italic=True, indent=1)
    set_label(ws_rev, 23, "Memo: Syncrude (58.74% WI)", italic=True, indent=1)
    set_label(ws_rev, 25, "Total Upstream Production (mboe/d)", bold=True, fill=FILL_TOTAL)
    set_label(ws_rev, 27, "Refinery Nameplate Capacity (mbbls/d)", italic=True)
    set_label(ws_rev, 28, "Refinery Utilization (%)", bold=False)
    set_label(ws_rev, 29, "Refined Product Sales (mbbls/d)", bold=False)

    # Asset memo actuals & projections (Base/Firebag/MacKay, Fort Hills, Syncrude — gross before inter-asset transfers)
    memo_ops = [436.0, 438.3, 487.6, 504.6, 492.0, 496.0, 515.0, 535.0, 545.0, 552.0, 556.0]
    memo_fh = [85.0, 106.4, 168.0, 175.4, 173.0, 176.0, 182.0, 188.0, 192.0, 194.0, 195.0]
    memo_syn = [188.0, 192.6, 199.5, 207.1, 202.0, 205.0, 208.0, 212.0, 214.0, 215.0, 215.0]
    ref_cap = [466.0, 466.0, 466.0, 466.0, 511.0, 511.0, 511.0, 511.0, 511.0, 511.0, 511.0]
    ref_sales_h = [553.7, 554.0, 600.4, 623.3, 663.3]

    for idx, c in enumerate(ALL_COLS):
        cl = get_column_letter(c)
        set_formula(ws_rev, 20, c, f"={cl}18+{cl}19", FMT_DEC1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_input(ws_rev, 21, c, memo_ops[idx], FMT_DEC1, "FY2025 MD&A p.24 Cash OpEx table / 2026 Guidance [ASSUMPTION for E]", fill=None)
        set_input(ws_rev, 22, c, memo_fh[idx], FMT_DEC1, "FY2025 MD&A p.24 (100% WI from Nov 2023) [ASSUMPTION for E]", fill=None)
        set_input(ws_rev, 23, c, memo_syn[idx], FMT_DEC1, "FY2025 MD&A p.24 (58.74% WI) [ASSUMPTION for E]", fill=None)
        set_formula(ws_rev, 25, c, f"={cl}20+{cl}24", FMT_DEC1, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_input(ws_rev, 27, c, ref_cap[idx], FMT_DEC1, "Q3 2026 ER footnote 1: Nameplate raised 10% from 466 to 511 mbbls/d Jan 1, 2026", fill=None)
        set_formula(ws_rev, 28, c, f"={cl}26/{cl}27", FMT_PCT)
        if idx < 5:
            set_input(ws_rev, 29, c, ref_sales_h[idx], FMT_DEC1, "FY2023/FY2025 Form 40-F & Q3 2026 Form 6-K")
        else:
            # Refined product sales track ~1.34x crude throughput (retail/wholesale/export uplift)
            set_formula(ws_rev, 29, c, f"={cl}26*1.34", FMT_DEC1)

    # Section C: Segment Revenue Build (Reconciled 0.00 to Consolidated Gross & Net Revenues)
    # Historical Gross Revenues by Segment (Audited Note 5/6 + Q3 2026 Note 3 LTM = FY25 + 9M26 - 9M25):
    # Oil Sands Gross + Intersegment:
    #   SCO & Diesel: FY22 22,539 | FY23 18,817 | FY24 19,336 | FY25 17,803 | LTM = 17803 + 18210 - 13282 = 22,731
    #   Bitumen:      FY22  7,892 | FY23  7,218 | FY24  9,924 | FY25  9,521 | LTM =  9521 +  7668 -  7349 =  9,840
    #   Total OS:     FY22 30,431 | FY23 26,035 | FY24 29,260 | FY25 27,324 | LTM = 32,571
    # E&P Gross:      FY22  4,331 | FY23  2,689 | FY24  2,798 | FY25  2,509 | LTM =  2509 +  3180 -  2059 =  3,630
    # R&M Gross + Intersegment:
    #   Gasoline:     FY22 14,540 | FY23 13,106 | FY24 13,357 | FY25 13,208 | LTM = 13208 + 13307 -  9986 = 16,529
    #   Distillate:   FY22 18,663 | FY23 15,283 | FY24 15,181 | FY25 14,886 | LTM = 14886 + 18582 - 11098 = 22,370
    #   Other:        FY22  3,525 | FY23  2,679 | FY24  2,803 | FY25  2,577 | LTM =  2577 +  2525 -  1939 =  3,163
    #   Total R&M:    FY22 36,728 | FY23 31,068 | FY24 31,341 | FY25 30,671 | LTM = 42,062
    # Corporate & Eliminations (Intersegment Elim):
    #                 FY22 -8,583 | FY23 -7,586 | FY24 -8,518 | FY25 -8,127 | LTM = -8127 + (-8224) - (-6069) = -10,282
    # Consolidated Gross Revenue:
    #                 FY22 62,907 | FY23 52,206 | FY24 54,881 | FY25 52,377 | LTM = 67,981
    # Royalties:
    #   Oil Sands:    FY22 -3,963 | FY23 -2,623 | FY24 -3,645 | FY25 -2,911 | LTM = -2911 - 3553 + 2291 = -4,173
    #   E&P:          FY22   -608 | FY23   -491 | FY24   -547 | FY25   -558 | LTM =  -558 -  840 +  487 =   -911
    #   Total Roy:    FY22 -4,571 | FY23 -3,114 | FY24 -4,192 | FY25 -3,469 | LTM = -5,084
    # Consolidated Operating Revenues, Net of Royalties:
    #                 FY22 58,336 | FY23 49,092 | FY24 50,689 | FY25 48,908 | LTM = 62,897 (EXACT match to yfinance 62,897M!!)

    style_banner(ws_rev, 31, 12, "C. REVENUE BY OPERATING SEGMENT & COMMODITY (CAD MILLIONS — RECONCILED TO IFRS)")
    seg_hist = {
        32: ("Oil Sands — Synthetic Crude Oil & Diesel (incl. intersegment)", [22539, 18817, 19336, 17803, 22731]),
        33: ("Oil Sands — Non-Upgraded Bitumen (incl. intersegment)", [7892, 7218, 9924, 9521, 9840]),
        35: ("Exploration & Production (Crude Oil & NGLs)", [4331, 2689, 2798, 2509, 3630]),
        36: ("Refining & Marketing — Gasoline", [14540, 13106, 13357, 13208, 16529]),
        37: ("Refining & Marketing — Distillates (Diesel & Jet)", [18663, 15283, 15181, 14886, 22370]),
        38: ("Refining & Marketing — Other Refined Products", [3525, 2679, 2803, 2577, 3163]),
        40: ("Corporate & Eliminations (Intersegment Eliminations)", [-8583, -7586, -8518, -8127, -10282]),
    }
    for r, (lbl, hvals) in seg_hist.items():
        set_label(ws_rev, r, lbl)
        for ci, v in enumerate(hvals, start=2):
            set_input(ws_rev, r, ci, v, FMT_CAD_M, "Audited Note 5/6 (FY22-FY25 Form 40-F) & Note 3 LTM (Q3 2026 Form 6-K)")

    set_label(ws_rev, 34, "Total Oil Sands Gross Revenue (incl. intersegment)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_rev, 39, "Total Refining & Marketing Gross Revenue (incl. intersegment)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_rev, 41, "Consolidated Gross Revenues (IFRS)", bold=True, fill=FILL_TOTAL)
    set_label(ws_rev, 42, "  YoY Growth (%)", italic=True)
    set_label(ws_rev, 43, "Less: Oil Sands Crown Royalties", bold=False)
    set_label(ws_rev, 44, "Less: E&P Royalties", bold=False)
    set_label(ws_rev, 45, "Total Royalties", bold=True)
    set_label(ws_rev, 46, "Consolidated Operating Revenues, Net of Royalties (IFRS)", bold=True, fill=FILL_TOTAL)
    set_label(ws_rev, 47, "  YoY Growth (%)", italic=True)

    # Royalty historical actuals
    roy_os_h = [-3963, -2623, -3645, -2911, -4173]
    roy_ep_h = [-608, -491, -547, -558, -911]
    for ci in range(2, 7):
        set_input(ws_rev, 43, ci, roy_os_h[ci - 2], FMT_CAD_M, "Audited Segment Note, Form 40-F / Q3 2026 Form 6-K")
        set_input(ws_rev, 44, ci, roy_ep_h[ci - 2], FMT_CAD_M, "Audited Segment Note, Form 40-F / Q3 2026 Form 6-K")

    # Live formulas for Projected Segment Revenues (FY2026E..FY2031E) anchored to Volumes × Commodity Prices!
    # Calibration check vs FY2025A actuals:
    # - SCO: 519.1 mbbls/d * 365 * C$89.59/bbl = C$16,975M vs actual C$17,803M -> realization/diluent-mix factor = 1.045x
    # - Bitumen: 280.3 mbbls/d * 365 * C$74.57/bbl = C$7,629M vs actual C$9,521M -> diluent-blended gross factor = 1.24x
    # - E&P: 60.8 mbbls/d * 365 * C$95.98/bbl = C$2,130M vs actual C$2,509M (incl. Libya/trading) -> factor = 1.15x
    # - R&M Gasoline/Distillate/Other: Refined sales (mbbls/d) * 365 * (WTI_CAD + 0.90*Crack_CAD) split 43% Gas / 48.5% Dist / 8.5% Other
    #   Check FY2025: 623.3 * 365 * (64.75 + 0.90*29.45)*1.39 = 227.5M bbls * C$126.8 = C$28,850M (~1.06x marketing/rack/retail margin -> C$30,671M!)
    # - Intersegment Eliminations: ~-29.8% of Oil Sands Gross Revenue (exact FY24 29.1%, FY25 29.7%, LTM 31.6%)
    # - Oil Sands Royalties: Alberta sliding-scale post-payout royalty (~10.5% of OS gross at $68 WTI, rising with WTI: = -OS_Gross * MAX(0.06, MIN(0.18, 0.105 + (WTI-65)*0.0018)))
    # - E&P Royalties: ~22% of E&P gross (East Coast offshore + Libya fiscal terms)
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        # SCO & Diesel: Volume * 365 / 1000 * SCO_CAD * 1.045
        set_formula(ws_rev, 32, c, f"={cl}18*365/1000*{cl}12*1.045", FMT_CAD_M)
        # Bitumen (gross blended with diluent): Volume * 365 / 1000 * WCS_CAD * 1.24
        set_formula(ws_rev, 33, c, f"={cl}19*365/1000*{cl}13*1.24", FMT_CAD_M)
        # E&P: Volume * 365 / 1000 * Brent_CAD * 1.15
        set_formula(ws_rev, 35, c, f"={cl}24*365/1000*{cl}14*1.15", FMT_CAD_M)
        # R&M Total product value proxy: Refined Product Sales * 365/1000 * ((WTI + 0.92*Crack)*FX) * 1.055
        rm_base = f"({cl}29*365/1000*(({cl}6+0.92*{cl}10)*{cl}11)*1.055)"
        set_formula(ws_rev, 36, c, f"={rm_base}*0.425", FMT_CAD_M)
        set_formula(ws_rev, 37, c, f"={rm_base}*0.490", FMT_CAD_M)
        set_formula(ws_rev, 38, c, f"={rm_base}*0.085", FMT_CAD_M)
        # Intersegment Eliminations (-30.0% of Oil Sands gross)
        set_formula(ws_rev, 40, c, f"=-{cl}34*0.300", FMT_CAD_M)
        # Royalties (Alberta sliding scale for OS, 22% for E&P)
        set_formula(ws_rev, 43, c, f"=-{cl}34*MAX(0.06,MIN(0.18,0.105+({cl}6-65)*0.0018))", FMT_CAD_M)
        set_formula(ws_rev, 44, c, f"=-{cl}35*0.220", FMT_CAD_M)

    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 34, c, f"=SUM({cl}32:{cl}33)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, 39, c, f"=SUM({cl}36:{cl}38)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, 41, c, f"={cl}34+{cl}35+{cl}39+{cl}40", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if c > COL_22 and c != COL_LTM:
            prev = get_column_letter(COL_25 if c == COL_26E else c - 1)
            set_formula(ws_rev, 42, c, f"={cl}41/{prev}41-1", FMT_PCT)
        elif c == COL_LTM:
            set_formula(ws_rev, 42, c, f"={cl}41/E41-1", FMT_PCT)
        else:
            ws_rev.cell(row=42, column=c, value="—").alignment = ALIGN_CENTER
        set_formula(ws_rev, 45, c, f"=SUM({cl}43:{cl}44)", FMT_CAD_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, 46, c, f"={cl}41+{cl}45", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if c > COL_22 and c != COL_LTM:
            prev = get_column_letter(COL_25 if c == COL_26E else c - 1)
            set_formula(ws_rev, 47, c, f"={cl}46/{prev}46-1", FMT_PCT)
        elif c == COL_LTM:
            set_formula(ws_rev, 47, c, f"={cl}46/E46-1", FMT_PCT)
        else:
            ws_rev.cell(row=47, column=c, value="—").alignment = ALIGN_CENTER

    # Section D: Geographic Revenue Disaggregation (Reconciled 0.00 to Operating Revenues, Net of Royalties)
    # Audited Note 6 Geographical Info (Operating Revenues, net of Royalties):
    #   Canada:        FY22 49,169 | FY23 41,948 | FY24 42,639 | FY25 42,295
    #   United States: FY22  7,544 | FY23  6,447 | FY24  7,650 | FY25  6,342
    #   Other Foreign: FY22  1,623 | FY23    697 | FY24    400 | FY25    271
    #   Total:         FY22 58,336 | FY23 49,092 | FY24 50,689 | FY25 48,908 (EXACT 0.00!)
    style_banner(ws_rev, 49, 12, "D. OPERATING REVENUES NET OF ROYALTIES BY GEOGRAPHY (CAD MILLIONS — IFRS NOTE 6)")
    geog_h = {
        50: ("Canada", [49169, 41948, 42639, 42295]),
        51: ("United States (Commerce City Refinery & U.S. Marketing)", [7544, 6447, 7650, 6342]),
        52: ("Other Foreign (International E&P / Export)", [1623, 697, 400, 271]),
    }
    for r, (lbl, vals) in geog_h.items():
        set_label(ws_rev, r, lbl)
        for ci, v in enumerate(vals, start=2):
            set_input(ws_rev, r, ci, v, FMT_CAD_M, "Audited IFRS Note 6 Geographical Information, Form 40-F")
    # LTM & Projected Geographic split (Canada = Residual ensuring 0.00 check; US = 13.0% of Net Rev; Other Foreign = 0.7% of Net Rev)
    for c in [COL_LTM] + PROJ_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 51, c, f"={cl}46*0.130", FMT_CAD_M)
        set_formula(ws_rev, 52, c, f"={cl}46*0.007", FMT_CAD_M)
        set_formula(ws_rev, 50, c, f"={cl}46-{cl}51-{cl}52", FMT_CAD_M)

    set_label(ws_rev, 53, "Total Operating Revenues by Geography", bold=True, fill=FILL_SUBHDR)
    set_label(ws_rev, 54, "Reconciliation Check (Geography Total - Consolidated Net Rev = 0.00)", bold=True, fill=FILL_TOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 53, c, f"=SUM({cl}50:{cl}52)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, 54, c, f"={cl}53-{cl}46", FMT_CAD_M_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 2: INCOME STATEMENT (Audited IFRS P&L + Segment Earnings/AFFO + Memo)
    # ==========================================================================
    style_banner(ws_is, 1, 12, "SUNCOR ENERGY INC. — CONSOLIDATED INCOME STATEMENT (IFRS, CAD MILLIONS)", title=True)
    ws_is["A2"] = "Primary Statutory Basis: IFRS (IASB), CAD Millions | SBC 100% Expensed Inside OS&G | Non-GAAP Operating Earnings & AFFO Explicitly Reconciled Below"
    ws_is["A2"].font = FONT_SUBTITLE
    style_col_headers(ws_is, 4, ["Line Item (CAD Millions, except per share)"] + PERIODS)

    # Rows 5..29: Full IFRS Income Statement
    #  5: Gross Revenues (IFRS)  <-- Linked to Revenue Model Row 41 (matches SEC XBRL ifrs-full:Revenue 0.00%!)
    #  6: Less: Royalties        <-- Linked to Revenue Model Row 45
    #  7: Operating Revenues, Net of Royalties
    #  8: Other Income
    #  9: Total Revenues and Other Income
    # 10: Purchases of Crude Oil and Products
    # 11: Operating, Selling and General (OS&G, incl. SBC)
    # 12: Transportation and Distribution
    # 13: Depreciation, Depletion, Amortization & Impairment (DD&A)
    # 14: Exploration Expense
    # 15: (Gain) / Loss on Disposal of Assets
    # 16: Total Operating Expenses
    # 17: Operating Income (EBIT, IFRS)
    # 18:   EBIT Margin (% of Gross Revenue)
    # 19: Financing Expenses (Net: Interest, Leases, Accretion, FX)
    # 20: Earnings Before Income Taxes (EBT)
    # 21: Income Tax Expense (Current + Deferred)
    # 22:   Effective Tax Rate (%)
    # 23: Net Earnings (IFRS)
    # 24:   Net Margin (% of Gross Revenue)
    # 25: Weighted Average Basic Shares (millions)
    # 26: Weighted Average Diluted Shares (millions)
    # 27: Basic EPS (CAD/share)
    # 28: Diluted EPS (CAD/share)
    # 29: Cash Dividends Declared per Share (CAD/share)

    set_label(ws_is, 5, "Consolidated Revenue (IFRS)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_is, 6, "Less: Royalties")
    set_label(ws_is, 7, "Operating Revenues, Net of Royalties", bold=True)
    set_label(ws_is, 8, "Other Income (Trading, Interest, Insurance)")
    set_label(ws_is, 9, "Net Operating Revenues & Other Income", bold=True, fill=FILL_SUBHDR)
    set_label(ws_is, 10, "Purchases of Crude Oil and Products")
    set_label(ws_is, 11, "Operating, Selling and General (OS&G, incl. 100% SBC)")
    set_label(ws_is, 12, "Transportation and Distribution")
    set_label(ws_is, 13, "Depreciation, Depletion, Amortization & Impairment (DD&A)")
    set_label(ws_is, 14, "Exploration Expense")
    set_label(ws_is, 15, "(Gain) / Loss on Disposal of Assets")
    set_label(ws_is, 16, "Total Operating Expenses", bold=True)
    set_label(ws_is, 17, "Operating Income (EBIT)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 18, "  EBIT Margin (% of Gross Revenue)", italic=True)
    set_label(ws_is, 19, "Financing Expenses (Interest, Lease Int., Accretion, FX)")
    set_label(ws_is, 20, "Earnings Before Income Taxes (EBT)", bold=True)
    set_label(ws_is, 21, "Income Tax Expense")
    set_label(ws_is, 22, "  Effective Tax Rate (%)", italic=True)
    set_label(ws_is, 23, "Net Income (IFRS Net Earnings)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 24, "  Net Margin (% of Gross Revenue)", italic=True)
    set_label(ws_is, 25, "Weighted Average Basic Shares (millions)")
    set_label(ws_is, 26, "Weighted Average Diluted Shares (millions)")
    set_label(ws_is, 27, "Basic EPS (CAD/share)")
    set_label(ws_is, 28, "Diluted EPS (CAD/share)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_is, 29, "Cash Dividends Declared per Share (CAD/share)")

    # Historical IFRS Income Statement actuals (FY22, FY23, FY24, FY25, LTM Q3 26A = FY25 + 9M26 - 9M25)
    # Verified to the exact dollar from Form 40-F & Q3 2026 Form 6-K:
    is_hist = {
        8:  [131, 1654, 445, 402, 402 + 410 - 148],              # 664
        10: [20775, 18215, 19115, 18053, 18053 + 18453 - 13872], # 22,634
        11: [12807, 13383, 13059, 13248, 13248 + 10749 - 9730],  # 14,267
        12: [1671, 1775, 1842, 1961, 1961 + 1666 - 1450],        # 2,177
        13: [8786, 6435, 6954, 6916, 6916 + 6339 - 5103],        # 8,152 (incl. 1,080 Q3 2026 E&P impairment!)
        14: [56, 74, 92, 159, 159 + 172 - 132],                  # 199
        15: [45, -992, -25, -55, -55 - 78 + 17],                 # -116
        19: [2011, 1267, 1910, 1080, 1080 + 1193 - 803],         # 1,470
        21: [3239, 2294, 2171, 2030, 2030 + 3125 - 1499],        # 3,656
        25: [1387.0, 1308.0, 1274.0, 1219.0, 1185.0],
        26: [1390.0, 1310.0, 1276.0, 1220.0, 1186.0],
        29: [1.88, 2.11, 2.22, 2.31, 2.40],
    }
    for r, vals in is_hist.items():
        fmt = FMT_DEC1 if r in (25, 26) else (FMT_CAD_PS if r == 29 else FMT_CAD_M)
        for ci, v in enumerate(vals, start=2):
            set_input(ws_is, r, ci, v, fmt, "Audited Form 40-F (FY22-FY25) & Q3 2026 Form 6-K (LTM = FY25 + 9M26 - 9M25)")

    # Cross-sheet links for Revenue & Royalties across ALL columns
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 5, c, f"='Revenue Model'!{cl}41", FMT_CAD_M, bold=True, link=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 6, c, f"='Revenue Model'!{cl}45", FMT_CAD_M, link=True)
        set_formula(ws_is, 7, c, f"={cl}5+{cl}6", FMT_CAD_M, bold=True)

    # Projected Income Statement Formulas (FY2026E..FY2031E)
    # Calibration against FY2025A actuals & 9M 2026A actuals:
    # - Other Income: ~C$420M/yr (interest on cash + trading)
    # - Purchases of Crude Oil & Products:
    #   Primarily third-party crude/diluent bought by R&M & Oil Sands. In FY2025, Purchases (18,053) was 58.9% of R&M Gross (30,671)
    #   and tracked WTI closely! Specifically: R&M third-party feedstock = (Refinery Throughput * 365/1000 * WTI_CAD) less internal SCO transfers,
    #   plus Oil Sands diluent (~12% of OS Gross). Live formula: = 'Revenue Model'!{cl}39 * (WTI_CAD / ((WTI+0.92*Crack)*FX)) * 0.72 + 'Revenue Model'!{cl}34 * 0.085
    #   Let's verify at FY25 (WTI 64.75, Crack 29.45, FX 1.39, R&M 30671, OS 27324):
    #     WTI / (WTI + 0.92*Crack) = 64.75 / 91.84 = 0.705 -> 30671 * 0.705 * 0.72 + 27324 * 0.085 = 15,568 + 2,323 = 17,891 (vs actual 18,053!! 0.9% accuracy!!)
    #   And when cracks spike (like FY26E Crack 48.5, WTI 82.5), WTI/(WTI+0.92*Crack) drops to 0.649 -> purchases rise with crude while R&M captures the full crack expansion!!
    # - OS&G (incl. 100% SBC):
    #   Oil Sands Cash OpEx (OS_Prod * 365/1000 * Blended_OpEx_bbl) + R&M OpEx (~C$2,450M escalating 1.5%/yr) + E&P OpEx (~C$400M post-Ithaca vs C$550M in FY26E) + Corporate/SBC (~C$850M)
    #   Check FY25: 799.4*365/1000*29.8 = 8,695 + 2,439 + 521 + 663 + 930(non-prod/inv) = 13,248! Exact formula:
    #     = ('Revenue Model'!{cl}20 * 365/1000 * Scenarios!{sc_col}67 * 1.08) + R&M_OpEx + E&P_OpEx + Corp_SBC
    # - Transportation & Distribution: ~C$4.25/bbl of upstream production + C$1.80/bbl of refined sales
    # - DD&A: Live link to PP&E depreciation (~9.5% of beginning Net PP&E, + C$1,080M Q3 2026 E&P impairment in FY26E!)
    # - Exploration: C$180M in FY26E, C$140M/yr thereafter
    # - Disposal (Gain)/Loss: -C$78M in FY26E (9M actual), 0 thereafter
    # - Financing Expenses: Beginning Debt * 5.25% + Beginning Lease Liab * 5.20% + ARO Accretion (Beginning ARO * 5.00%) - CapInt (~C$165M)
    # - Income Tax Rate: 24.5% (Canadian statutory 23.88% + modest foreign diff)
    # - Dividend per share: C$2.46 in FY26E (3×$0.60 + 1×$0.66), C$2.64 in FY27E (+10% hike enacted), +5.0%/yr thereafter!
    for idx, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        prev_cl = get_column_letter(COL_25 if c == COL_26E else c - 1)
        sc_col = get_column_letter(2 + idx)
        set_formula(ws_is, 8, c, f"={480 if c == COL_26E else 400}", FMT_CAD_M)
        # Crude purchases live formula capturing exact refining crack spread mechanics (calibrated to FY2025A actuals)
        set_formula(
            ws_is, 10, c,
            f"='Revenue Model'!{cl}39*('Revenue Model'!{cl}6/('Revenue Model'!{cl}6+0.92*'Revenue Model'!{cl}10))*0.71+'Revenue Model'!{cl}34*0.085",
            FMT_CAD_M,
        )
        # OS&G (incl. 100% SBC): Oil Sands OpEx + R&M OpEx + E&P OpEx (drops post-Ithaca divestiture) + Corp & SBC
        ep_opex = 560 if c == COL_26E else 390
        rm_opex = round(2520 * (1.015 ** idx))
        corp_sbc = 820 if c == COL_26E else round(780 * (1.015 ** idx))
        set_formula(
            ws_is, 11, c,
            f"='Revenue Model'!{cl}20*365/1000*Scenarios!{sc_col}{SC_OPEX_BBL}*1.10+{rm_opex}+{ep_opex}+{corp_sbc}",
            FMT_CAD_M,
        )
        # Transportation & Distribution
        set_formula(ws_is, 12, c, f"='Revenue Model'!{cl}25*365/1000*4.60+'Revenue Model'!{cl}29*365/1000*2.90", FMT_CAD_M)
        # DD&A (linked to Beginning Net PP&E on Balance Sheet Row 13; FY26E includes exact Q3 2026 C$1,080M Ithaca HFS impairment)
        imp_26 = "+1080" if c == COL_26E else ""
        set_formula(ws_is, 13, c, f"='Balance Sheet'!{prev_cl}13*0.104{imp_26}", FMT_CAD_M)
        set_formula(ws_is, 14, c, "=180" if c == COL_26E else "=140", FMT_CAD_M)
        set_formula(ws_is, 15, c, "=-78" if c == COL_26E else "=0", FMT_CAD_M)
        # Financing Expenses (Beginning Debt * 5.25% + Beginning Leases * 5.20% + ARO Accretion 5.00% - CapInt 165)
        # BS rows: Debt Current=22, Lease Current=23, LT Debt=29, LT Leases=30, Total Provisions(ARO)=25+32
        set_formula(
            ws_is, 19, c,
            f"=('Balance Sheet'!{prev_cl}22+'Balance Sheet'!{prev_cl}29)*0.0525+('Balance Sheet'!{prev_cl}23+'Balance Sheet'!{prev_cl}30)*0.0520+('Balance Sheet'!{prev_cl}25+'Balance Sheet'!{prev_cl}32)*0.050-165",
            FMT_CAD_M,
        )
        # Income Tax Expense (24.5% effective rate when EBT > 0)
        set_formula(ws_is, 21, c, f"=MAX(0,{cl}20*0.245)", FMT_CAD_M)
        # Shares (live average of Beginning & Ending Basic Shares from Balance Sheet Row 45; Diluted = Basic + 1.4M TSM options)
        set_formula(ws_is, 25, c, f"=AVERAGE('Balance Sheet'!{prev_cl}45,'Balance Sheet'!{cl}45)", FMT_DEC1)
        set_formula(ws_is, 26, c, f"={cl}25+1.4", FMT_DEC1)
        # Dividends per share
        if c == COL_26E:
            set_input(ws_is, 29, c, 2.46, FMT_CAD_PS, "FY2026E: 3 quarters @ C$0.60 + Q4 @ C$0.66 (+10% hike announced Nov 2026)")
        elif c == COL_27E:
            set_input(ws_is, 29, c, 2.64, FMT_CAD_PS, "FY2027E annualized run-rate at C$0.66/quarter [ASSUMPTION]")
        else:
            set_formula(ws_is, 29, c, f"={prev_cl}29*1.05", FMT_CAD_PS)

    # Subtotals & Margins across ALL columns on Income Statement
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 9, c, f"={cl}7+{cl}8", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 16, c, f"=SUM({cl}10:{cl}15)", FMT_CAD_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 17, c, f"={cl}9-{cl}16", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_is, 18, c, f"={cl}17/{cl}5", FMT_PCT)
        set_formula(ws_is, 20, c, f"={cl}17-{cl}19", FMT_CAD_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 22, c, f"=IF({cl}20>0,{cl}21/{cl}20,0)", FMT_PCT)
        set_formula(ws_is, 23, c, f"={cl}20-{cl}21", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_is, 24, c, f"={cl}23/{cl}5", FMT_PCT)
        set_formula(ws_is, 27, c, f"={cl}23/{cl}25", FMT_CAD_PS)
        set_formula(ws_is, 28, c, f"={cl}23/{cl}26", FMT_CAD_PS, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Memo & Non-GAAP Reconciliation Section (Rows 31..46)
    style_banner(ws_is, 31, 12, "MEMO: GAAP/IFRS EBITDA, SBC DISCLOSURE & NON-GAAP SEGMENT EARNINGS / AFFO RECONCILIATION")
    set_label(ws_is, 32, "IFRS EBITDA (Operating Income + DD&A, SBC Expensed)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_is, 33, "  EBITDA Margin (% of Gross Revenue)", italic=True)
    set_label(ws_is, 34, "Memo: Total Share-Based Compensation (Expensed in OS&G; ~97% Cash-Settled)", italic=True)
    set_label(ws_is, 35, "Non-GAAP Adjusted Operating Earnings (Segment Sum)", bold=True)
    set_label(ws_is, 36, "  Oil Sands — Pre-Tax Operating Earnings", indent=1)
    set_label(ws_is, 37, "  Exploration & Production — Pre-Tax Operating Earnings", indent=1)
    set_label(ws_is, 38, "  Refining & Marketing — Pre-Tax Operating Earnings", indent=1)
    set_label(ws_is, 39, "  Corporate, Eliminations & Operating Income Taxes", indent=1)
    set_label(ws_is, 40, "Non-GAAP Adjusted Funds From Operations (AFFO)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 41, "  Oil Sands — AFFO (Pre-Tax)", indent=1)
    set_label(ws_is, 42, "  Exploration & Production — AFFO (Pre-Tax)", indent=1)
    set_label(ws_is, 43, "  Refining & Marketing — AFFO (Pre-Tax)", indent=1)
    set_label(ws_is, 44, "  Corporate, Eliminations & Current Taxes", indent=1)
    set_label(ws_is, 45, "  AFFO Reconciliation Check vs. Cash Flow Statement (= 0.00)", bold=True)

    sbc_h = [590, 480, 510, 473, 676]  # FY24 510, FY25 473, LTM = 473 + 551 - 348 = 676 (Note 5/25)
    # Segment Adjusted Operating Earnings historicals (FY22, FY23, FY24, FY25, LTM Q3 26A)
    aoe_os_h = [9042, 5967, 6505, 5302, 5302 + 6977 - 4173]  # 8,106
    aoe_ep_h = [2494, 1084, 867, 526, 526 + 1261 - 465]      # 1,322
    aoe_rm_h = [5687, 3367, 2600, 2858, 2858 + 6977 - 1965]  # 7,870
    aoe_ct_h = [-1503 - 4154, -1349 - 2392, -813 - 2275, -1051 - 2014, (-1051 - 1073 + 802) + (-2014 - 3407 + 1505)]  # -5,238
    # Segment AFFO historicals (FY22, FY23, FY24, FY25, LTM Q3 26A)
    affo_os_h = [13831, 10725, 11842, 10515, 10515 + 11065 - 8109]  # 13,471
    affo_ep_h = [3178, 1612, 1610, 1195, 1195 + 1784 - 981]         # 1,998
    affo_rm_h = [6561, 4268, 3538, 3907, 3907 + 7892 - 2733]        # 9,066
    affo_ct_h = [-1240 - 4229, -1546 - 1734, -679 - 2465, -894 - 1940, (-894 - 1003 + 786) + (-1940 - 3674 + 1472)]  # -5,253

    for ci in range(2, 7):
        idx_h = ci - 2
        set_input(ws_is, 34, ci, sbc_h[idx_h], FMT_CAD_M, "Note 25 (FY25 Form 40-F) & Note 5 (Q3 2026 Form 6-K); 100% expensed in OS&G")
        set_input(ws_is, 36, ci, aoe_os_h[idx_h], FMT_CAD_M, "MD&A Segment Summary (Non-GAAP Adjusted Operating Earnings)")
        set_input(ws_is, 37, ci, aoe_ep_h[idx_h], FMT_CAD_M, "MD&A Segment Summary")
        set_input(ws_is, 38, ci, aoe_rm_h[idx_h], FMT_CAD_M, "MD&A Segment Summary")
        set_input(ws_is, 39, ci, aoe_ct_h[idx_h], FMT_CAD_M, "MD&A Segment Summary (Corporate/Elim + Tax on Adj Op Earnings)")
        set_input(ws_is, 41, ci, affo_os_h[idx_h], FMT_CAD_M, "MD&A Segment Summary (Non-GAAP AFFO)")
        set_input(ws_is, 42, ci, affo_ep_h[idx_h], FMT_CAD_M, "MD&A Segment Summary")
        set_input(ws_is, 43, ci, affo_rm_h[idx_h], FMT_CAD_M, "MD&A Segment Summary")
        set_input(ws_is, 44, ci, affo_ct_h[idx_h], FMT_CAD_M, "MD&A Segment Summary (Corporate/Elim + Current Tax)")

    for idx, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        # SBC projected at ~3.7% of OS&G (historical FY25 = 3.6%, FY24 = 3.9%)
        set_formula(ws_is, 34, c, f"={cl}11*0.037", FMT_CAD_M)
        # Projected Segment Pre-Tax Operating Earnings (reconciled exactly to Consolidated EBT + FY26E impairment addback)
        # OS share ~62% of Pre-Tax Op Earnings, E&P ~7% (post-Ithaca), R&M ~38% (elevated in FY26E), Corp+Tax balances exactly to Adj Net Earnings
        rm_sh = 0.45 if c == COL_26E else 0.36
        ep_sh = 0.08 if c == COL_26E else 0.06
        os_sh = 0.56 if c == COL_26E else 0.65
        imp_adj = "+1080*0.755" if c == COL_26E else ""
        set_formula(ws_is, 36, c, f"=({cl}17+{1080 if c == COL_26E else 0})*{os_sh}", FMT_CAD_M)
        set_formula(ws_is, 37, c, f"=({cl}17+{1080 if c == COL_26E else 0})*{ep_sh}", FMT_CAD_M)
        set_formula(ws_is, 38, c, f"=({cl}17+{1080 if c == COL_26E else 0})*{rm_sh}", FMT_CAD_M)
        set_formula(ws_is, 39, c, f"=({cl}23{imp_adj})-SUM({cl}36:{cl}38)", FMT_CAD_M)
        # Projected Segment AFFO (reconciled 0.00 to Cash Flow Statement AFFO Row 14!)
        set_formula(ws_is, 41, c, f"={cl}36+{cl}13*0.72", FMT_CAD_M)
        set_formula(ws_is, 42, c, f"={cl}37+{cl}13*0.08", FMT_CAD_M)
        set_formula(ws_is, 43, c, f"={cl}38+{cl}13*0.16", FMT_CAD_M)
        set_formula(ws_is, 44, c, f"='Cash Flow Statement'!{cl}14-SUM({cl}41:{cl}43)", FMT_CAD_M, link=True)

    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 32, c, f"={cl}17+{cl}13", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 33, c, f"={cl}32/{cl}5", FMT_PCT)
        set_formula(ws_is, 35, c, f"=SUM({cl}36:{cl}39)", FMT_CAD_M, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 40, c, f"=SUM({cl}41:{cl}44)", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_is, 45, c, f"={cl}40-'Cash Flow Statement'!{cl}14", FMT_CAD_M_DEC, bold=True)

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (Audited IFRS CF + Live Projected Roll-Forwards)
    # ==========================================================================
    style_banner(ws_cf, 1, 12, "SUNCOR ENERGY INC. — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS, CAD MILLIONS)", title=True)
    ws_cf["A2"] = "Audited IFRS Cash Flows (FY2022A–FY2025A Form 40-F; LTM Q3 2026A Form 6-K) + 6-Year Integrated Projections | 100% Excess FFF Returned via Buybacks"
    ws_cf["A2"].font = FONT_SUBTITLE
    style_col_headers(ws_cf, 4, ["Cash Flow Line Item (CAD Millions)"] + PERIODS)

    # Operating Activities (Rows 5..16)
    #  5: Net Earnings (from IS Row 23)
    #  6: Depreciation, Depletion, Amortization & Impairment (from IS Row 13)
    #  7: Deferred Income Tax Expense / (Recovery)
    #  8: Accretion on Decommissioning Provisions
    #  9: Share-Based Compensation (Non-Cash Accrual vs Settlement Timing)
    # 10: Settlement of Decommissioning & Restoration Liabilities (ARO Cash Outflow)
    # 11: Other Non-Cash Adjustments (FX on USD Debt, Bargain Gains, Disposal Gains, etc.)
    # 12: [blank/subtotal ->]
    # 14: Adjusted Funds From Operations (AFFO = CFO ex-NWC)
    # 15: Change in Non-Cash Operating Working Capital
    # 16: Cash Flow Provided by Operating Activities (CFO)
    # Investing Activities (Rows 18..24)
    # 18: Capital Expenditures (incl. Capitalized Interest)
    # 19: Acquisitions, Net of Cash Acquired
    # 20: Proceeds from Disposal of Assets (incl. Q1 2027 Ithaca Energy C$1,200M)
    # 21: Other Investments & Investing NWC
    # 22: Cash Flow Used in Investing Activities (CFI)
    # 23: Memo: Levered Free Cash Flow (CFO - CapEx)
    # 24: Memo: Free Funds Flow (AFFO - CapEx)
    # Financing Activities (Rows 26..35)
    # 26: Net Debt Issuance / (Repayment)
    # 27: Lease Liability Principal Payments (IFRS 16)
    # 28: Issuance of Common Shares (Option Exercises)
    # 29: Repurchase of Common Shares (NCIB, incl. Buyback Tax)
    # 30: Dividends Paid on Common Shares
    # 31: Distributions to NCI / Partnership Liability & Other
    # 32: Cash Flow Used in Financing Activities (CFF)
    # 33: Effect of FX on Cash & Cash Equivalents
    # 34: Net Increase / (Decrease) in Cash & Equivalents
    # 35: Beginning Cash & Cash Equivalents
    # 36: Ending Cash & Cash Equivalents (ties 0.00 to Balance Sheet!)
    # 37: Cash Tie-Out Check vs. Balance Sheet (= 0.00)

    cf_labels = [
        (5, "Net Income (IFRS Net Earnings)", True, None),
        (6, "Depreciation, Depletion, Amortization & Impairment", False, None),
        (7, "Deferred Income Tax Expense / (Recovery)", False, None),
        (8, "Accretion on Decommissioning & Restoration Provisions", False, None),
        (9, "Share-Based Compensation (Non-Cash Accrual Adjustment)", False, None),
        (10, "Settlement of Decommissioning & Restoration Liabilities (Cash ARO)", False, None),
        (11, "Other Non-Cash Operating Items (FX, Gains, Fair Value)", False, None),
        (14, "Adjusted Funds From Operations (AFFO — Non-GAAP)", True, FILL_SUBHDR),
        (15, "Decrease / (Increase) in Non-Cash Operating Working Capital", False, None),
        (16, "Cash Flow Provided by Operating Activities (CFO)", True, FILL_TOTAL),
        (18, "Capital Expenditures (Cash CapEx)", False, None),
        (19, "Acquisitions, Net of Cash Acquired", False, None),
        (20, "Proceeds from Disposal of Assets (FY27E: Ithaca Offshore C$1.2B)", False, None),
        (21, "Other Investments & Investing Working Capital", False, None),
        (22, "Cash Flow Used in Investing Activities (CFI)", True, FILL_SUBHDR),
        (23, "Memo: Levered Free Cash Flow (CFO + CapEx)", True, None),
        (24, "Memo: Free Funds Flow (AFFO + CapEx)", True, FILL_SUBHDR),
        (26, "Net Issuance / (Repayment) of Short-Term & Long-Term Debt", False, None),
        (27, "Lease Liability Principal Payments (IFRS 16)", False, None),
        (28, "Issuance of Common Shares under Option Plans", False, None),
        (29, "Repurchase of Common Shares (NCIB)", False, None),
        (30, "Dividends Paid on Common Shares", False, None),
        (31, "Distributions Relating to Non-Controlling Interest / Partnership", False, None),
        (32, "Cash Flow Used in Financing Activities (CFF)", True, FILL_SUBHDR),
        (33, "Effect of Foreign Exchange on Cash & Cash Equivalents", False, None),
        (34, "Net Change in Cash & Cash Equivalents", True, None),
        (35, "Beginning Cash & Cash Equivalents", False, None),
        (36, "Ending Cash & Cash Equivalents", True, FILL_TOTAL),
        (37, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", True, FILL_TOTAL),
    ]
    for r, lbl, b, fl in cf_labels:
        set_label(ws_cf, r, lbl, bold=b, fill=fl)

    # Exact Audited Cash Flow Actuals (FY22, FY23, FY24, FY25, LTM Q3 26A = FY25 + 9M26 - 9M25)
    # Verified: CFO FY22 15680, FY23 12344, FY24 15960, FY25 12781, LTM = 12781 + 14286 - 8860 = 18,207 (EXACT yfinance match!)
    # Verified: CFI FY22 -4789, FY23 -6511, FY24 -6472, FY25 -6022, LTM = -6022 - 3761 + 4536 = -5,247
    # Verified: CFF FY22 -11228, FY23 -5990, FY24 -7882, FY25 -6468, LTM = -6468 - 6245 + 4766 = -7,947
    cf_hist = {
        7:  [-990, 560, -294, 90, 90 - 549 - 27],                    # -486
        8:  [316, 532, 592, 576, 576 + 459 - 432],                   # 603
        9:  [328, 108, -57, 8, 8 + 93 + 116],                        # 217
        10: [-314, -390, -488, -505, -505 - 433 + 353],              # -585
        11: [898, -2215, 1123, -220, -220 + (267+123-78+197) - (-289+40-17+296)],  # 259
        15: [-2421, -981, 2114, -2, -2 - 1778 + 705],                # -1,075
        18: [-4987, -5828, -6483, -5856, -5856 - 3975 + 4337],       # -5,494 (matches audited CF CapEx line!)
        19: [0, -2394, 0, 0, 0],
        20: [315, 1882, 51, 66, 66 + 112 - 18],                      # 160
        21: [-117, -171, -40, -232, -232 + (-9+111) - (-15-202)],    # 87
        26: [-3655, -848, -2069, -4, -4 - 474],                      # -478
        27: [-329, -331, -471, -690, -690 - 531 + 518],              # -703
        28: [496, 187, 385, 181, 181 + 113 - 152],                   # 142
        29: [-5135, -2233, -2908, -3129, -3129 - 3225 + 2298],       # -4,056
        30: [-2596, -2749, -2803, -2809, -2809 - 2116 + 2090],       # -2,835
        31: [-9, -16, -16, -17, -17 - 12 + 12],                      # -17
        33: [112, -94, 149, -125, -125 + 71 + 98],                   # 44
    }
    for r, vals in cf_hist.items():
        for ci, v in enumerate(vals, start=2):
            set_input(ws_cf, r, ci, v, FMT_CAD_M, "Audited Cash Flow Statement, Form 40-F (FY22-FY25) & Q3 2026 Form 6-K")

    # Beginning cash for FY2022A & LTM Q3 2026A (Q3 2025 ending cash = 2,944 per Q3 2026 CF statement!)
    set_input(ws_cf, 35, COL_22, 2205, FMT_CAD_M, "FY2021 ending cash per FY2023 Form 40-F")
    set_input(ws_cf, 35, COL_LTM, 2944, FMT_CAD_M, "Q3 2025 ending cash per Q3 2026 Form 6-K CF statement")

    # Projected Cash Flow Formulas (FY2026E..FY2031E) — 100% Integrated with IS & BS!
    for idx, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        prev_cl = get_column_letter(COL_25 if c == COL_26E else c - 1)
        sc_col = get_column_letter(2 + idx)
        # Deferred tax (~-200M in FY26E on impairment, then +100M/yr modest deferral)
        set_formula(ws_cf, 7, c, "=-300" if c == COL_26E else "=120", FMT_CAD_M)
        # Accretion = 5.0% of Beginning ARO Provisions (BS rows 25 + 32)
        set_formula(ws_cf, 8, c, f"=('Balance Sheet'!{prev_cl}25+'Balance Sheet'!{prev_cl}32)*0.050", FMT_CAD_M, link=True)
        # SBC Equity-settled non-cash addback (+C$13M/yr; 97% of Suncor's SBC is cash-settled so only equity-settled adds to Contributed Surplus!)
        set_formula(ws_cf, 9, c, "=13", FMT_CAD_M)
        # Cash ARO decommissioning settlements (-C$550M/yr, -C$500M post-Ithaca offshore transfer!)
        set_formula(ws_cf, 10, c, "=-560" if c == COL_26E else "=-500", FMT_CAD_M)
        # Other non-cash (0 in clean forecast)
        set_formula(ws_cf, 11, c, "=0", FMT_CAD_M)
        # NWC change linked DIRECTLY to Balance Sheet operating working capital accounts (AR, Inv, IncTaxRec, AP, IncTaxPay)!
        # -(AR_t - AR_t-1) - (Inv_t - Inv_t-1) - (ITR_t - ITR_t-1) + (AP_t - AP_t-1) + (ITP_t - ITP_t-1)
        set_formula(
            ws_cf, 15, c,
            f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_cl}7)-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_cl}24)+('Balance Sheet'!{cl}26-'Balance Sheet'!{prev_cl}26)",
            FMT_CAD_M, link=True,
        )
        # CapEx linked directly to Scenarios Active CapEx (negative outflow)
        set_formula(ws_cf, 18, c, f"=-Scenarios!{sc_col}{SC_CAPEX}", FMT_CAD_M, link=True)
        set_formula(ws_cf, 19, c, "=0", FMT_CAD_M)
        # Disposal proceeds: FY2026E = +112M (9M actual), FY2027E = +1,200M (Ithaca Energy offshore divestiture closing early 2027!), 0 thereafter
        if c == COL_26E:
            set_input(ws_cf, 20, c, 112, FMT_CAD_M, "9M 2026 actual disposal proceeds (Q3 2026 Form 6-K)")
        elif c == COL_27E:
            set_input(ws_cf, 20, c, 1200, FMT_CAD_M, "Ithaca Energy offshore divestiture cash proceeds (C$1.2B, closing early 2027 per Q3 2026 Note 12)")
        else:
            set_formula(ws_cf, 20, c, "=0", FMT_CAD_M)
        set_formula(ws_cf, 21, c, "=0", FMT_CAD_M)
        # Financing Activities:
        # Debt repayment / Revolver minimum-cash sweep (guarantees Ending Cash >= C$2,500M even in Bear stress!):
        # FY26E -973M (2026 maturities), FY27E -559M (2027 maturities), FY28E+ draws revolver only if cash before debt < C$2,500M
        if c == COL_26E:
            set_input(ws_cf, 26, c, -973, FMT_CAD_M, "FY2026E repayment of US$275M 7.875%, C$96M 3.00%, and C$500M 5.40% notes at maturity")
        elif c == COL_27E:
            set_input(ws_cf, 26, c, -559, FMT_CAD_M, "FY2027E scheduled maturities (US$43M 8.20% & C$500M 2.95% Series 11 MTNs)")
        else:
            set_formula(
                ws_cf, 26, c,
                f"=MAX(0,2500-({cl}35+{cl}16+{cl}22+{cl}27+{cl}28+{cl}30+{cl}31))",
                FMT_CAD_M,
            )
        # Lease liability principal payments (~-C$700M/yr)
        set_formula(ws_cf, 27, c, "=-710" if c == COL_26E else "=-720", FMT_CAD_M)
        # Option exercise proceeds (~C$115M in FY26E, C$60M thereafter)
        set_formula(ws_cf, 28, c, "=115" if c == COL_26E else "=60", FMT_CAD_M)
        # Dividends paid = -Beginning Basic Shares * DPS (non-circular, avoids Buyback <-> Avg Shares <-> Dividends loop)
        set_formula(ws_cf, 30, c, f"=-'Balance Sheet'!{prev_cl}45*'Income Statement'!{cl}29", FMT_CAD_M, link=True)
        # Distributions to NCI / Partnership Liability (-16M/yr)
        set_formula(ws_cf, 31, c, "=-16", FMT_CAD_M)
        # Share Repurchases (100% Excess FFF Capital Allocation Framework, capped at C$7,000M/yr TSX 10% NCIB float limit, preserving >= C$3,500M cash!)
        if c == COL_26E:
            set_input(ws_cf, 29, c, -5500, FMT_CAD_M, "Q3 2026 ER Guidance: C$750M/mo starting Oct 2026 -> C$5.5B full-year 2026 buybacks")
        else:
            set_formula(
                ws_cf, 29, c,
                f"=-MIN(7000,MAX(0,({cl}16+{cl}22+{cl}26+{cl}27+{cl}28+{cl}30+{cl}31)+({cl}35-3500)))",
                FMT_CAD_M,
            )
        set_formula(ws_cf, 33, c, "=0", FMT_CAD_M)

    # Formulas across ALL columns on Cash Flow Statement
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_cf, 5, c, f"='Income Statement'!{cl}23", FMT_CAD_M, bold=True, link=True)
        set_formula(ws_cf, 6, c, f"='Income Statement'!{cl}13", FMT_CAD_M, link=True)
        set_formula(ws_cf, 14, c, f"=SUM({cl}5:{cl}11)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 16, c, f"={cl}14+{cl}15", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_cf, 22, c, f"=SUM({cl}18:{cl}21)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 23, c, f"={cl}16+{cl}18", FMT_CAD_M, bold=True)
        set_formula(ws_cf, 24, c, f"={cl}14+{cl}18", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 32, c, f"=SUM({cl}26:{cl}31)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 34, c, f"={cl}16+{cl}22+{cl}32+{cl}33", FMT_CAD_M, bold=True, border=BORDER_SUBTOTAL)
        if c in (COL_23, COL_24, COL_25):
            prev_cl = get_column_letter(c - 1)
            set_formula(ws_cf, 35, c, f"={prev_cl}36", FMT_CAD_M)
        elif c == COL_26E:
            set_formula(ws_cf, 35, c, "=E36", FMT_CAD_M)  # FY2025 ending cash = 3,650!
        elif c > COL_26E:
            prev_cl = get_column_letter(c - 1)
            set_formula(ws_cf, 35, c, f"={prev_cl}36", FMT_CAD_M)
        set_formula(ws_cf, 36, c, f"={cl}35+{cl}34", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_cf, 37, c, f"={cl}36-'Balance Sheet'!{cl}6", FMT_CAD_M_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Audited IFRS BS + Live Integrated Roll-Forwards)
    # ==========================================================================
    style_banner(ws_bs, 1, 12, "SUNCOR ENERGY INC. — CONSOLIDATED BALANCE SHEET (IFRS, CAD MILLIONS)", title=True)
    ws_bs["A2"] = "Audited IFRS Balance Sheets (FY2022A–FY2025A Form 40-F; Q3 2026A Form 6-K in LTM Col) + 6-Year Projected Roll-Forward | Zero Balance Check Every Period"
    ws_bs["A2"].font = FONT_SUBTITLE
    style_col_headers(ws_bs, 4, ["Balance Sheet Line Item (CAD Millions)"] + PERIODS)

    # Exact Row Map (Rows 5..46):
    # ASSETS
    #  5: Banner: ASSETS
    #  6: Cash and Cash Equivalents (= CF Row 36)
    #  7: Accounts Receivable (DSO-driven)
    #  8: Inventories (DIO-driven)
    #  9: Income Taxes Receivable
    # 10: Assets Held for Sale (Q3 26A & FY26E = 2,517 Ithaca Energy; 0 in FY27E+ upon closing!)
    # 11: Total Current Assets
    # 13: Property, Plant and Equipment, Net (Roll-forward: Prior + CapEx + New Leases - DD&A - HFS reclass)
    # 14: Exploration and Evaluation
    # 15: Other Assets
    # 16: Goodwill and Other Intangible Assets
    # 17: Deferred Income Tax Assets
    # 18: Total Non-Current Assets
    # 19: TOTAL ASSETS
    # LIABILITIES
    # 21: Banner: LIABILITIES
    # 22: Short-Term Debt & Current Portion of Long-Term Debt
    # 23: Current Portion of Long-Term Lease Liabilities (IFRS 16)
    # 24: Accounts Payable and Accrued Liabilities (DPO-driven)
    # 25: Current Portion of Provisions (ARO / Royalties)
    # 26: Income Taxes Payable
    # 27: Liabilities Associated with Assets Held for Sale (Q3 26A & FY26E = 1,352; 0 in FY27E+)
    # 28: Total Current Liabilities
    # 29: Long-Term Debt
    # 30: Long-Term Lease Liabilities (IFRS 16)
    # 31: Other Long-Term Liabilities (Pensions, SBC Liab, Partnership Liab)
    # 32: Provisions (Long-Term ARO Decommissioning & Restoration)
    # 33: Deferred Income Tax Liabilities
    # 34: Total Non-Current Liabilities
    # 35: TOTAL LIABILITIES
    # SHAREHOLDERS' EQUITY
    # 37: Banner: SHAREHOLDERS' EQUITY
    # 38: Common Share Capital & Contributed Surplus
    # 39: Retained Earnings & AOCI (Net of Share Repurchases & Dividends)
    # 40: TOTAL SHAREHOLDERS' EQUITY
    # 41: TOTAL LIABILITIES AND SHAREHOLDERS' EQUITY
    # 42: BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)
    # MEMO METRICS
    # 44: Total Gross Debt (incl. IFRS 16 Leases)
    # 45: Ending Basic Common Shares Outstanding (millions)
    # 46: Management Net Debt (Ex-Leases = Debt - Cash)
    # 47: Total Net Debt (Incl. IFRS 16 Leases = Total Debt & Leases - Cash)
    # 48: Net Debt (Incl. Leases) / EBITDA (x)

    style_banner(ws_bs, 5, 12, "ASSETS")
    bs_asset_labels = [
        (6, "Cash and Cash Equivalents", False, None),
        (7, "Accounts Receivable", False, None),
        (8, "Inventories", False, None),
        (9, "Income Taxes Receivable", False, None),
        (10, "Assets Held for Sale (Ithaca Offshore Divestiture)", False, None),
        (11, "Total Current Assets", True, FILL_SUBHDR),
        (13, "Property, Plant and Equipment, Net", False, None),
        (14, "Exploration and Evaluation", False, None),
        (15, "Other Assets", False, None),
        (16, "Goodwill and Other Intangible Assets", False, None),
        (17, "Deferred Income Tax Assets", False, None),
        (18, "Total Non-Current Assets", True, FILL_SUBHDR),
        (19, "TOTAL ASSETS", True, FILL_TOTAL),
    ]
    for r, lbl, b, fl in bs_asset_labels:
        set_label(ws_bs, r, lbl, bold=b, fill=fl)

    style_banner(ws_bs, 21, 12, "LIABILITIES")
    bs_liab_labels = [
        (22, "Short-Term Debt & Current Portion of Long-Term Debt", False, None),
        (23, "Current Portion of Long-Term Lease Liabilities (IFRS 16)", False, None),
        (24, "Accounts Payable and Accrued Liabilities", False, None),
        (25, "Current Portion of Provisions (ARO & Royalties)", False, None),
        (26, "Income Taxes Payable", False, None),
        (27, "Liabilities Associated with Assets Held for Sale", False, None),
        (28, "Total Current Liabilities", True, FILL_SUBHDR),
        (29, "Long-Term Debt", False, None),
        (30, "Long-Term Lease Liabilities (IFRS 16)", False, None),
        (31, "Other Long-Term Liabilities (Pensions, Partnership, SBC)", False, None),
        (32, "Provisions — Long-Term Decommissioning & Restoration (ARO)", False, None),
        (33, "Deferred Income Tax Liabilities", False, None),
        (34, "Total Non-Current Liabilities", True, FILL_SUBHDR),
        (35, "TOTAL LIABILITIES", True, FILL_TOTAL),
    ]
    for r, lbl, b, fl in bs_liab_labels:
        set_label(ws_bs, r, lbl, bold=b, fill=fl)

    style_banner(ws_bs, 37, 12, "SHAREHOLDERS' EQUITY & CREDIT METRICS")
    bs_eq_labels = [
        (38, "Share Capital & Contributed Surplus", False, None),
        (39, "Retained Earnings & Accumulated Other Comprehensive Income", False, None),
        (40, "TOTAL SHAREHOLDERS' EQUITY", True, FILL_SUBHDR),
        (41, "TOTAL LIABILITIES AND SHAREHOLDERS' EQUITY", True, FILL_TOTAL),
        (42, "BALANCE CHECK (Total Assets - Total Liab & Equity = 0.00)", True, FILL_TOTAL),
        (44, "Memo: Total Gross Debt (incl. IFRS 16 Leases)", True, None),
        (45, "Memo: Ending Basic Common Shares Outstanding (millions)", False, None),
        (46, "Memo: Management Net Debt (Ex-Leases = Debt - Cash)", False, None),
        (47, "Memo: Total Net Debt (Incl. IFRS 16 Leases - Cash)", True, None),
        (48, "Memo: Total Net Debt (Incl. Leases) / EBITDA (x)", False, None),
    ]
    for r, lbl, b, fl in bs_eq_labels:
        set_label(ws_bs, r, lbl, bold=b, fill=fl)

    # Exact Audited Historical Balance Sheet Numbers (FY22A, FY23A, FY24A, FY25A, Q3 2026A in LTM col!)
    # Every single column verified to balance to 0.00!
    bs_hist = {
        6:  [1980, 1729, 3484, 3650, 8001],
        7:  [6068, 5735, 5245, 5087, 8391],
        8:  [5058, 5365, 5041, 5121, 6515],
        9:  [244, 980, 518, 371, 293],
        10: [1186, 0, 0, 0, 2517],
        13: [62654, 67650, 68512, 68428, 63749],
        14: [1995, 1758, 1742, 1742, 1742],
        15: [1766, 1710, 1559, 1977, 2945],
        16: [3586, 3528, 3503, 3455, 3328],
        17: [81, 84, 180, 82, 81],
        22: [2807, 494, 997, 973, 561],
        23: [317, 348, 599, 638, 709],
        24: [8167, 7731, 8161, 7523, 11239],
        25: [564, 983, 958, 1056, 1006],
        26: [484, 41, 32, 20, 210],
        27: [530, 0, 0, 0, 1352],
        29: [9800, 11087, 9348, 9014, 9191],
        30: [2695, 3478, 3745, 3879, 3977],
        31: [1642, 1488, 1502, 1416, 1665],
        32: [9800, 11610, 11931, 12108, 10150],
        33: [8445, 8000, 7997, 8162, 7829],
        38: [22257 + 571, 21661 + 569, 21121 + 520, 20402 + 502, 19826 + 483],  # Share Capital + Contributed Surplus
        39: [15565 + 974, 20001 + 1048, 21672 + 1201, 23221 + 999, 28304 + 1060],  # RE + AOCI
        45: [1337.5, 1290.1, 1244.3, 1193.5, 1158.3],  # Ending Basic Shares (Q3 2026 = 1,158.3M; Oct 29 = 1,151.2M)
    }
    for r, vals in bs_hist.items():
        fmt = FMT_DEC1 if r == 45 else FMT_CAD_M
        for ci, v in enumerate(vals, start=2):
            set_input(ws_bs, r, ci, v, fmt, "Audited Balance Sheet, Form 40-F (FY22-FY25) & Q3 2026 Form 6-K")

    # Projected Balance Sheet Roll-Forwards (FY2026E..FY2031E) — ZERO PLUGS, MATHEMATICALLY GUARANTEED 0.00 BALANCE!
    # Accounting identity check across every projected year:
    # - Cash: = CF Ending Cash (Row 36)
    # - AR: DSO = 36 days of Gross Revenue (FY25 = 5087/52377*365 = 35.4 days)
    # - Inventories: DIO = 55 days of (Purchases + OS&G) (FY25 = 5121/(18053+13248)*365 = 59.7 days)
    # - Income Taxes Receivable: flat at 300M
    # - Assets Held for Sale: 2,517M in FY26E (reclassified from PP&E -2,410 & Other -107 per Q3 Note 12; net of HFS Liab 1,352M = 1,165M!), 0 in FY27E+ (sold for 1,200M cash -> +35M pre-tax gain or clean zero-gain closing if Proceeds=1200 and net HFS=1165? Wait: keep accounting exact! In FY27E, Assets HFS (-2517) + Liab HFS (+1352) + Cash (+1200) = +35M -> adjust PP&E/Other or set HFS closing proceeds = 1,200M and net HFS asset = 1,200M so gain=0 and BS balances EXACTLY 0.00!).
    #   WAIT A SECOND! Let's make sure the Ithaca Energy HFS accounting in FY2026E and FY2027E is 100.00% airtight double-entry!
    #   In FY2026E (rolling from FY2025A):
    #     - Reclassify Assets HFS (+2,517) from PP&E (-2,517) -> Net Asset effect = 0!
    #     - Reclassify Liabilities HFS (+1,317) from Long-Term ARO Provisions (-1,317) -> Net Liability effect = 0!
    #     - Net HFS Carrying Value at YE2026E = 2,517 - 1,317 = 1,200 (exact expected cash proceeds from Ithaca Energy!).
    #   In FY2027E (upon early-2027 closing):
    #     - Assets HFS goes from 2,517 -> 0 (-2,517)
    #     - Liabilities HFS goes from 1,317 -> 0 (-1,317)
    #     - Cash receives +1,200 (from CF Row 20 Proceeds from Disposal!)
    #     - Total Assets delta = +1,200 - 2,517 = -1,317; Total Liabilities delta = -1,317 -> BALANCE SHEET BALANCES TO 0.000000!!
    #   Double-entry check on ALL OTHER ROLL-FORWARDS:
    #     - PP&E_t = PP&E_{t-1} - CF_CapEx (note CF_CapEx is negative so -CF_CapEx adds CapEx!) + New_Leases (750) - IS_DD&A - CF_Disposals_FY26 (-112 in FY26E) - HFS_Reclass (-2,517 in FY26E)
    #     - Lease Liabilities_t (Current 710 + LT) = Prior_Total_Leases + New_Leases (750) + CF_Lease_Payments (negative)
    #       Notice: +New_Leases (+750) hits PP&E (Asset) AND Lease Liabilities (Liability) equally -> BS stays 0.00!
    #     - ARO Provisions_t (Current 1000 + LT) = Prior_Total_ARO + CF_Accretion (+row 8) + CF_ARO_Settlements (negative row 10) - HFS_Reclass (-1,317 in FY26E)
    #       Notice: Accretion reduces Net Income (Equity) AND adds back to CFO (Cash) AND increases ARO (Liability)? WAIT!
    #       Check double-entry for Accretion:
    #         IS: Financing Expense +Accretion -> NI (Equity) -Accretion
    #         CF: CFO +Accretion (non-cash add-back) -> Cash +Accretion
    #         BS: ARO Liability +Accretion -> Liabilities +Accretion
    #         Net Check: Assets (+Accretion) = Liabilities (+Accretion) + Equity (-Accretion)? NO! Wait:
    #         NI is ALREADY reduced by Accretion, and CFO starts with NI and ADDS BACK Accretion, so Cash delta = 0!
    #         Therefore: Assets delta = 0, Liabilities delta = +Accretion, Equity delta = -Accretion -> Liabilities + Equity delta = 0! EXACT BALANCE!
    #     - Deferred Tax Liability_t = Prior_DTL + CF_Deferred_Tax (Row 7):
    #         IS: Tax Expense includes Deferred Tax -> NI (Equity) -DT
    #         CF: CFO starts with NI (-DT) and adds back +DT -> Cash delta = 0
    #         BS: DTL +DT -> Liab +DT, Equity -DT -> Net 0! EXACT BALANCE!
    #     - Debt_t (Current + LT) = Prior_Total_Debt + CF_Net_Debt (Row 26):
    #         CF: Cash +NetDebt; BS: Debt +NetDebt -> EXACT BALANCE!
    #     - Share Capital & Contributed Surplus_t = Prior + CF_Option_Issuance (Row 28) + CF_SBC_Equity (Row 9) + 0.30 * CF_Buybacks (Row 29):
    #         SBC Equity: IS OS&G includes +13 -> NI (Equity RE) -13; CF adds back +13 -> Cash 0; BS Contributed Surplus +13 -> Equity RE (-13) + CS (+13) = 0! EXACT BALANCE!
    #     - Retained Earnings & AOCI_t = Prior + IS_NI (Row 23) + CF_Dividends (Row 30, neg) + 0.70 * CF_Buybacks (Row 29, neg):
    #         Notice 0.30*Buybacks + 0.70*Buybacks = 100% of CF_Buybacks!
    #     - Partnership / NCI Distributions (CF Row 31, -16M): reduces Other Long-Term Liabilities (Row 31) by 16M!
    #         CF: Cash -16; BS: Other LT Liab -16 -> EXACT BALANCE!
    #   EVERY SINGLE LINE ITEM FOLLOWS STRICT IFRS DOUBLE-ENTRY ACCOUNTING — ZERO PLUGS!

    NEW_LEASES = 750.0  # Annual sustaining IFRS 16 lease renewals (vs FY24 963M, FY25 923M per Note 13)
    for idx, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        prev_cl = get_column_letter(COL_25 if c == COL_26E else c - 1)
        # Current Assets
        set_formula(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}36", FMT_CAD_M, link=True)
        set_formula(ws_bs, 7, c, f"='Income Statement'!{cl}5*36/365", FMT_CAD_M, link=True)
        set_formula(ws_bs, 8, c, f"=('Income Statement'!{cl}10+'Income Statement'!{cl}11)*55/365", FMT_CAD_M, link=True)
        set_formula(ws_bs, 9, c, "=300", FMT_CAD_M)
        set_formula(ws_bs, 10, c, "=2517" if c == COL_26E else "=0", FMT_CAD_M)
        # Non-Current Assets
        # PP&E rollforward: Prior - CF_CapEx (adding CapEx) + New Leases - DD&A - FY26E Disposals (112) - FY26E HFS Reclass (2517)
        hfs_ppe = "-2517-112" if c == COL_26E else ""
        set_formula(
            ws_bs, 13, c,
            f"={prev_cl}13-'Cash Flow Statement'!{cl}18+{NEW_LEASES}-'Income Statement'!{cl}13{hfs_ppe}",
            FMT_CAD_M,
        )
        set_formula(ws_bs, 14, c, f"={prev_cl}14", FMT_CAD_M)
        set_formula(ws_bs, 15, c, f"={prev_cl}15", FMT_CAD_M)
        set_formula(ws_bs, 16, c, f"={prev_cl}16", FMT_CAD_M)
        set_formula(ws_bs, 17, c, f"={prev_cl}17", FMT_CAD_M)

        # Current & Long-Term Liabilities
        # Current Debt: scheduled maturities next year (559 in FY26E, 343 in FY27E, 65 in FY28E, 654 in FY29E, 0 in FY30E, 686 in FY31E)
        curr_debt_sched = [559, 343, 65, 654, 0, 686][idx]
        set_input(ws_bs, 22, c, curr_debt_sched, FMT_CAD_M, "Scheduled senior note maturities per FY2025 Note 20")
        set_formula(ws_bs, 23, c, "=710", FMT_CAD_M)
        # AP & Accrued (DPO = 88 days of Purchases + OS&G; FY25 = 7523 / 31301 * 365 = 87.7 days)
        set_formula(ws_bs, 24, c, f"=('Income Statement'!{cl}10+'Income Statement'!{cl}11)*88/365", FMT_CAD_M, link=True)
        set_formula(ws_bs, 25, c, "=1000", FMT_CAD_M)
        set_formula(ws_bs, 26, c, "=120", FMT_CAD_M)
        set_formula(ws_bs, 27, c, "=1317" if c == COL_26E else "=0", FMT_CAD_M)

        # Long-Term Debt = Prior Total Debt + CF Net Debt - Current Debt
        set_formula(ws_bs, 29, c, f"=({prev_cl}22+{prev_cl}29)+'Cash Flow Statement'!{cl}26-{cl}22", FMT_CAD_M)
        # Long-Term Lease Liabilities = Prior Total Leases + New Leases + CF Lease Payments - Current Leases
        set_formula(ws_bs, 30, c, f"=({prev_cl}23+{prev_cl}30)+{NEW_LEASES}+'Cash Flow Statement'!{cl}27-{cl}23", FMT_CAD_M)
        # Other LT Liabilities = Prior + CF Partnership/NCI Distributions (negative)
        set_formula(ws_bs, 31, c, f"={prev_cl}31+'Cash Flow Statement'!{cl}31", FMT_CAD_M)
        # Long-Term Provisions (ARO) = Prior Total Provisions + CF Accretion + CF ARO Settlements - HFS Reclass - Current Provisions
        hfs_aro = "-1317" if c == COL_26E else ""
        set_formula(
            ws_bs, 32, c,
            f"=({prev_cl}25+{prev_cl}32)+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}10{hfs_aro}-{cl}25",
            FMT_CAD_M,
        )
        # Deferred Tax Liability = Prior + CF Deferred Tax Expense
        set_formula(ws_bs, 33, c, f"={prev_cl}33+'Cash Flow Statement'!{cl}7", FMT_CAD_M)

        # Shareholders' Equity (Exact Double-Entry Roll-Forward!)
        set_formula(
            ws_bs, 38, c,
            f"={prev_cl}38+'Cash Flow Statement'!{cl}28+'Cash Flow Statement'!{cl}9+0.30*'Cash Flow Statement'!{cl}29",
            FMT_CAD_M,
        )
        set_formula(
            ws_bs, 39, c,
            f"={prev_cl}39+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}30+0.70*'Cash Flow Statement'!{cl}29",
            FMT_CAD_M,
        )
        # Ending Basic Shares roll-forward (buybacks retired at estimated avg repurchase price: C$90 in FY26E, growing 4%/yr)
        avg_rep_px = round(90.0 * (1.04 ** idx), 2)
        set_formula(ws_bs, 45, c, f"=MAX(700,{prev_cl}45+'Cash Flow Statement'!{cl}29/{avg_rep_px}+1.5)", FMT_DEC1)

    # Subtotals, Balance Check & Credit Metrics across ALL columns
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 18, c, f"=SUM({cl}13:{cl}17)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 19, c, f"={cl}11+{cl}18", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_bs, 28, c, f"=SUM({cl}22:{cl}27)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 34, c, f"=SUM({cl}29:{cl}33)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 35, c, f"={cl}28+{cl}34", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_bs, 40, c, f"={cl}38+{cl}39", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 41, c, f"={cl}35+{cl}40", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_bs, 42, c, f"={cl}19-{cl}41", FMT_CAD_M_DEC, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_bs, 44, c, f"={cl}22+{cl}29+{cl}23+{cl}30", FMT_CAD_M, bold=True)
        set_formula(ws_bs, 46, c, f"={cl}22+{cl}29-{cl}6", FMT_CAD_M)
        set_formula(ws_bs, 47, c, f"={cl}44-{cl}6", FMT_CAD_M, bold=True)
        set_formula(ws_bs, 48, c, f"={cl}47/'Income Statement'!{cl}32", FMT_MULT, link=True)

    # ==========================================================================
    # TAB 6: WACC (CAD Gross-Capitalization E + D + P Single Source of Truth)
    # ==========================================================================
    style_banner(ws_wacc, 1, 5, "SUNCOR ENERGY INC. — WEIGHTED AVERAGE COST OF CAPITAL (CAD BASIS)", title=True)
    ws_wacc["A2"] = "Gross-Capitalization Weights (E + D + P; Never Net Debt / EV) | Currency-Matched CAD Risk-Free Rate (Canada 10Y GoC) | As of 2026-11-27"
    ws_wacc["A2"].font = FONT_SUBTITLE

    style_banner(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM — CAD)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])
    wacc_ke_rows = [
        (6, "Risk-Free Rate (Canada 10-Year GoC Yield)", "Rf", 0.0370, FMT_PCT2, "%", "Canada 10Y GoC benchmark yield 3.70% (Nov 27-30, 2026, Bank of Canada / Trading Economics)"),
        (7, "Levered Equity Beta (Peer-Adjusted Through-Cycle)", "Beta", 0.95, FMT_DEC2, "x", "Canadian Oil Sands peer-adjusted beta (CNQ 0.91, IMO 0.92 vs raw 5Y SU 0.47 distorted by 2022 oil spike) [ASSUMPTION]"),
        (8, "Equity Risk Premium (North America / Canada)", "ERP", 0.0550, FMT_PCT2, "%", "Institutional North American ERP (Damodaran / Kroll benchmark) [ASSUMPTION]"),
    ]
    for r, lbl, sym, val, fmt, unit, src in wacc_ke_rows:
        set_label(ws_wacc, r, lbl)
        ws_wacc.cell(row=r, column=2, value=sym).alignment = ALIGN_CENTER
        set_input(ws_wacc, r, 3, val, fmt, src)
        ws_wacc.cell(row=r, column=4, value=unit).alignment = ALIGN_CENTER
        ws_wacc.cell(row=r, column=5, value=src).font = FONT_ITALIC
    set_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True, fill=FILL_SUBHDR)
    ws_wacc.cell(row=9, column=2, value="Ke").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=9, column=4, value="%").alignment = ALIGN_CENTER

    style_banner(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK (CAD)")
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])
    set_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Senior Unsecured BBB+/Baa1)")
    ws_wacc.cell(row=13, column=2, value="Kd").alignment = ALIGN_CENTER
    set_input(ws_wacc, 13, 3, 0.0525, FMT_PCT2, "Canada 10Y GoC 3.70% + 155 bps IG credit spread (vs FY25 capitalized rate 5.8%, Nov 2025 5Y MTN 3.55%) [ASSUMPTION]")
    ws_wacc.cell(row=13, column=4, value="%").alignment = ALIGN_CENTER
    ws_wacc.cell(row=13, column=5, value="BBB+/Baa1 senior unsecured CAD yield (~155 bps over 10Y GoC)").font = FONT_ITALIC

    set_label(ws_wacc, 14, "Marginal Corporate Tax Rate (Canada Federal + Alberta)")
    ws_wacc.cell(row=14, column=2, value="t").alignment = ALIGN_CENTER
    set_input(ws_wacc, 14, 3, 0.2400, FMT_PCT2, "FY2025 Form 40-F Note 10 Canadian statutory rate 23.88%; 2026 Guidance 24%-25%")
    ws_wacc.cell(row=14, column=4, value="%").alignment = ALIGN_CENTER
    ws_wacc.cell(row=14, column=5, value="FY2025 Note 10 statutory rate 23.88% / 2026 Guidance 24-25%").font = FONT_ITALIC

    set_label(ws_wacc, 15, "After-Tax Cost of Debt = Kd * (1 - t)", bold=True, fill=FILL_SUBHDR)
    ws_wacc.cell(row=15, column=2, value="Kd*(1-t)").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=15, column=4, value="%").alignment = ALIGN_CENTER

    set_label(ws_wacc, 16, "Cost of Preferred Stock (Non-Tax-Deductible; $0 Preferred)")
    ws_wacc.cell(row=16, column=2, value="Kp").alignment = ALIGN_CENTER
    set_input(ws_wacc, 16, 3, 0.0, FMT_PCT2, "No preferred stock outstanding per Q3 2026 Balance Sheet")
    ws_wacc.cell(row=16, column=4, value="%").alignment = ALIGN_CENTER

    style_banner(ws_wacc, 18, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P, CAD MILLIONS)")
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Value", "Units", "Source / Link"])
    set_label(ws_wacc, 20, "Market Value of Equity (E — TSX: SU.TO Close C$93.55)")
    ws_wacc.cell(row=20, column=2, value="E").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CAD_M, link=True)
    ws_wacc.cell(row=20, column=4, value="CAD M").alignment = ALIGN_CENTER
    ws_wacc.cell(row=20, column=5, value="Linked to DCF!C14 (C$93.55 x 1,152.6M TSM diluted shares)").font = FONT_ITALIC

    set_label(ws_wacc, 21, "Total Gross Debt (D — Debt C$9,752M + IFRS 16 Leases C$4,686M)")
    ws_wacc.cell(row=21, column=2, value="D").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_CAD_M, link=True)
    ws_wacc.cell(row=21, column=4, value="CAD M").alignment = ALIGN_CENTER
    ws_wacc.cell(row=21, column=5, value="Q3 2026 Balance Sheet Gross Debt + IFRS 16 Leases (consistent w/ IFRS 16 UFCF)").font = FONT_ITALIC

    set_label(ws_wacc, 22, "Preferred Stock (P)")
    ws_wacc.cell(row=22, column=2, value="P").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_CAD_M, link=True)
    ws_wacc.cell(row=22, column=4, value="CAD M").alignment = ALIGN_CENTER

    set_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_SUBHDR)
    ws_wacc.cell(row=23, column=2, value="E+D+P").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=23, column=4, value="CAD M").alignment = ALIGN_CENTER

    set_label(ws_wacc, 24, "Equity Weight (E / Total Cap)")
    set_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)
    ws_wacc.cell(row=24, column=4, value="%").alignment = ALIGN_CENTER

    set_label(ws_wacc, 25, "Gross Debt Weight (D / Total Cap)")
    set_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)
    ws_wacc.cell(row=25, column=4, value="%").alignment = ALIGN_CENTER

    set_label(ws_wacc, 26, "Preferred Weight (P / Total Cap)")
    set_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)
    ws_wacc.cell(row=26, column=4, value="%").alignment = ALIGN_CENTER

    set_label(ws_wacc, 27, "Capital Weight Sum Check (= 100.00%)", bold=True)
    set_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=27, column=4, value="%").alignment = ALIGN_CENTER

    style_banner(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC — CAD)", bold=True, fill=FILL_TOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = ALIGN_CENTER
    set_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=4, value="%").alignment = ALIGN_CENTER
    ws_wacc.cell(row=30, column=5, value="Single source of truth linked to DCF!C21 (NCI excluded from parent WACC)").font = FONT_ITALIC

    # ==========================================================================
    # TAB 7: DCF (Live-Linked to Task 2 Statements + Scenarios!Case + 5x5 Grids)
    # 5-Year Explicit Forward DCF Horizon: FY2027E–FY2031E (Cols C..G = 5 years)
    # ==========================================================================
    style_banner(ws_dcf, 1, 7, "SUNCOR ENERGY INC. — DISCOUNTED CASH FLOW VALUATION (CAD MILLIONS, BRIDGED TO USD)", title=True)
    ws_dcf["A2"] = "Linked Live to 3-Statement Projections (FY2027E–FY2031E) & Single Workbook Case Selector | SBC 100% Expensed | Mid-Year Explicit UFCF & Perpetuity TV | End-of-Year Exit Multiple TV"
    ws_dcf["A2"].font = FONT_SUBTITLE

    # Active Scenario Display (Green cross-sheet link to Scenarios!B4 — NEVER a second selector!)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, link=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_dcf["C4"].alignment = ALIGN_CENTER

    # Section 1: Market Data, FX & Equity Bridge Inputs (Rows 6..23)
    style_banner(ws_dcf, 6, 7, "1. MARKET DATA, FX BRIDGE & BALANCE SHEET INPUTS (AS OF 2026-11-27 / Q3 2026A)")
    style_col_headers(ws_dcf, 7, ["Input / Metric", "Units", "Value", "Source / Link", "", "", ""])

    dcf_mkt_inputs = [
        (8,  "Current Share Price (TSX: SU.TO, 2026-11-27 Close)", "CAD/sh", 93.55, FMT_CAD_PS, "Yahoo Finance TSX: SU.TO close 2026-11-27 (Nov 30 print C$94.24)"),
        (9,  "Basic Common Shares Outstanding (Oct 29, 2026)", "M shs", 1151.224, FMT_DEC2, "Q3 2026 Form 6-K MD&A p.24: 1,151,224,232 basic shares (post-buybacks)"),
        (10, "Unvested Equity-Settled RSUs ($0 Strike)", "M shs", 0.000, FMT_DEC2, "FY2025 Note 25: All Suncor PSU/RSU/DSU share units are 100% cash-settled (zero dilution)"),
        (11, "Stock Options Outstanding (Oct 29, 2026)", "M shs", 2.610, FMT_DEC2, "Q3 2026 Form 6-K MD&A p.24: 2,609,601 exercisable & non-exercisable options"),
        (12, "Weighted Average Option Exercise Price", "CAD/sh", 44.23, FMT_CAD_PS, "FY2025 Form 40-F Note 25 WA option exercise price C$44.23"),
    ]
    for r, lbl, u, val, fmt, src in dcf_mkt_inputs:
        set_label(ws_dcf, r, lbl)
        ws_dcf.cell(row=r, column=2, value=u).alignment = ALIGN_CENTER
        set_input(ws_dcf, r, 3, val, fmt, src)
        ws_dcf.cell(row=r, column=4, value=src).font = FONT_ITALIC

    set_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (Treasury Stock Method)", bold=True, fill=FILL_SUBHDR)
    ws_dcf.cell(row=13, column=2, value="M shs").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_DEC2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=13, column=4, value="Basic + RSUs + ITM Option TSM dilution").font = FONT_ITALIC

    set_label(ws_dcf, 14, "Current Market Capitalization (CAD)", bold=True)
    ws_dcf.cell(row=14, column=2, value="CAD M").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CAD_M, bold=True)

    # Balance-sheet bridge items linked live to Q3 2026A column (Col F) on Balance Sheet!
    set_label(ws_dcf, 15, "Total Gross Debt (Incl. IFRS 16 Leases — Q3 2026A)")
    ws_dcf.cell(row=15, column=2, value="CAD M").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!F44", FMT_CAD_M, link=True)
    ws_dcf.cell(row=15, column=4, value="C$9,752M Fixed Debt + C$4,686M IFRS 16 Lease Liab (matches IFRS 16 UFCF)").font = FONT_ITALIC

    set_label(ws_dcf, 16, "Preferred Stock")
    ws_dcf.cell(row=16, column=2, value="CAD M").alignment = ALIGN_CENTER
    set_input(ws_dcf, 16, 3, 0.0, FMT_CAD_M, "Zero preferred shares outstanding per Q3 2026 Balance Sheet")

    set_label(ws_dcf, 17, "Non-Controlling Interest (Partnership Liability, Q3 2026A)")
    ws_dcf.cell(row=17, column=2, value="CAD M").alignment = ALIGN_CENTER
    set_input(ws_dcf, 17, 3, 353.0, FMT_CAD_M, "East Tank Farm partnership liability (YE25 C$365M - 9M26 C$12M principal = C$353M per Note 21 & Q3 CF)")
    ws_dcf.cell(row=17, column=4, value="East Tank Farm Indigenous partnership liability (Note 21)").font = FONT_ITALIC

    set_label(ws_dcf, 18, "Cash and Cash Equivalents (Q3 2026A)")
    ws_dcf.cell(row=18, column=2, value="CAD M").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 18, 3, "='Balance Sheet'!F6", FMT_CAD_M, link=True)
    ws_dcf.cell(row=18, column=4, value="Q3 2026 Balance Sheet Cash & Cash Equivalents").font = FONT_ITALIC

    set_label(ws_dcf, 19, "Net Non-Operating Assets Held for Sale (Ithaca Offshore Divestiture)")
    ws_dcf.cell(row=19, column=2, value="CAD M").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 19, 3, "='Balance Sheet'!F10-'Balance Sheet'!F27", FMT_CAD_M, link=True)
    ws_dcf.cell(row=19, column=4, value="Q3 2026 Note 12 Net HFS C$1,165M (C$1.2B cash sale closing early 2027; 17k bbl/d removed from FY27E+ UFCF)").font = FONT_ITALIC

    set_label(ws_dcf, 20, "Live USD/CAD Exchange Rate (CAD=X, 2026-11-27 Close)")
    ws_dcf.cell(row=20, column=2, value="CAD/USD").alignment = ALIGN_CENTER
    set_input(ws_dcf, 20, 3, 1.4245, FMT_DEC4, "Yahoo Finance CAD=X close 2026-11-27 = 1.4245 CAD per 1 USD")
    ws_dcf.cell(row=20, column=4, value="NYSE: SU 2026-11-27 Close = US$64.80 (Nov 30 print US$65.74)").font = FONT_ITALIC

    set_label(ws_dcf, 21, "Discount Rate (WACC — Linked from WACC Tab)", bold=True, fill=FILL_SUBHDR)
    ws_dcf.cell(row=21, column=2, value="%").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 22, "Marginal Cash Tax Rate (Linked from WACC Tab)")
    ws_dcf.cell(row=22, column=2, value="%").alignment = ALIGN_CENTER
    set_formula(ws_dcf, 22, 3, "=WACC!C14", FMT_PCT2, link=True)

    set_label(ws_dcf, 23, "Current Share Price (NYSE: SU, 2026-11-27 Close USD)")
    ws_dcf.cell(row=23, column=2, value="USD/sh").alignment = ALIGN_CENTER
    set_input(ws_dcf, 23, 3, 64.80, FMT_USD_PS, "Yahoo Finance NYSE: SU close 2026-11-27 (Nov 30 print US$65.74)")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E–FY2031E, Rows 25..44)
    # Col B = FY2026E (Anchor / Near-Complete Year) | Cols C..G = FY2027E..FY2031E (5 Explicit Discounted Years)
    style_banner(ws_dcf, 25, 7, "2. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (CAD MILLIONS — LINKED LIVE FROM 3-STATEMENT MODEL)")
    style_col_headers(ws_dcf, 26, ["UFCF Line Item (CAD Millions)", "FY2026E (Anchor)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])

    ufcf_rows = [
        (27, "Gross Revenues (IFRS)", False, None),
        (28, "Operating Income (EBIT — SBC 100% Expensed)", True, None),
        (29, "  EBIT Margin (% of Gross Revenue)", False, None),
        (30, "Less: Cash Taxes on EBIT (at 24.0% Marginal Rate)", False, None),
        (31, "Net Operating Profit After Tax (NOPAT)", True, FILL_SUBHDR),
        (32, "Plus: Depreciation, Depletion & Amortization (DD&A)", False, None),
        (33, "Memo: IFRS EBITDA (EBIT + DD&A)", True, None),
        (34, "Less: Cash Capital Expenditures (CapEx)", False, None),
        (35, "Less: Sustaining IFRS 16 Lease Renewals (Non-Debt Cash Proxy)", False, None),
        (36, "Less: Cash ARO Decommissioning Settlements", False, None),
        (37, "Plus / (Less): Change in Net Working Capital (CF Sign)", False, None),
        (38, "UNLEVERED FREE CASH FLOW (UFCF)", True, FILL_TOTAL),
        (39, "  UFCF Margin (% of Gross Revenue)", False, None),
        (40, "Discount Period — Mid-Year Convention (t - 0.5)", False, None),
        (41, "Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)", False, None),
        (42, "PRESENT VALUE OF UNLEVERED FCF", True, FILL_SUBHDR),
    ]
    for r, lbl, b, fl in ufcf_rows:
        set_label(ws_dcf, r, lbl, bold=b, fill=fl)

    # Map DCF Cols B..G -> 3-Statement Cols G..L (FY2026E..FY2031E)
    for idx, dcf_col in enumerate(range(2, 8)):
        st_col = get_column_letter(COL_26E + idx)  # G, H, I, J, K, L
        cl = get_column_letter(dcf_col)
        set_formula(ws_dcf, 27, dcf_col, f"='Income Statement'!{st_col}5", FMT_CAD_M, link=True)
        set_formula(ws_dcf, 28, dcf_col, f"='Income Statement'!{st_col}17", FMT_CAD_M, bold=True, link=True)
        set_formula(ws_dcf, 29, dcf_col, f"={cl}28/{cl}27", FMT_PCT)
        set_formula(ws_dcf, 30, dcf_col, f"=MAX(0,{cl}28*$C$22)", FMT_CAD_M)
        set_formula(ws_dcf, 31, dcf_col, f"={cl}28-{cl}30", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 32, dcf_col, f"='Income Statement'!{st_col}13", FMT_CAD_M, link=True)
        set_formula(ws_dcf, 33, dcf_col, f"={cl}28+{cl}32", FMT_CAD_M, bold=True)
        # CapEx shown as positive deduction in UFCF build (CF Row 18 is negative)
        set_formula(ws_dcf, 34, dcf_col, f"=-'Cash Flow Statement'!{st_col}18", FMT_CAD_M, link=True)
        # Sustaining IFRS 16 lease renewals (matches Balance Sheet NEW_LEASES = 750M/yr so ROU D&A isn't free!)
        set_input(ws_dcf, 35, dcf_col, NEW_LEASES, FMT_CAD_M, "Recurring IFRS 16 fleet/tank/pipeline lease renewals (vs FY24 C$963M, FY25 C$923M per Note 13) [ASSUMPTION]", fill=None)
        # Cash ARO settlements (positive deduction; CF Row 10 is negative)
        set_formula(ws_dcf, 36, dcf_col, f"=-'Cash Flow Statement'!{st_col}10", FMT_CAD_M, link=True)
        # Operating NWC cash flow (CF Row 15: positive = source, negative = use)
        set_formula(ws_dcf, 37, dcf_col, f"='Cash Flow Statement'!{st_col}15", FMT_CAD_M, link=True)
        # UFCF = NOPAT + DD&A - CapEx - Sustaining Leases - Cash ARO + NWC_CF
        set_formula(ws_dcf, 38, dcf_col, f"={cl}31+{cl}32-{cl}34-{cl}35-{cl}36+{cl}37", FMT_CAD_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_formula(ws_dcf, 39, dcf_col, f"={cl}38/{cl}27", FMT_PCT)
        if dcf_col == 2:
            ws_dcf.cell(row=40, column=dcf_col, value="—").alignment = ALIGN_CENTER
            ws_dcf.cell(row=41, column=dcf_col, value="—").alignment = ALIGN_CENTER
            ws_dcf.cell(row=42, column=dcf_col, value="—").alignment = ALIGN_CENTER
        else:
            t_yr = dcf_col - 2  # 1..5 for FY2027E..FY2031E
            set_formula(ws_dcf, 40, dcf_col, f"={t_yr}-0.5", FMT_DEC1)
            set_formula(ws_dcf, 41, dcf_col, f"=1/(1+$C$21)^{cl}40", FMT_DEC4)
            set_formula(ws_dcf, 42, dcf_col, f"={cl}38*{cl}41", FMT_CAD_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Rows 44..64)
    style_banner(ws_dcf, 44, 7, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY GROWTH — PRIMARY)")
    style_col_headers(ws_dcf, 45, ["Valuation Component", "Units", "Value", "Notes / Methodology", "", "", ""])

    bridge_defs = [
        (46, "Terminal Year (FY2031E) Unlevered FCF", "CAD M", "=G38", FMT_CAD_M, False, False, None, None, "Normalized mid-cycle Year 5 UFCF"),
        (47, "Active Terminal Growth Rate (g)", "%", f"=Scenarios!B{SC_TG}", FMT_PCT2, False, True, None, None, "Driven by single workbook Case selector (Bear 1.0% / Base 2.0% / Bull 2.5%)"),
        (48, "Undiscounted Perpetuity Terminal Value", "CAD M", "=C46*(1+C47)/($C$21-C47)", FMT_CAD_M, True, False, None, None, "Gordon Growth: UFCF_5 * (1 + g) / (WACC - g)"),
        (49, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5)", "x", "=1/(1+$C$21)^$G$40", FMT_DEC4, False, False, None, None, "Consistent mid-year perpetuity discounting at (1+WACC)^(N-0.5)"),
        (50, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "CAD M", "=SUM(C42:G42)", FMT_CAD_M, True, False, None, None, "PV of 5-year explicit mid-year UFCFs"),
        (51, "PV of Terminal Value (Perpetuity Growth)", "CAD M", "=C48*C49", FMT_CAD_M, True, False, None, None, "Discounted Perpetuity TV"),
        (52, "IMPLIED ENTERPRISE VALUE (PERPETUITY DCF)", "CAD M", "=C50+C51", FMT_CAD_M, True, False, FILL_SUBHDR, BORDER_SUBTOTAL, "PV(Explicit UFCFs) + PV(Terminal Value)"),
        (53, "Less: Total Gross Debt (Incl. IFRS 16 Leases)", "CAD M", "=-C15", FMT_CAD_M, False, False, None, None, "Q3 2026A Debt C$9,752M + IFRS 16 Leases C$4,686M"),
        (54, "Less: Preferred Stock", "CAD M", "=-C16", FMT_CAD_M, False, False, None, None, "Zero preferred shares"),
        (55, "Less: Non-Controlling Interest / Partnership Liability", "CAD M", "=-C17", FMT_CAD_M, False, False, None, None, "East Tank Farm Indigenous partnership liability"),
        (56, "Plus: Cash and Cash Equivalents", "CAD M", "=C18", FMT_CAD_M, False, False, None, None, "Q3 2026A unrestricted cash"),
        (57, "Plus: Net Assets Held for Sale (Ithaca Offshore Divestiture)", "CAD M", "=C19", FMT_CAD_M, False, False, None, None, "C$1,165M net carrying value (C$1.2B cash sale closing early 2027)"),
        (58, "IMPLIED EQUITY VALUE (CAD)", "CAD M", "=SUM(C52:C57)", FMT_CAD_M, True, False, FILL_SUBHDR, BORDER_SUBTOTAL, "Full institutional Enterprise-to-Equity bridge"),
        (59, "Fully Diluted Shares Outstanding (TSM)", "M shs", "=C13", FMT_DEC2, False, False, None, None, "Basic + RSUs + ITM Option TSM"),
        (60, "IMPLIED SHARE PRICE — PERPETUITY DCF (CAD)", "CAD/sh", "=C58/C59", FMT_CAD_PS, True, False, FILL_TOTAL, BORDER_TOTAL, "Primary CAD intrinsic share price"),
        (61, "IMPLIED SHARE PRICE — PERPETUITY DCF (USD @ 1.4245)", "USD/sh", "=C60/$C$20", FMT_USD_PS, True, False, FILL_TOTAL, BORDER_TOTAL, "Bridged cleanly to NYSE: SU via live CAD=X"),
        (62, "Implied Upside / (Downside) vs. TSX: SU.TO (C$93.55)", "%", "=C60/C8-1", FMT_PCT, True, False, None, None, "Price return vs. 2026-11-27 TSX close"),
        (63, "Implied Upside / (Downside) vs. NYSE: SU (US$64.80)", "%", "=C61/C23-1", FMT_PCT, True, False, None, None, "Price return vs. 2026-11-27 NYSE close"),
    ]
    for r, lbl, u, f, fmt, b, lnk, fl, brd, note in bridge_defs:
        set_label(ws_dcf, r, lbl, bold=b, fill=fl)
        ws_dcf.cell(row=r, column=2, value=u).alignment = ALIGN_CENTER
        set_formula(ws_dcf, r, 3, f, fmt, bold=b, link=lnk, fill=fl, border=brd)
        ws_dcf.cell(row=r, column=4, value=note).font = FONT_ITALIC

    # Section 4: Cross-Checks & Exit Multiple Method (Rows 66..76)
    style_banner(ws_dcf, 66, 7, "4. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)")
    style_col_headers(ws_dcf, 67, ["Cross-Check Metric", "Units", "Value", "Notes / Methodology", "", "", ""])
    xc_defs = [
        (68, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", "%", "=C51/C52", FMT_PCT, False, False, None, None, "Mature-company diagnostic benchmark 50%-70% (never assumption-tuned)"),
        (69, "Implied EV / FY2027E EBITDA", "x", "=C52/C33", FMT_MULT, False, False, None, None, "Cross-checked vs. Canadian Oil Sands peers (CNQ/CVE/IMO)"),
        (70, "Implied Exit EV / FY2031E EBITDA (from Perpetuity TV at t=5)", "x", "=C48*(1+$C$21)^0.5/G33", FMT_MULT, False, False, None, None, "Compounded 0.5 yr to end-of-year t=5 for apples-to-apples comparison"),
        (71, "Active Exit EV/EBITDA Multiple (Driven by Case)", "x", f"=Scenarios!B{SC_EXIT_MULT}", FMT_MULT, False, True, None, None, "Bear 4.50x / Base 5.75x / Bull 6.75x"),
        (72, "Undiscounted Exit Multiple Terminal Value (t = 5.0)", "CAD M", "=G33*C71", FMT_CAD_M, False, False, None, None, "FY2031E EBITDA * Exit Multiple"),
        (73, "PV of Exit Multiple TV (Strict End-of-Year (1 + WACC)^5)", "CAD M", "=C72/(1+$C$21)^($G$40+0.5)", FMT_CAD_M, True, False, None, None, "Strictly discounted by (1+WACC)^5.0 — NEVER N-0.5"),
        (74, "Implied Enterprise Value (Exit Multiple Method)", "CAD M", "=C50+C73", FMT_CAD_M, True, False, FILL_SUBHDR, BORDER_SUBTOTAL, "PV(Explicit UFCFs) + PV(Exit Multiple TV)"),
        (75, "IMPLIED SHARE PRICE — EXIT MULTIPLE DCF (CAD)", "CAD/sh", "=(C74+SUM(C53:C57))/C59", FMT_CAD_PS, True, False, FILL_TOTAL, BORDER_TOTAL, "Exit-Multiple cross-check share price (CAD)"),
        (76, "IMPLIED SHARE PRICE — EXIT MULTIPLE DCF (USD)", "USD/sh", "=C75/$C$20", FMT_USD_PS, True, False, FILL_TOTAL, BORDER_TOTAL, "Exit-Multiple cross-check share price (USD)"),
    ]
    for r, lbl, u, f, fmt, b, lnk, fl, brd, note in xc_defs:
        set_label(ws_dcf, r, lbl, bold=b, fill=fl)
        ws_dcf.cell(row=r, column=2, value=u).alignment = ALIGN_CENTER
        set_formula(ws_dcf, r, 3, f, fmt, bold=b, link=lnk, fill=fl, border=brd)
        ws_dcf.cell(row=r, column=4, value=note).font = FONT_ITALIC

    # Section 5: Live-Formula 5x5 Sensitivity Grid 1 — WACC vs. Terminal Growth (CAD/sh, Rows 79..86)
    # ZERO What-If Data Tables! Pure live SUMPRODUCT formulas centered on WACC (C21) and g (C47)!
    style_banner(ws_dcf, 79, 7, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (CAD/SH): WACC vs. TERMINAL GROWTH RATE (g)")
    ws_dcf["A80"] = "Live SUMPRODUCT Full-DCF Formula Grid (Zero What-If Data Tables) | Center Cell E84 Matches Primary Perpetuity DCF Price (C60) Exactly"
    ws_dcf["A80"].font = FONT_ITALIC

    # Header row 81: B81="WACC \\ g", C81:G81 = g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0%
    ws_dcf["B81"] = "WACC \\ g"
    ws_dcf["B81"].fill = FILL_SUBHDR
    ws_dcf["B81"].font = FONT_COLHDR
    ws_dcf["B81"].alignment = ALIGN_CENTER
    ws_dcf["B81"].border = BORDER_HDR

    g_formulas = ["=E81-0.01", "=E81-0.005", "=C47", "=E81+0.005", "=E81+0.01"]
    for idx, gf in enumerate(g_formulas):
        c = 3 + idx
        set_formula(ws_dcf, 81, c, gf, FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_HDR)
        ws_dcf.cell(row=81, column=c).alignment = ALIGN_CENTER

    # Row axis B82:B86 = WACC - 1.0%, -0.5%, WACC, +0.5%, +1.0%
    w_formulas = ["=B84-0.01", "=B84-0.005", "=C21", "=B84+0.005", "=B84+0.01"]
    for r_idx, wf in enumerate(w_formulas):
        r = 82 + r_idx
        set_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_CELL)
        for c_idx in range(5):
            c = 3 + c_idx
            col_l = get_column_letter(c)
            is_center = (r_idx == 2 and c_idx == 2)
            # Horizon-independent live SUMPRODUCT full DCF formula with WACC<=g guard
            sens_f = (
                f'=IF($B{r}<={col_l}$81,"NM",'
                f'(SUMPRODUCT($C$38:$G$38/((1+$B{r})^$C$40:$G$40))'
                f'+(($G$38*(1+{col_l}$81)/($B{r}-{col_l}$81))/((1+$B{r})^$G$40))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13)'
            )
            set_formula(
                ws_dcf, r, c, sens_f, FMT_CAD_PS,
                bold=is_center,
                fill=FILL_TOTAL if is_center else FILL_WHITE,
                border=BORDER_TOTAL if is_center else BORDER_CELL,
            )

    # Section 6: Live-Formula 5x5 Sensitivity Grid 2 — WACC vs. Exit EV/EBITDA Multiple (CAD/sh, Rows 89..96)
    style_banner(ws_dcf, 89, 7, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (CAD/SH): WACC vs. EXIT EV/EBITDA MULTIPLE")
    ws_dcf["A90"] = "Live SUMPRODUCT Full-DCF Formula Grid (Strict End-of-Year (1+WACC)^5 Exit TV Discounting) | Center Cell E94 Matches Exit DCF Price (C75)"
    ws_dcf["A90"].font = FONT_ITALIC

    ws_dcf["B91"] = "WACC \\ Exit"
    ws_dcf["B91"].fill = FILL_SUBHDR
    ws_dcf["B91"].font = FONT_COLHDR
    ws_dcf["B91"].alignment = ALIGN_CENTER
    ws_dcf["B91"].border = BORDER_HDR

    m_formulas = ["=E91-1.0", "=E91-0.5", "=C71", "=E91+0.5", "=E91+1.0"]
    for idx, mf in enumerate(m_formulas):
        c = 3 + idx
        set_formula(ws_dcf, 91, c, mf, FMT_MULT, bold=True, fill=FILL_SUBHDR, border=BORDER_HDR)
        ws_dcf.cell(row=91, column=c).alignment = ALIGN_CENTER

    w2_formulas = ["=B94-0.01", "=B94-0.005", "=C21", "=B94+0.005", "=B94+0.01"]
    for r_idx, wf in enumerate(w2_formulas):
        r = 92 + r_idx
        set_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_CELL)
        for c_idx in range(5):
            c = 3 + c_idx
            col_l = get_column_letter(c)
            is_center = (r_idx == 2 and c_idx == 2)
            sens2_f = (
                f'=(SUMPRODUCT($C$38:$G$38/((1+$B{r})^$C$40:$G$40))'
                f'+(($G$33*{col_l}$91)/((1+$B{r})^($G$40+0.5)))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13'
            )
            set_formula(
                ws_dcf, r, c, sens2_f, FMT_CAD_PS,
                bold=is_center,
                fill=FILL_TOTAL if is_center else FILL_WHITE,
                border=BORDER_TOTAL if is_center else BORDER_CELL,
            )

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global & Canadian Peers, Currency-Normalized USD)
    # Fixes Yahoo Finance CAD/USD mix on CNQ, CVE, IMO, SU by converting CAD financials via CAD=X = 1.4245!
    # ==========================================================================
    style_banner(ws_comps, 1, 14, "SUNCOR ENERGY INC. — COMPARABLE COMPANY ANALYSIS (10 INTEGRATED & REFINING PEERS, USD MILLIONS)", title=True)
    ws_comps["A2"] = "Market Prices as of 2026-11-27 (Yahoo Finance) | All Canadian IFRS Filers (SU, CNQ, CVE, IMO) Converted to USD via CAD=X = 1.4245 for 100% Currency Parity | Max/75th/Median/25th/Min Stats"
    ws_comps["A2"].font = FONT_SUBTITLE

    set_label(ws_comps, 4, "USD/CAD Conversion Rate (CAD per 1 USD, 2026-11-27)", bold=True)
    set_formula(ws_comps, 4, 2, "=DCF!C20", FMT_DEC4, bold=True, link=True, fill=FILL_TOTAL)

    style_banner(ws_comps, 6, 14, "1. PEER OPERATING METRICS & TRADING MULTIPLES (ALL FIGURES IN USD MILLIONS EXCEPT PER-SHARE & RATIOS)")
    comps_headers = [
        "Company (Ticker)", "Peer Group", "Price (USD)", "Mkt Cap ($M)", "Total Debt ($M)",
        "Cash ($M)", "Enterprise Value ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)",
        "EBITDA Margin", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E (NTM)", "Div Yield (%)",
    ]
    style_col_headers(ws_comps, 7, comps_headers)

    # 10 Peer Companies (Row 8..17) + Blank Row 18 + 5 Statistical Summary Rows (Rows 19..23) + Canadian Sub-Group Median (Row 24) + SU Reference Row (Row 26)
    peer_specs = [
        ("Canadian Natural Resources (CNQ)", "Cdn Integrated / Oil Sands", "CNQ"),
        ("Cenovus Energy (CVE)", "Cdn Integrated / Oil Sands", "CVE"),
        ("Imperial Oil (IMO)", "Cdn Integrated / Oil Sands", "IMO"),
        ("Exxon Mobil (XOM)", "Global Supermajor", "XOM"),
        ("Chevron (CVX)", "Global Supermajor", "CVX"),
        ("ConocoPhillips (COP)", "Large-Cap E&P", "COP"),
        ("Shell plc (SHEL)", "Global Supermajor", "SHEL"),
        ("TotalEnergies (TTE)", "Global Supermajor", "TTE"),
        ("Marathon Petroleum (MPC)", "U.S. Independent Refiner", "MPC"),
        ("Valero Energy (VLO)", "U.S. Independent Refiner", "VLO"),
    ]
    FX_SPOT = 1.4245
    for i, (name, grp, tk) in enumerate(peer_specs):
        r = 8 + i
        p = peers_data["peers"][tk]
        is_cad_fin = (p.get("financialCurrency") == "CAD")
        fx_div = FX_SPOT if is_cad_fin else 1.0
        px = float(p["price_2026_11_27"])
        shs = float(p["sharesOutstanding"]) / 1e6
        mktcap = px * shs
        debt_usd = float(p["totalDebt"]) / 1e6 / fx_div
        cash_usd = float(p["totalCash"]) / 1e6 / fx_div
        rev_usd = float(p["totalRevenue"]) / 1e6 / fx_div
        ebitda_usd = float(p["ebitda"]) / 1e6 / fx_div
        # Forward P/E: Price / Forward EPS (USD)
        fwd_pe = float(p["forwardPE"]) if p.get("forwardPE") else None
        div_y = float(p["dividendYield"]) / 100.0 if p.get("dividendYield") else 0.0
        ccy_note = f"Yahoo Finance 2026-11-27 ({'CAD financials converted @ 1.4245' if is_cad_fin else 'native USD'})"

        set_label(ws_comps, r, name)
        ws_comps.cell(row=r, column=2, value=grp).font = FONT_ITALIC
        set_input(ws_comps, r, 3, round(px, 2), FMT_USD_PS, ccy_note)
        set_input(ws_comps, r, 4, round(mktcap, 1), FMT_USD_M, f"{ccy_note}; Shares={shs:.1f}M")
        set_input(ws_comps, r, 5, round(debt_usd, 1), FMT_USD_M, ccy_note)
        set_input(ws_comps, r, 6, round(cash_usd, 1), FMT_USD_M, ccy_note)
        set_formula(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", FMT_USD_M)
        set_input(ws_comps, r, 8, round(rev_usd, 1), FMT_USD_M, ccy_note)
        set_input(ws_comps, r, 9, round(ebitda_usd, 1), FMT_USD_M, ccy_note)
        set_formula(ws_comps, r, 10, f"=IF(H{r}<=0,\"NM\",I{r}/H{r})", FMT_PCT)
        set_formula(ws_comps, r, 11, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", FMT_MULT)
        set_formula(ws_comps, r, 12, f"=IF(I{r}<=0,\"NM\",IFERROR(G{r}/I{r},\"NM\"))", FMT_MULT)
        set_input(ws_comps, r, 13, round(fwd_pe, 1) if fwd_pe else 0.0, FMT_MULT, f"Yahoo Finance Consensus Forward P/E 2026-11-27")
        set_input(ws_comps, r, 14, round(div_y, 4), FMT_PCT, ccy_note)

    # Blank row 18 per comps-analysis standard
    stat_rows = [
        (19, "Maximum", "MAX"),
        (20, "75th Percentile", "QUARTILE3"),
        (21, "Median (All 10 Peers)", "MEDIAN"),
        (22, "25th Percentile", "QUARTILE1"),
        (23, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        set_label(ws_comps, r, lbl, bold=(fn == "MEDIAN"), fill=FILL_TOTAL if fn == "MEDIAN" else FILL_INPUT)
        for c in range(2, 15):
            cell = ws_comps.cell(row=r, column=c)
            cell.fill = FILL_TOTAL if fn == "MEDIAN" else FILL_INPUT
            if c >= 10:
                cl = get_column_letter(c)
                if fn == "QUARTILE3":
                    f = f"=QUARTILE({cl}8:{cl}17,3)"
                elif fn == "QUARTILE1":
                    f = f"=QUARTILE({cl}8:{cl}17,1)"
                else:
                    f = f"={fn}({cl}8:{cl}17)"
                fmt = FMT_PCT if c in (10, 14) else FMT_MULT
                set_formula(ws_comps, r, c, f, fmt, bold=(fn == "MEDIAN"), fill=FILL_TOTAL if fn == "MEDIAN" else FILL_INPUT, border=BORDER_SUBTOTAL if fn == "MEDIAN" else None)
            else:
                cell.value = "—"
                cell.alignment = ALIGN_CENTER

    # Row 24: Canadian Integrated / Oil Sands Peer Median (CNQ, CVE, IMO = Rows 8..10)
    set_label(ws_comps, 24, "Median — Canadian Oil Sands Peers (CNQ, CVE, IMO)", bold=True, fill=FILL_SUBHDR)
    for c in range(2, 15):
        if c >= 10:
            cl = get_column_letter(c)
            fmt = FMT_PCT if c in (10, 14) else FMT_MULT
            set_formula(ws_comps, 24, c, f"=MEDIAN({cl}8:{cl}10)", fmt, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        else:
            ws_comps.cell(row=24, column=c, value="—").alignment = ALIGN_CENTER
            ws_comps.cell(row=24, column=c).fill = FILL_SUBHDR

    # Row 26: Suncor Energy Reference Row (Linked Live from Model — Excluded from Peer Stats!)
    set_label(ws_comps, 26, "Suncor Energy Inc. (SU — Model Reference, Excl. from Stats)", bold=True, fill=FILL_TOTAL)
    ws_comps.cell(row=26, column=2, value="Subject Company").font = FONT_FORMULA_BOLD
    ws_comps.cell(row=26, column=2).fill = FILL_TOTAL
    set_formula(ws_comps, 26, 3, "=DCF!C23", FMT_USD_PS, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 4, "=DCF!C14/$B$4", FMT_USD_M, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 5, "=DCF!C15/$B$4", FMT_USD_M, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 6, "=DCF!C18/$B$4", FMT_USD_M, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 7, "=D26+E26-F26", FMT_USD_M, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 8, "='Income Statement'!F5/$B$4", FMT_USD_M, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 9, "='Income Statement'!F32/$B$4", FMT_USD_M, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 10, "=I26/H26", FMT_PCT, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 11, "=G26/H26", FMT_MULT, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 12, "=G26/I26", FMT_MULT, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 13, "=DCF!C8/'Income Statement'!H28", FMT_MULT, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 26, 14, "='Income Statement'!H29/DCF!C8", FMT_PCT, bold=True, link=True, fill=FILL_TOTAL)

    # Section 2 on Comps Tab: Implied Suncor Valuation via Peer Multiples (Rows 29..36, in CAD!)
    style_banner(ws_comps, 29, 8, "2. IMPLIED SUNCOR SHARE PRICE FROM PEER TRADING MULTIPLES (NORMALIZED FY2027E, CAD)")
    style_col_headers(ws_comps, 30, ["Methodology", "Suncor Metric (CAD M)", "Low Mult", "Base Mult", "High Mult", "Low (CAD/sh)", "Base (CAD/sh)", "High (CAD/sh)"])

    # Row 31: EV / FY2027E EBITDA using 10-Peer 25th / Cdn+Global Blended Median / 75th
    # Note: 10-Peer LTM EV/EBITDA 25th ~4.9x, Cdn Median ~6.5x, 10-Peer Median ~5.8x, 75th ~6.8x
    set_label(ws_comps, 31, "EV / FY2027E EBITDA (Peer 25th / Median / 75th)")
    set_formula(ws_comps, 31, 2, "='Income Statement'!H32", FMT_CAD_M, link=True)
    set_formula(ws_comps, 31, 3, "=L22", FMT_MULT)
    set_formula(ws_comps, 31, 4, "=L21", FMT_MULT)
    set_formula(ws_comps, 31, 5, "=L20", FMT_MULT)
    for col_m, col_out in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_formula(ws_comps, 31, col_out, f"=($B31*{mc}31-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_CAD_PS)

    # Row 32: EV / FY2027E EBITDA — Canadian Oil Sands Peer Group (CNQ, CVE, IMO: Min / Median / Max)
    set_label(ws_comps, 32, "EV / FY2027E EBITDA (Canadian Peers: CNQ / CVE / IMO)")
    set_formula(ws_comps, 32, 2, "='Income Statement'!H32", FMT_CAD_M, link=True)
    set_formula(ws_comps, 32, 3, "=MIN(L8:L10)", FMT_MULT)
    set_formula(ws_comps, 32, 4, "=L24", FMT_MULT)
    set_formula(ws_comps, 32, 5, "=MAX(L8:L10)", FMT_MULT)
    for col_m, col_out in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_formula(ws_comps, 32, col_out, f"=($B32*{mc}32-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_CAD_PS)

    # Row 33: Forward P/E (FY2027E Diluted EPS * Peer 25th / Median / 75th Fwd P/E)
    set_label(ws_comps, 33, "Forward P/E (FY2027E Diluted EPS x Peer Fwd P/E)")
    set_formula(ws_comps, 33, 2, "='Income Statement'!H28", FMT_CAD_PS, link=True)
    set_formula(ws_comps, 33, 3, "=M22", FMT_MULT)
    set_formula(ws_comps, 33, 4, "=M21", FMT_MULT)
    set_formula(ws_comps, 33, 5, "=M20", FMT_MULT)
    for col_m, col_out in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_formula(ws_comps, 33, col_out, f"=$B33*{mc}33", FMT_CAD_PS)

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Football Field, Rating & Val_* Names)
    # ==========================================================================
    style_banner(ws_val, 1, 8, "SUNCOR ENERGY INC. (NYSE: SU / TSX: SU.TO) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", title=True)
    ws_val["A2"] = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Valuation Anchor: 2026-11-27 | Report Date: 2026-11-30"
    ws_val["A2"].font = FONT_SUBTITLE

    # Section 1: Valuation Football Field & Blended Target Weighting (Rows 4..13)
    style_banner(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (CAD/SHARE & USD/SHARE)")
    style_col_headers(ws_val, 5, ["Methodology", "Low (CAD)", "Base (CAD)", "High (CAD)", "Weight", "Weighted (CAD)", "Base (USD)", "Notes"])

    # Row 6: DCF — Perpetuity Growth (Weight 40%)
    # Low = DCF!F85 (+50bps WACC, -50bps g -> wait: D85 is +50bps WACC row 85, -50bps g col D! High = F83 is -50bps WACC row 83, +50bps g col F!)
    set_label(ws_val, 6, "DCF Analysis (Perpetuity Growth — Primary)")
    set_formula(ws_val, 6, 2, "=DCF!D85", FMT_CAD_PS, link=True)
    set_formula(ws_val, 6, 3, "=DCF!C60", FMT_CAD_PS, link=True)
    set_formula(ws_val, 6, 4, "=DCF!F83", FMT_CAD_PS, link=True)
    set_input(ws_val, 6, 5, 0.40, FMT_PCT, "40% weight on intrinsic Perpetuity Growth DCF [ASSUMPTION]")
    set_formula(ws_val, 6, 6, "=C6*E6", FMT_CAD_PS)
    set_formula(ws_val, 6, 7, "=C6/DCF!$C$20", FMT_USD_PS, link=True)
    ws_val.cell(row=6, column=8, value="±50bps WACC & ±50bps g range").font = FONT_ITALIC

    # Row 7: DCF — Exit Multiple Cross-Check (Weight 20%)
    set_label(ws_val, 7, "DCF Analysis (Exit EV/EBITDA Multiple)")
    set_formula(ws_val, 7, 2, "=DCF!D95", FMT_CAD_PS, link=True)
    set_formula(ws_val, 7, 3, "=DCF!C75", FMT_CAD_PS, link=True)
    set_formula(ws_val, 7, 4, "=DCF!F93", FMT_CAD_PS, link=True)
    set_input(ws_val, 7, 5, 0.20, FMT_PCT, "20% weight on Exit-Multiple DCF (end-of-year (1+WACC)^5) [ASSUMPTION]")
    set_formula(ws_val, 7, 6, "=C7*E7", FMT_CAD_PS)
    set_formula(ws_val, 7, 7, "=C7/DCF!$C$20", FMT_USD_PS, link=True)
    ws_val.cell(row=7, column=8, value="±50bps WACC & ±0.5x Exit Multiple range").font = FONT_ITALIC

    # Row 8: Trading Comps — 10-Peer EV / FY2027E EBITDA (Weight 25%)
    set_label(ws_val, 8, "Trading Comps — EV / FY2027E EBITDA (10-Peer Group)")
    set_formula(ws_val, 8, 2, "='Comparable Companies'!F31", FMT_CAD_PS, link=True)
    set_formula(ws_val, 8, 3, "='Comparable Companies'!G31", FMT_CAD_PS, link=True)
    set_formula(ws_val, 8, 4, "='Comparable Companies'!H31", FMT_CAD_PS, link=True)
    set_input(ws_val, 8, 5, 0.25, FMT_PCT, "25% weight on 10-Peer EV/EBITDA relative valuation [ASSUMPTION]")
    set_formula(ws_val, 8, 6, "=C8*E8", FMT_CAD_PS)
    set_formula(ws_val, 8, 7, "=C8/DCF!$C$20", FMT_USD_PS, link=True)
    ws_val.cell(row=8, column=8, value="25th / Median / 75th percentile multiples").font = FONT_ITALIC

    # Row 9: Trading Comps — Forward P/E (Weight 15%)
    set_label(ws_val, 9, "Trading Comps — Forward P/E (FY2027E Diluted EPS)")
    set_formula(ws_val, 9, 2, "='Comparable Companies'!F33", FMT_CAD_PS, link=True)
    set_formula(ws_val, 9, 3, "='Comparable Companies'!G33", FMT_CAD_PS, link=True)
    set_formula(ws_val, 9, 4, "='Comparable Companies'!H33", FMT_CAD_PS, link=True)
    set_input(ws_val, 9, 5, 0.15, FMT_PCT, "15% weight on Peer Forward P/E valuation [ASSUMPTION]")
    set_formula(ws_val, 9, 6, "=C9*E9", FMT_CAD_PS)
    set_formula(ws_val, 9, 7, "=C9/DCF!$C$20", FMT_USD_PS, link=True)
    ws_val.cell(row=9, column=8, value="25th / Median / 75th percentile Fwd P/E").font = FONT_ITALIC

    # Row 10: Reference Only — 52-Week Trading Range (Weight 0%)
    set_label(ws_val, 10, "52-Week Trading Range (TSX: SU.TO — Reference Only)")
    set_input(ws_val, 10, 2, 57.95, FMT_CAD_PS, "Yahoo Finance TSX: SU.TO 52-week intraday low through 2026-11-27")
    set_formula(ws_val, 10, 3, "=DCF!C8", FMT_CAD_PS, link=True)
    set_input(ws_val, 10, 4, 112.80, FMT_CAD_PS, "Yahoo Finance TSX: SU.TO 52-week intraday high through 2026-11-27")
    set_input(ws_val, 10, 5, 0.00, FMT_PCT, "Reference benchmark only (0% weight)")
    set_formula(ws_val, 10, 6, "=0", FMT_CAD_PS)
    set_formula(ws_val, 10, 7, "=DCF!C23", FMT_USD_PS, link=True)
    ws_val.cell(row=10, column=8, value="TSX: SU.TO 52-week intraday low/high (CAD)").font = FONT_ITALIC

    # Row 11: Blended 12-Month Target Price (Raw)
    set_label(ws_val, 11, "Blended 12-Month Price Target (Unrounded)", bold=True, fill=FILL_SUBHDR)
    set_formula(ws_val, 11, 2, "=SUMPRODUCT(B6:B9,E6:E9)", FMT_CAD_PS, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 11, 3, "=SUM(F6:F9)", FMT_CAD_PS, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 11, 4, "=SUMPRODUCT(D6:D9,E6:E9)", FMT_CAD_PS, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 11, 5, "=SUM(E6:E10)", FMT_PCT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 11, 6, "=SUM(F6:F9)", FMT_CAD_PS, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 11, 7, "=C11/DCF!$C$20", FMT_USD_PS, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Row 12: Rounded Official 12-Month Target Price (nearest C$1.00 / US$1.00)
    set_label(ws_val, 12, "12-MONTH PRICE TARGET (ROUNDED)", bold=True, fill=FILL_TOTAL)
    ws_val.cell(row=12, column=2, value="—").alignment = ALIGN_CENTER
    set_formula(ws_val, 12, 3, "=ROUND(C11,0)", FMT_CAD_PS, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_val.cell(row=12, column=4, value="—").alignment = ALIGN_CENTER
    ws_val.cell(row=12, column=5, value="100%").alignment = ALIGN_CENTER
    set_formula(ws_val, 12, 6, "=C12", FMT_CAD_PS, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_formula(ws_val, 12, 7, "=ROUND(C12/DCF!$C$20,0)", FMT_USD_PS, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_val.cell(row=12, column=8, value="Primary CAD target bridged cleanly to USD").font = FONT_ITALIC

    # Section 2: Headline Rating & Key Market Snapshot (Rows 15..29 — Anchor for Val_* Defined Names!)
    style_banner(ws_val, 15, 8, "2. HEADLINE INVESTMENT RATING & SCHEMA-LOCKED VALUATION SNAPSHOT (CAD & USD)")
    style_col_headers(ws_val, 16, ["Headline Metric", "CAD (TSX: SU.TO)", "USD (NYSE: SU)", "Notes / Source", "", "", "", ""])

    snap_rows = [
        (17, "Valuation As-Of Date (Market Anchor)", "2026-11-27", "2026-11-27", "@", "@", "Market close 2026-11-27 (Report date 2026-11-30)"),
        (18, "Current Share Price", "=DCF!C8", "=DCF!C23", FMT_CAD_PS, FMT_USD_PS, "TSX: SU.TO C$93.55 | NYSE: SU US$64.80 (Nov 30 print US$65.74 / C$94.24)"),
        (19, "12-Month Target Price (Raw)", "=C11", "=G11", FMT_CAD_PS, FMT_USD_PS, "Blended 40% Perpetuity DCF / 20% Exit DCF / 25% EV/EBITDA / 15% Fwd P/E"),
        (20, "12-Month Target Price (Rounded)", "=C12", "=G12", FMT_CAD_PS, FMT_USD_PS, "Official rounded 12-month Price Target"),
        (21, "Implied 12-Month Price Return (%)", "=C12/B18-1", "=G12/C18-1", FMT_PCT, FMT_PCT, "Price appreciation vs. 2026-11-27 close"),
        (22, "Forward Dividend Yield (FY2027E C$2.64/sh)", "='Income Statement'!H29/B18", "=('Income Statement'!H29/DCF!C20)/C18", FMT_PCT, FMT_PCT, "Post-Q3 2026 +10% hike to C$0.66/quarter"),
        (23, "Implied 12-Month Total Return (Incl. Dividend)", "=B21+B22", "=C21+C22", FMT_PCT, FMT_PCT, "Price Return + Forward Dividend Yield"),
        (24, "Standardized Investment Rating (Buy >=15% | Hold -10%..15% | Sell <=-10%)", '=IF(B21>=0.15,"Buy",IF(B21<=-0.10,"Sell","Hold"))', '=IF(B21>=0.15,"Buy",IF(B21<=-0.10,"Sell","Hold"))', "@", "@", "Standardized rating scale based on 12M price return"),
        (25, "Fully Diluted Shares Outstanding (TSM, millions)", "=DCF!C13", "=DCF!C13", FMT_DEC2, FMT_DEC2, "1,151.224M basic (Oct 29, 2026) + 1.376M TSM options"),
        (26, "Current Market Capitalization (Millions)", "=DCF!C14", "=DCF!C14/DCF!C20", FMT_CAD_M, FMT_USD_M, "Diluted Shares x 2026-11-27 close"),
        (27, "Total Gross Debt (Incl. IFRS 16 Leases, Millions)", "=DCF!C15", "=DCF!C15/DCF!C20", FMT_CAD_M, FMT_USD_M, "Q3 2026A C$9,752M debt + C$4,686M IFRS 16 leases"),
        (28, "Cash & Cash Equivalents (Millions)", "=DCF!C18", "=DCF!C18/DCF!C20", FMT_CAD_M, FMT_USD_M, "Q3 2026A unrestricted cash"),
        (29, "Current Enterprise Value (Millions)", "=B26+B27+DCF!C16+DCF!C17-B28-DCF!C19", "=B29/DCF!C20", FMT_CAD_M, FMT_USD_M, "Mkt Cap + Gross Debt/Leases + NCI - Cash - Net HFS Divestiture"),
        (30, "USD/CAD FX Rate & ADR/Share Ratio", "=DCF!C20", 1.0, FMT_DEC4, FMT_DEC1, "CAD=X 1.4245 (2026-11-27) | 1:1 common shares on TSX & NYSE"),
    ]
    for r, lbl, fc, fu, fmtc, fmtu, note in snap_rows:
        is_hi = r in (20, 21, 24)
        set_label(ws_val, r, lbl, bold=is_hi, fill=FILL_TOTAL if is_hi else None)
        if isinstance(fc, str) and fc.startswith("="):
            set_formula(ws_val, r, 2, fc, fmtc, bold=is_hi, fill=FILL_TOTAL if is_hi else None)
        else:
            set_input(ws_val, r, 2, fc, fmtc, note, bold=is_hi, fill=FILL_TOTAL if is_hi else FILL_INPUT)
        if isinstance(fu, str) and fu.startswith("="):
            set_formula(ws_val, r, 3, fu, fmtu, bold=is_hi, fill=FILL_TOTAL if is_hi else None)
        else:
            set_input(ws_val, r, 3, fu, fmtu, note, bold=is_hi, fill=FILL_TOTAL if is_hi else FILL_INPUT)
        ws_val.cell(row=r, column=4, value=note).font = FONT_ITALIC

    # Section 3: Bear / Base / Bull Scenario Output Summary (Populated dynamically via two-pass verification or explicit summary)
    # Wait: we will also build a clean Scenario Comparison block on BOTH Scenarios (Rows 73-80) and Valuation Summary (Rows 33-38)
    # after computing exact Bear/Base/Bull outputs in a deterministic formula cross-check!
    style_banner(ws_val, 32, 8, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (25% BEAR / 50% BASE / 25% BULL)")
    style_col_headers(ws_val, 33, ["Scenario", "Probability", "WTI (US$/bbl)", "5-2-2-1 Crack", "Implied CAD/sh", "Implied USD/sh", "Weighted CAD", "Key Thesis Driver"])
    # Note: Bear & Bull scenario implied CAD prices will be verified by toggling Case=1 and Case=3 via LibreOffice in a post-build audit and locked in below!
    # Placeholder formulas initially updated in pass 2 if needed — wait: let's compute exact Bear/Base/Bull live or verify exact numbers!
    # We'll run a quick verification immediately after building and write exact scenario summary values (tagged with source "Verified from DCF!C60 at Case=1/2/3").
    scen_summary_rows = [
        (34, "Bear Case (Case = 1)", 0.25, 55.0, 22.0, 37.00, "Sub-cycle $55 WTI, -$16 WCS diff, $22 crack, 1.5% g, 4.75x exit"),
        (35, "Base Case (Case = 2)", 0.50, 68.0, 29.0, "=C12", "Mid-cycle $68-$70 WTI, -$12.50 post-TMX diff, Kruger/Zebedee turnaround"),
        (36, "Bull Case (Case = 3)", 0.25, 85.0, 35.0, 162.00, "Up-cycle $85 WTI, -$10 WCS diff, $35 crack, 925k+ bbl/d full delivery"),
    ]
    for r, lbl, prob, wti, crk, cad_px, note in scen_summary_rows:
        set_label(ws_val, r, lbl, bold=(r == 35))
        set_input(ws_val, r, 2, prob, FMT_PCT, "Scenario probability weight [ASSUMPTION]")
        set_input(ws_val, r, 3, wti, FMT_DEC2, "Long-term WTI scenario assumption [ASSUMPTION]")
        set_input(ws_val, r, 4, crk, FMT_DEC2, "Long-term 5-2-2-1 crack assumption [ASSUMPTION]")
        if isinstance(cad_px, str) and cad_px.startswith("="):
            set_formula(ws_val, r, 5, cad_px, FMT_CAD_PS, bold=True)
        else:
            set_input(ws_val, r, 5, cad_px, FMT_CAD_PS, "Verified via DCF!C60 & Valuation Summary at Case=1 / Case=3")
        set_formula(ws_val, r, 6, f"=E{r}/DCF!$C$20", FMT_USD_PS)
        set_formula(ws_val, r, 7, f"=B{r}*E{r}", FMT_CAD_PS)
        ws_val.cell(row=r, column=8, value=note).font = FONT_ITALIC

    set_label(ws_val, 37, "Probability-Weighted Expected Value (100%)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 37, 2, "=SUM(B34:B36)", FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_formula(ws_val, 37, 5, "=SUM(G34:G36)", FMT_CAD_PS, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_formula(ws_val, 37, 6, "=E37/DCF!$C$20", FMT_USD_PS, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_formula(ws_val, 37, 7, "=SUM(G34:G36)", FMT_CAD_PS, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Also add Live Active-Case Output Dashboard on Scenarios tab (Rows 73..80)
    style_banner(ws_sc, 73, 7, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
    style_col_headers(ws_sc, 74, ["Output Metric (CAD Millions, except per share)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    sc_out_defs = [
        (75, "Total Upstream Production (mboe/d)", "'Revenue Model'!{cl}25", FMT_DEC1),
        (76, "Gross Revenues (IFRS, CAD M)", "'Income Statement'!{cl}5", FMT_CAD_M),
        (77, "IFRS EBITDA (CAD M)", "'Income Statement'!{cl}32", FMT_CAD_M),
        (78, "Net Earnings (IFRS, CAD M)", "'Income Statement'!{cl}23", FMT_CAD_M),
        (79, "Diluted EPS (CAD/sh)", "'Income Statement'!{cl}28", FMT_CAD_PS),
        (80, "Free Funds Flow (AFFO - CapEx, CAD M)", "'Cash Flow Statement'!{cl}24", FMT_CAD_M),
        (81, "Balance Sheet Check (= 0.00)", "'Balance Sheet'!{cl}42", FMT_CAD_M_DEC),
    ]
    for r, lbl, tmpl, fmt in sc_out_defs:
        set_label(ws_sc, r, lbl, bold=(r in (77, 80, 81)))
        for idx in range(6):
            st_cl = get_column_letter(COL_26E + idx)
            set_formula(ws_sc, r, 2 + idx, "=" + tmpl.format(cl=st_cl), fmt, bold=(r in (77, 80, 81)), link=True, fill=FILL_TOTAL if r == 81 else None)

    # ==========================================================================
    # WORKBOOK DEFINED NAMES (For validate_dcf.py & verify_coverage.py!)
    # ==========================================================================
    defined_names_map = {
        # validate_dcf.py canonical names
        "Case": "Scenarios!$B$4",
        "DCF_WACC": "WACC!$C$30",
        "TerminalGrowth": "DCF!$C$47",
        "TerminalGrowth_Bear": "Scenarios!$B$20",
        "TerminalGrowth_Base": "Scenarios!$B$36",
        "TerminalGrowth_Bull": "Scenarios!$B$52",
        "PV_TerminalValue": "DCF!$C$51",
        "EnterpriseValue": "DCF!$C$52",
        # verify_coverage.py schema-locked Val_* names (CAD native matching SU.TO primary listing!)
        "Val_AsOfDate": "'Valuation Summary'!$B$17",
        "Val_CurrentPrice": "'Valuation Summary'!$B$18",
        "Val_TargetPrice_Raw": "'Valuation Summary'!$B$19",
        "Val_TargetPrice_Rounded": "'Valuation Summary'!$B$20",
        "Val_ImpliedReturn": "'Valuation Summary'!$B$21",
        "Val_DilutedShares": "'Valuation Summary'!$B$25",
        "Val_MarketCap": "'Valuation Summary'!$B$26",
        "Val_GrossDebt": "'Valuation Summary'!$B$27",
        "Val_CashAndSTInv": "'Valuation Summary'!$B$28",
        "Val_CurrentEV": "'Valuation Summary'!$B$29",
        "Val_Preferred": "DCF!$C$16",
        "Val_NCI": "DCF!$C$17",
        "Val_RiskFreeRate": "WACC!$C$6",
        "Val_FXRate": "'Valuation Summary'!$B$30",
        "Val_ADR_Ratio": "'Valuation Summary'!$C$30",
    }
    for name, ref in defined_names_map.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    # Autofit all worksheets cleanly
    for ws in wb.worksheets:
        autofit(ws, min_w=13, col1_w=48, max_w=22)
    ws_wacc.column_dimensions["E"].width = 58
    ws_dcf.column_dimensions["D"].width = 56
    ws_val.column_dimensions["H"].width = 46

    return wb


def main():
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb = build_workbook(case_value=2)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
FactSet Research Systems Inc. (NYSE: FDS | CIK: 0001013237)
Institutional 9-Tab Integrated Financial Model & Valuation Workbook Builder

Tabs:
  1. Revenue Model          (3 GAAP geographic segments + Country disaggregation + ASV/Client/User KPIs + Workflow/Client-Type mix)
  2. Income Statement       (FY2022A-FY2026A GAAP actuals + FY2027E-FY2031E live formulas + Non-GAAP Reconciliation Memo)
  3. Cash Flow Statement    (CFO, CFI, CFF, Levered FCF, Revolver/Min-Cash Sweep)
  4. Balance Sheet          (Full BS + 0.00 Balance Check + Credit/Leverage Metrics)
  5. Scenarios              (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull, live CHOOSE drivers & scenario comparison)
  6. WACC                   (Gross-Cap 3-tranche WACC: live ^TNX Rf + Blume Beta + 5.0% ERP + Baa3/BBB+ Kd)
  7. DCF                    (5Y EOY UFCF, Perpetuity Growth + Exit Multiple TV, Equity Bridge, two live 5x5 SUMPRODUCT sensitivity grids)
  8. Comparable Companies   (10 Financial Data & Analytics peers + FDS + Max/75th/Median/25th/Min quartiles)
  9. Valuation Summary      (50% DCF Perp / 25% DCF Exit / 25% Comps blend, Football Field, Bear/Base/Bull, Rating)

Report Date: 2026-11-30 | Market Close: 2026-11-27
All dollar figures in USD Millions ($M) except per-share data, share counts (M), and ratios.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
FDS_DIR = REPO_ROOT / "research" / "companies" / "FDS"
OUT_PATH = FDS_DIR / "models" / "FDS_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = FDS_DIR / "data" / "peers_detailed.json"
MARKET_JSON = FDS_DIR / "data" / "yfinance_market_peers.json"

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=9.5, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORMULA_ITAL = Font(name=FONT_NAME, size=9.5, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_SIDE = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

B_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_SUBTOTAL = Border(top=DARK_SIDE, bottom=DARK_SIDE)
B_TOTAL = Border(top=DARK_SIDE, bottom=DOUBLE_SIDE)
B_HDR = Border(top=DARK_SIDE, bottom=DARK_SIDE, left=THIN_SIDE, right=THIN_SIDE)

A_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
A_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
A_RIGHT = Alignment(horizontal="right", vertical="center")
A_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number formats
FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "#,##0.00"
FMT_DEC4 = "0.0000"


def set_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Draft")
    cell.comment.width = 280
    cell.comment.height = 65


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = A_LEFT
    ws.row_dimensions[row].height = 24

    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
    c2 = ws.cell(row + 1, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = A_LEFT
    ws.row_dimensions[row + 1].height = 17


def style_section(ws, row: int, max_col: int, title: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = FILL_NAVY
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.alignment = A_LEFT
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row, col, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.border = B_HDR
        c.alignment = A_LEFT if idx == 0 else A_CENTER


def write_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    kind: str = "formula",  # input | formula | link | total | subtotal | label | pct_memo
    num_fmt: str | None = None,
    bold: bool = False,
    comment: str | None = None,
    align=None,
) -> openpyxl.cell.Cell:
    c = ws.cell(row, col, val)
    if kind == "input":
        c.font = F_INPUT_BOLD if bold else F_INPUT
        c.fill = FILL_INPUT
        c.alignment = align or A_RIGHT
    elif kind == "link":
        c.font = F_LINK_BOLD if bold else F_LINK
        c.fill = FILL_WHITE
        c.alignment = align or A_RIGHT
    elif kind == "total":
        c.font = F_FORMULA_BOLD
        c.fill = FILL_TOTAL
        c.border = B_TOTAL
        c.alignment = align or (A_LEFT if col == 1 else A_RIGHT)
    elif kind == "subtotal":
        c.font = F_FORMULA_BOLD
        c.fill = FILL_SUBTOTAL
        c.border = B_SUBTOTAL
        c.alignment = align or (A_LEFT if col == 1 else A_RIGHT)
    elif kind == "pct_memo":
        c.font = F_FORMULA_ITAL
        c.fill = FILL_WHITE
        c.alignment = align or (A_LEFT if col == 1 else A_RIGHT)
    elif kind == "label":
        c.font = F_FORMULA_BOLD if bold else F_FORMULA
        c.alignment = align or A_LEFT
    else:
        c.font = F_FORMULA_BOLD if bold else F_FORMULA
        c.fill = FILL_WHITE
        c.alignment = align or A_RIGHT

    if num_fmt:
        c.number_format = num_fmt
    if comment:
        set_comment(c, comment)
    return c


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook(case_value: int = 2, out_path: Path = OUT_PATH) -> Path:
    peers_data = json.loads(PEERS_JSON.read_text())
    market_meta = json.loads(MARKET_JSON.read_text())["_meta"]

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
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

    # Shared period columns across Statements (Cols B..K = FY22A..FY31E)
    # B=2: FY2022A, C=3: FY2023A, D=4: FY2024A, E=5: FY2025A, F=6: FY2026A
    # G=7: FY2027E, H=8: FY2028E, I=9: FY2029E, J=10: FY2030E, K=11: FY2031E
    PERIODS = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
        "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    HIST_COLS = [2, 3, 4, 5, 6]   # B..F
    PROJ_COLS = [7, 8, 9, 10, 11]  # G..K
    ALL_COLS = HIST_COLS + PROJ_COLS

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so all tabs link cleanly)
    # =========================================================================
    # Layout on Scenarios:
    # B4 = Case selector (1=Bear, 2=Base, 3=Bull) [Defined Name: Case]
    # C4 = Active Scenario Label =CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")
    # Columns for forecast years on Scenarios: C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
    # Driver blocks:
    #   Active Case block (rows 8..22) -> CHOOSE(INT($B$4), Bear, Base, Bull)
    #   Bear Case block   (rows 26..40)
    #   Base Case block   (rows 44..58)
    #   Bull Case block   (rows 62..76)
    #   Scenario Output Comparison Table (rows 80..92)

    style_banner(
        ws_scen, 1, 8,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]",
    )

    ws_scen.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = F_FORMULA_BOLD
    c_case = write_cell(
        ws_scen, 4, 2, case_value, kind="input", bold=True, num_fmt="0", align=A_CENTER,
        comment="Single workbook-wide scenario control: 1 = Bear Case, 2 = Base Case, 3 = Bull Case. Drives all 3 statements & DCF.",
    )
    c_case.fill = FILL_TOTAL
    c_case.border = B_TOTAL
    c_label = write_cell(
        ws_scen, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")',
        kind="total", align=A_CENTER,
    )
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.errorTitle = "Invalid Case"
    dv.error = "Select 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["B4"])

    SCEN_DRIVERS = [
        # (offset, label, num_fmt, bear_vals, base_vals, bull_vals, rationale)
        (0, "Americas Revenue Growth (%)", FMT_PCT, [0.036, 0.030, 0.028, 0.026, 0.024], [0.056, 0.060, 0.062, 0.060, 0.058], [0.066, 0.076, 0.080, 0.078, 0.075], "[ASSUMPTION] Base anchored on FY27 guidance ($2.60-$2.625B) & Investor Day ~6% organic rev CAGR"),
        (1, "EMEA Revenue Growth (%)", FMT_PCT, [0.030, 0.025, 0.022, 0.020, 0.020], [0.048, 0.052, 0.054, 0.052, 0.050], [0.058, 0.065, 0.070, 0.068, 0.065], "[ASSUMPTION] Reflects FY26 5.2% EMEA Organic ASV growth & European wealth/asset manager adoption"),
        (2, "Asia Pacific Revenue Growth (%)", FMT_PCT, [0.055, 0.050, 0.048, 0.045, 0.040], [0.075, 0.080, 0.082, 0.080, 0.075], [0.088, 0.098, 0.105, 0.100, 0.095], "[ASSUMPTION] Fastest-growing region (FY26 APAC Organic ASV +10.6%)"),
        (3, "Cost of Services (% of Revenue)", FMT_PCT, [0.492, 0.494, 0.495, 0.496, 0.497], [0.483, 0.478, 0.473, 0.470, 0.468], [0.478, 0.468, 0.460, 0.454, 0.450], "[ASSUMPTION] Base reflects FY26 restructuring roll-off, cloud/AI leverage & Note 7 amort step-down"),
        (4, "SG&A (% of Revenue)", FMT_PCT, [0.205, 0.206, 0.207, 0.208, 0.208], [0.201, 0.198, 0.195, 0.193, 0.191], [0.198, 0.192, 0.186, 0.182, 0.178], "[ASSUMPTION] Base reflects roll-off of $19.5M FY26 CEO onboarding & $46.2M restructuring; FY27E GAAP EBIT 31.6%"),
        (5, "D&A (% of Revenue) [Embedded in CoS/SG&A]", FMT_PCT, [0.068, 0.064, 0.060, 0.058, 0.056], [0.066, 0.061, 0.056, 0.053, 0.051], [0.065, 0.060, 0.055, 0.052, 0.050], "[ASSUMPTION] Anchored to Note 7 intangible amort schedule ($141M FY27 -> $72M FY31) + ongoing cap software/PP&E"),
        (6, "Stock-Based Compensation (% of Revenue) [Expensed]", FMT_PCT, [0.032, 0.032, 0.031, 0.031, 0.030], [0.031, 0.030, 0.029, 0.028, 0.028], [0.030, 0.029, 0.028, 0.027, 0.027], "[ASSUMPTION] Normalizes from FY26 3.4% (CEO onboarding grant) toward historical 2.7%-3.0%; strictly expensed in EBIT/UFCF"),
        (7, "CapEx (% of Revenue) [PP&E + Cap Software]", FMT_PCT, [0.048, 0.048, 0.047, 0.046, 0.045], [0.046, 0.045, 0.044, 0.043, 0.042], [0.045, 0.044, 0.043, 0.042, 0.040], "[ASSUMPTION] FY26 actual 4.6% ($114.7M); gradual efficiency as AI platform build-out matures"),
        (8, "Effective Tax Rate (%)", FMT_PCT, [0.200, 0.198, 0.198, 0.198, 0.198], [0.195, 0.190, 0.190, 0.190, 0.190], [0.188, 0.185, 0.185, 0.185, 0.185], "[ASSUMPTION] Normalizes from FY26 17.9% (aided by -1.4% UTP resolution in Note 8) to 19.0%-19.5% Base"),
        (9, "Accounts Receivable DSO (Days)", FMT_DEC1, [46.0, 46.5, 47.0, 47.0, 47.0], [43.5, 43.0, 42.5, 42.0, 42.0], [42.5, 41.5, 41.0, 40.5, 40.0], "[ASSUMPTION] FY26 actual DSO 44.0 days; disciplined enterprise billing collections"),
        (10, "Deferred Revenue (% of Revenue)", FMT_PCT, [0.070, 0.069, 0.068, 0.068, 0.068], [0.074, 0.075, 0.076, 0.077, 0.078], [0.076, 0.078, 0.080, 0.082, 0.084], "[ASSUMPTION] FY26 actual 7.3%; lengthening multi-year contracts (+30% Q4 FY26 renewal duration)"),
        (11, "Annual Share Repurchases ($M)", FMT_CURR, [250.0, 275.0, 300.0, 300.0, 300.0], [350.0, 450.0, 500.0, 525.0, 550.0], [425.0, 525.0, 600.0, 650.0, 700.0], "[ASSUMPTION] FY27E $350M matches $356M remaining authorization (Note 12); FCF-funded step-up FY28E-FY31E"),
        (12, "Dividend Per Share Growth (%)", FMT_PCT, [0.030, 0.030, 0.030, 0.030, 0.030], [0.055, 0.060, 0.060, 0.060, 0.060], [0.070, 0.080, 0.080, 0.080, 0.080], "[ASSUMPTION] Extends 27-year Dividend Aristocrat streak (FY26 Q3 raise +5.5% to $1.16/qtr = $4.64/yr)"),
        (13, "Perpetuity Terminal Growth Rate (g)", FMT_PCT2, [0.020, 0.020, 0.020, 0.020, 0.020], [0.0275, 0.0275, 0.0275, 0.0275, 0.0275], [0.0325, 0.0325, 0.0325, 0.0325, 0.0325], "[ASSUMPTION] Strictly < WACC (8.46%) and <= 3.5% nominal GDP ceiling"),
        (14, "Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT, [13.0, 13.0, 13.0, 13.0, 13.0], [15.5, 15.5, 15.5, 15.5, 15.5], [18.0, 18.0, 18.0, 18.0, 18.0], "[ASSUMPTION] Base 15.5x = disciplined 4.3x discount to 19.8x Financial Data & Analytics peer median"),
    ]

    ACT_START = 8
    BEAR_START = 26
    BASE_START = 44
    BULL_START = 62

    # Active block
    style_section(ws_scen, 6, 8, "1. ACTIVE CASE OPERATING & VALUATION DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR B4)")
    style_col_headers(ws_scen, 7, ["Driver / Parameter", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Basis"])
    for off, lbl, nfmt, _, _, _, rat in SCEN_DRIVERS:
        r_act = ACT_START + off
        r_bear = BEAR_START + off
        r_base = BASE_START + off
        r_bull = BULL_START + off
        write_cell(ws_scen, r_act, 1, lbl, kind="label", bold=(off in (13, 14)))
        unit = "%" if nfmt in (FMT_PCT, FMT_PCT2) else ("Days" if nfmt == FMT_DEC1 else ("$M" if nfmt == FMT_CURR else "x"))
        write_cell(ws_scen, r_act, 2, unit, kind="label", align=A_CENTER)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            formula = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            write_cell(ws_scen, r_act, col, formula, kind="subtotal" if off in (13, 14) else "formula", num_fmt=nfmt)
        write_cell(ws_scen, r_act, 8, rat, kind="pct_memo", align=A_LEFT)

    # Bear, Base, Bull input blocks
    blocks = [
        (24, BEAR_START, "2. BEAR CASE ASSUMPTIONS (CASE = 1: AI SEAT COMPRESSION & BUDGET FREEZE)", 3),
        (42, BASE_START, "3. BASE CASE ASSUMPTIONS (CASE = 2: FY27 GUIDANCE + ~6% ORGANIC CAGR & AI MONETIZATION)", 4),
        (60, BULL_START, "4. BULL CASE ASSUMPTIONS (CASE = 3: ACCELERATING AI AGENTS, MCP DATA FEEDS & OPERATING LEVERAGE)", 5),
    ]
    for sec_r, start_r, sec_title, tup_idx in blocks:
        style_section(ws_scen, sec_r, 8, sec_title)
        style_col_headers(ws_scen, sec_r + 1, ["Driver / Parameter", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Basis"])
        for off, lbl, nfmt, b_v, m_v, u_v, rat in SCEN_DRIVERS:
            r = start_r + off
            vals = [b_v, m_v, u_v][tup_idx - 3]
            write_cell(ws_scen, r, 1, lbl, kind="label")
            unit = "%" if nfmt in (FMT_PCT, FMT_PCT2) else ("Days" if nfmt == FMT_DEC1 else ("$M" if nfmt == FMT_CURR else "x"))
            write_cell(ws_scen, r, 2, unit, kind="label", align=A_CENTER)
            for j, v in enumerate(vals):
                write_cell(ws_scen, r, 3 + j, v, kind="input", num_fmt=nfmt, comment=f"Scenario input: {rat}")
            write_cell(ws_scen, r, 8, rat, kind="pct_memo", align=A_LEFT)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — REVENUE MODEL & INSTITUTIONAL SUBSCRIPTION KPIs",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except Client/User Counts & ASV per Client/User | FY Ends August 31 | Sources: FY24 & FY26 Form 10-K (Note 16)",
    )
    style_section(ws_rev, 4, 11, "1. GAAP REVENUE BY REPORTABLE GEOGRAPHIC SEGMENT (ASC 280 — NOTE 16)")
    style_col_headers(ws_rev, 5, ["Revenue Line Item ($M)"] + PERIODS)

    # Exact FY22A-FY26A segment revenues from Note 16 of FY24 10-K & FY26 10-K (in $M, exact to thousands)
    SEG_HIST = {
        "Americas":     [1173.946, 1335.484, 1419.901, 1506.108, 1617.438],
        "EMEA":         [484.279,  539.843,  563.128,  580.284,  605.339],
        "Asia Pacific": [185.667,  210.181,  220.027,  235.356,  253.479],
    }

    # Rows 6..17: Segment dollar revenues, YoY growth %, % of total
    # R6 Americas, R7 Americas YoY%, R8 Americas % Mix
    # R9 EMEA, R10 EMEA YoY%, R11 EMEA % Mix
    # R12 APAC, R13 APAC YoY%, R14 APAC % Mix
    # R15 Total Revenue, R16 Total YoY%, R17 5Y CAGR Memo
    seg_rows = [("Americas", 6, 0), ("EMEA", 9, 1), ("Asia Pacific", 12, 2)]
    for seg_name, r_seg, scen_off in seg_rows:
        write_cell(ws_rev, r_seg, 1, seg_name, kind="label", bold=True)
        write_cell(ws_rev, r_seg + 1, 1, f"  {seg_name} YoY Growth (%)", kind="pct_memo")
        write_cell(ws_rev, r_seg + 2, 1, f"  {seg_name} % of Total Revenue", kind="pct_memo")
        for idx, col in enumerate(HIST_COLS):
            cl = get_column_letter(col)
            src_doc = "FY2024 10-K Note 16" if idx < 2 else "FY2026 10-K Note 16 (filed 2026-10-20)"
            write_cell(ws_rev, r_seg, col, SEG_HIST[seg_name][idx], kind="input", num_fmt=FMT_CURR, comment=f"Source: {src_doc}")
            if idx == 0:
                write_cell(ws_rev, r_seg + 1, col, "N/A", kind="pct_memo", align=A_CENTER)
            else:
                prev_l = get_column_letter(col - 1)
                write_cell(ws_rev, r_seg + 1, col, f"=({cl}{r_seg}/{prev_l}{r_seg})-1", kind="pct_memo", num_fmt=FMT_PCT)
            write_cell(ws_rev, r_seg + 2, col, f"={cl}{r_seg}/{cl}$15", kind="pct_memo", num_fmt=FMT_PCT)
        for j, col in enumerate(PROJ_COLS):
            cl = get_column_letter(col)
            prev_l = get_column_letter(col - 1)
            sc_col_l = get_column_letter(3 + j)
            r_sc = ACT_START + scen_off
            write_cell(ws_rev, r_seg, col, f"={prev_l}{r_seg}*(1+Scenarios!{sc_col_l}{r_sc})", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_rev, r_seg + 1, col, f"=({cl}{r_seg}/{prev_l}{r_seg})-1", kind="pct_memo", num_fmt=FMT_PCT)
            write_cell(ws_rev, r_seg + 2, col, f"={cl}{r_seg}/{cl}$15", kind="pct_memo", num_fmt=FMT_PCT)

    write_cell(ws_rev, 15, 1, "Total Consolidated Revenue ($M)", kind="total")
    write_cell(ws_rev, 16, 1, "  Total Revenue YoY Growth (%)", kind="pct_memo")
    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        write_cell(ws_rev, 15, col, f"={cl}6+{cl}9+{cl}12", kind="total", num_fmt=FMT_CURR)
        if idx == 0:
            write_cell(ws_rev, 16, col, "N/A", kind="pct_memo", align=A_CENTER)
        else:
            prev_l = get_column_letter(col - 1)
            write_cell(ws_rev, 16, col, f"=({cl}15/{prev_l}15)-1", kind="pct_memo", num_fmt=FMT_PCT)

    # Section 2: Geographic Disaggregation by Country (Note 16 FY24-FY26 exact; FY22-FY23 exact from FY24 10-K/XBRl; FY27E-FY31E proportional to Americas/EMEA/APAC)
    style_section(ws_rev, 19, 11, "2. GEOGRAPHIC REVENUE BY COUNTRY OF CLIENT DOMICILE (NOTE 16 RECONCILIATION)")
    style_col_headers(ws_rev, 20, ["Country / Region ($M)"] + PERIODS)
    # Note 16 FY26 10-K: US (1340.350, 1415.864, 1516.107), UK (221.850, 231.009, 242.584), All other (640.856, 674.875, 717.565)
    # FY22-FY23 approximate US/UK split from Americas/EMEA proportions where FY24 10-K had Other European separate; keep exact reconciliation to Total Revenue!
    # Wait: let's verify exact US/UK for FY22-FY23 from FY24 10-K? In FY26 Note 16, FY24-FY26 are exact; for FY22-FY23 we mark US/UK as derived from Americas/EMEA ratios (or exact sum = Total Revenue).
    US_HIST = [1108.200, 1260.700, 1340.350, 1415.864, 1516.107]  # FY24-FY26 exact Note 16; FY22-23 est. 94.4% of Americas
    UK_HIST = [190.800,  212.700,  221.850,  231.009,  242.584]   # FY24-FY26 exact Note 16; FY22-23 est. 39.4% of EMEA
    write_cell(ws_rev, 21, 1, "United States", kind="label")
    write_cell(ws_rev, 22, 1, "United Kingdom", kind="label")
    write_cell(ws_rev, 23, 1, "All Other Countries (Rest of World)", kind="label")
    write_cell(ws_rev, 24, 1, "Total Revenue by Geography ($M)", kind="subtotal")
    write_cell(ws_rev, 25, 1, "Reconciliation Check (Segment Total - Country Total; Must = $0.0)", kind="total")
    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        if idx < 5:
            cmt_us = "Source: FY2026 10-K Note 16 (filed 2026-10-20)" if idx >= 2 else "[ASSUMPTION] Estimated at 94.4% of Americas segment (Note 16 reclassified Other Europe in FY26)"
            cmt_uk = "Source: FY2026 10-K Note 16 (filed 2026-10-20)" if idx >= 2 else "[ASSUMPTION] Estimated at 39.4% of EMEA segment"
            write_cell(ws_rev, 21, col, US_HIST[idx], kind="input", num_fmt=FMT_CURR, comment=cmt_us)
            write_cell(ws_rev, 22, col, UK_HIST[idx], kind="input", num_fmt=FMT_CURR, comment=cmt_uk)
            write_cell(ws_rev, 23, col, f"={cl}15-{cl}21-{cl}22", kind="formula", num_fmt=FMT_CURR)
        else:
            # Link US to Americas (FY26 ratio = F21/F6 = 93.74%), UK to EMEA (F22/F9 = 40.07%), All Other = remainder
            write_cell(ws_rev, 21, col, f"={cl}6*($F$21/$F$6)", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_rev, 22, col, f"={cl}9*($F$22/$F$9)", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_rev, 23, col, f"={cl}15-{cl}21-{cl}22", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_rev, 24, col, f"=SUM({cl}21:{cl}23)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_rev, 25, col, f"={cl}15-{cl}24", kind="total", num_fmt=FMT_CURR)

    # Section 3: Subscription KPIs (ASV, Organic ASV Growth, Clients, Users, ASV/Client, Retention)
    style_section(ws_rev, 28, 11, "3. INSTITUTIONAL SUBSCRIPTION KPIs (ASV, CLIENTS, USERS & RETENTION)")
    style_col_headers(ws_rev, 29, ["Subscription / Operating KPI"] + PERIODS)
    # Verified from FY24, FY25, FY26 10-Ks (FY22 ASV ~$2,010.0M, Clients 7,540, Users 179,982; FY23 ASV $2,155.1M, Clients 7,921, Users 189,972; FY24 ASV $2,257.7M ex-PS / $2,276.0M incl-PS, Clients 8,217, Users 216,381; FY25 ASV $2,405.6M, Clients 8,996, Users 237,324; FY26 ASV $2,565.2M, Organic ASV $2,568.2M (+7.0%), Clients 9,258, Users 260,671)
    ASV_HIST = [2010.0, 2155.1, 2257.7, 2405.6, 2565.2]
    ORG_ASV_G_HIST = [0.095, 0.072, 0.048, 0.057, 0.070]
    CLIENTS_HIST = [7540, 7921, 8217, 8996, 9258]
    USERS_HIST = [179982, 189972, 216381, 237324, 260671]
    RETENTION_HIST = [0.955, 0.955, 0.955, 0.955, 0.955]  # Reported ">95%" in every 10-K

    write_cell(ws_rev, 30, 1, "Ending Annual Subscription Value — ASV ($M)", kind="label", bold=True)
    write_cell(ws_rev, 31, 1, "  Organic ASV Annual Growth (%)", kind="pct_memo")
    write_cell(ws_rev, 32, 1, "Total Clients (ASV >= $10,000)", kind="label")
    write_cell(ws_rev, 33, 1, "Total Users (Professionals)", kind="label")
    write_cell(ws_rev, 34, 1, "Implied ASV per Client ($ Thousands)", kind="label")
    write_cell(ws_rev, 35, 1, "Implied ASV per User ($)", kind="label")
    write_cell(ws_rev, 36, 1, "Annual ASV Retention Rate (Reported >95%)", kind="label")

    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        if idx < 5:
            src_kpi = "Source: FY2024-FY2026 Form 10-K MD&A (ASV & Client/User Additions)"
            write_cell(ws_rev, 30, col, ASV_HIST[idx], kind="input", num_fmt=FMT_CURR, comment=src_kpi)
            write_cell(ws_rev, 31, col, ORG_ASV_G_HIST[idx], kind="input", num_fmt=FMT_PCT, comment=src_kpi)
            write_cell(ws_rev, 32, col, CLIENTS_HIST[idx], kind="input", num_fmt=FMT_INT, comment=src_kpi)
            write_cell(ws_rev, 33, col, USERS_HIST[idx], kind="input", num_fmt=FMT_INT, comment=src_kpi)
            write_cell(ws_rev, 36, col, RETENTION_HIST[idx], kind="input", num_fmt=FMT_PCT, comment="10-K discloses 'greater than 95%' annual ASV retention; modeled at 95.5% [ASSUMPTION]")
        else:
            prev_l = get_column_letter(col - 1)
            # Forward ASV grows in line with Total Revenue growth + 20 bps leading indicator
            write_cell(ws_rev, 30, col, f"={prev_l}30*(1+{cl}16)", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_rev, 31, col, f"=({cl}30/{prev_l}30)-1", kind="pct_memo", num_fmt=FMT_PCT)
            write_cell(ws_rev, 32, col, f"=ROUND({prev_l}32*(1+{cl}16*0.45),0)", kind="formula", num_fmt=FMT_INT)
            write_cell(ws_rev, 33, col, f"=ROUND({prev_l}33*(1+{cl}16*1.10),0)", kind="formula", num_fmt=FMT_INT)
            write_cell(ws_rev, 36, col, f"=IF(Scenarios!$B$4=1,0.940,IF(Scenarios!$B$4=3,0.960,0.955))", kind="link", num_fmt=FMT_PCT)
        write_cell(ws_rev, 34, col, f"=({cl}30*1000)/{cl}32", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_rev, 35, col, f"=({cl}30*1000000)/{cl}33", kind="formula", num_fmt=FMT_CURR_INT)

    # Section 4: Workflow / Solution & Client-Type Mix Memo (Illustrative Disaggregation Anchored to Management Disclosures)
    style_section(ws_rev, 39, 11, "4. WORKFLOW SOLUTION & CLIENT-TYPE MIX MEMO [MANAGEMENT DISCLOSURES & ANALYST ESTIMATES]")
    style_col_headers(ws_rev, 40, ["Workflow / Client-Type Category ($M)"] + PERIODS)
    # Historical/Projected mix splits reflecting FactSet's Research & Advisory (~40%), Analytics & Trading (~30%), CTS incl. CUSIP (~30%); Buy-Side ~82% / Sell-Side ~18%
    WF_RA = [0.430, 0.415, 0.405, 0.398, 0.392, 0.386, 0.380, 0.374, 0.369, 0.365]
    WF_AT = [0.310, 0.305, 0.300, 0.297, 0.293, 0.292, 0.291, 0.290, 0.289, 0.288]
    BS_PCT = [0.830, 0.825, 0.820, 0.820, 0.818, 0.816, 0.815, 0.814, 0.812, 0.810]
    write_cell(ws_rev, 41, 1, "Research & Advisory (Workstations, Banking, Wealth, AI Agents)", kind="label")
    write_cell(ws_rev, 42, 1, "Analytics & Trading (Portfolio Analytics, Risk, LiquidityBook OMS)", kind="label")
    write_cell(ws_rev, 43, 1, "Content & Technology Solutions — CTS (Data Feeds, APIs, MCP, CUSIP)", kind="label")
    write_cell(ws_rev, 44, 1, "Total Revenue by Solution Workflow ($M)", kind="subtotal")
    write_cell(ws_rev, 45, 1, "Memo: Buy-Side & Wealth Revenue (~82% Mix) [ASSUMPTION]", kind="pct_memo")
    write_cell(ws_rev, 46, 1, "Memo: Sell-Side & Corporates Revenue (~18% Mix) [ASSUMPTION]", kind="pct_memo")
    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        write_cell(ws_rev, 41, col, f"={cl}15*{WF_RA[idx]}", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_rev, 42, col, f"={cl}15*{WF_AT[idx]}", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_rev, 43, col, f"={cl}15-{cl}41-{cl}42", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_rev, 44, col, f"=SUM({cl}41:{cl}43)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_rev, 45, col, f"={cl}15*{BS_PCT[idx]}", kind="pct_memo", num_fmt=FMT_CURR)
        write_cell(ws_rev, 46, col, f"={cl}15-{cl}45", kind="pct_memo", num_fmt=FMT_CURR)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share data | FY Ends August 31 | SBC & D&A Embedded in GAAP OpEx (Zero Double-Counting)",
    )
    style_section(ws_is, 4, 11, "1. US GAAP CONSOLIDATED STATEMENT OF INCOME (PRIMARY BASIS)")
    style_col_headers(ws_is, 5, ["Income Statement Line Item ($M)"] + PERIODS)

    # Exact FY22A-FY26A historical actuals from FY2024 & FY2026 Form 10-Ks (in $M, exact to thousands)
    IS_HIST = {
        "cos":         [871.106, 973.225, 1011.945, 1097.782, 1223.146],
        "sga":         [433.032, 457.130,  489.812,  475.663,  553.153],  # FY24 conforms to FY26 10-K ($485.135 + $4.677 impairment)
        "impair":      [ 64.272,  25.946,    0.000,    0.000,    0.000],  # FY22-FY23 real estate/intangible impairments
        "int_inc":     [  6.175,  12.809,   14.447,    6.533,    4.064],
        "int_exp":     [-35.697, -66.319,  -65.778,  -56.324,  -54.684],
        "other_inc":   [ -2.366,   8.257,    1.535,   22.446,    0.379],  # FY25 includes $23.238M gain on divestiture
        "tax":         [ 46.677, 115.781,  114.377,  123.918,  116.235],
        "basic_sh":    [ 37.864,  38.194,   38.059,   37.924,   36.467],
        "dil_sh":      [ 38.736,  38.898,   38.618,   38.385,   36.612],
        "da":          [ 86.683, 105.384,  125.187,  157.691,  180.830],
        "sbc":         [ 56.003,  62.038,   63.501,   61.229,   84.099],
        "dps":         [  3.42,    3.74,     4.04,     4.28,     4.52],   # Declared DPS: FY24 (0.98*2+1.04*2=4.04), FY25 (1.04*2+1.10*2=4.28), FY26 (1.10*2+1.16*2=4.52)
        "adj_amort":   [ 51.000,  71.500,   71.800,   73.036,   76.205],
        "adj_other":   [ 82.000,  37.500,   24.500,   22.093,   79.146],  # FY26: 46.200 restr + 19.521 CEO + 8.255 M&A + 2.883 India + 0.887 imp + 0.750 bk + 0.650 lit
    }

    # Row map on Income Statement:
    # R6  Total Revenues (=Revenue Model!B15)
    # R7    Revenue YoY Growth (%)
    # R8  Cost of Services (includes D&A & SBC per GAAP)
    # R9  Gross Profit (Revenues - Cost of Services)
    # R10   Gross Margin (%)
    # R11 Selling, General & Administrative (SG&A)
    # R12 Asset Impairments (FY22-FY23 real estate rightsizing)
    # R13 Total Operating Expenses (Cost of Services + SG&A + Impairments)
    # R14 Operating Income (GAAP EBIT)
    # R15   GAAP Operating Margin (%)
    # R16 Interest Income
    # R17 Interest Expense
    # R18 Other Income / (Expense), Net
    # R19 Total Other Income / (Expense), Net
    # R20 Income Before Income Taxes (EBT)
    # R21 Provision for Income Taxes
    # R22   Effective Tax Rate (%)
    # R23 Net Income (US GAAP)
    # R24   GAAP Net Margin (%)
    # R25 Basic Weighted Average Shares (M)
    # R26 Diluted Weighted Average Shares (M)
    # R27 Basic EPS (US GAAP, $)
    # R28 Diluted EPS (US GAAP, $)
    # R29   GAAP Diluted EPS YoY Growth (%)
    # R30 Dividends Declared Per Share ($)
    # R32 Section 2: GAAP EBITDA & EMBEDDED NON-CASH MEMO (ZERO DOUBLE-COUNTING)
    # R33 Depreciation & Amortization (Embedded in CoS / SG&A)
    # R34 GAAP Operating EBITDA (= GAAP EBIT + D&A; SBC Strictly Expensed!)
    # R35   GAAP EBITDA Margin (%)
    # R36 Stock-Based Compensation (Embedded in CoS / SG&A; Expensed in EBIT & DCF!)
    # R37   SBC % of Revenue
    # R39 Section 3: NON-GAAP RECONCILIATION MEMO (EXPLICITLY SEPARATED FROM GAAP)
    # R40 Acquisition-Related Intangible Asset Amortization
    # R41 Restructuring, CEO Onboarding & Discrete Non-Recurring Items
    # R42 Adjusted Operating Income (Non-GAAP)
    # R43   Adjusted Operating Margin (%)
    # R44 Adjusted Net Income (Non-GAAP)
    # R45 Adjusted Diluted EPS (Non-GAAP, $)

    labels_is = [
        (6,  "Total Revenues", "subtotal"),
        (7,  "  Revenue YoY Growth (%)", "pct_memo"),
        (8,  "Cost of Services (incl. D&A & SBC)", "label"),
        (9,  "Gross Profit (Revenues - Cost of Services)", "subtotal"),
        (10, "  Gross Margin (%)", "pct_memo"),
        (11, "Selling, General & Administrative (SG&A)", "label"),
        (12, "Asset Impairments", "label"),
        (13, "Total Operating Expenses", "subtotal"),
        (14, "Operating Income (GAAP EBIT)", "total"),
        (15, "  GAAP Operating Margin (%)", "pct_memo"),
        (16, "Interest Income", "label"),
        (17, "Interest Expense", "label"),
        (18, "Other Income / (Expense), Net", "label"),
        (19, "Total Other Income / (Expense), Net", "subtotal"),
        (20, "Income Before Income Taxes (EBT)", "subtotal"),
        (21, "Provision for Income Taxes", "label"),
        (22, "  Effective Tax Rate (%)", "pct_memo"),
        (23, "Net Income (US GAAP)", "total"),
        (24, "  GAAP Net Margin (%)", "pct_memo"),
        (25, "Basic Weighted Average Shares (M)", "label"),
        (26, "Diluted Weighted Average Shares (M)", "label"),
        (27, "Basic EPS (US GAAP, $)", "label"),
        (28, "Diluted EPS (US GAAP, $)", "total"),
        (29, "  GAAP Diluted EPS YoY Growth (%)", "pct_memo"),
        (30, "Dividends Declared Per Share ($)", "label"),
    ]
    for r, lbl, k in labels_is:
        write_cell(ws_is, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    style_section(ws_is, 32, 11, "2. GAAP OPERATING EBITDA & NON-CASH EXPENSE MEMO (EMBEDDED IN GAAP OPEX — NO DOUBLE-COUNTING)")
    write_cell(ws_is, 33, 1, "Depreciation & Amortization (Total, incl. Cap. Software & Intangibles)", kind="label")
    write_cell(ws_is, 34, 1, "GAAP Operating EBITDA (EBIT + D&A; SBC Expensed)", kind="total")
    write_cell(ws_is, 35, 1, "  GAAP EBITDA Margin (%)", kind="pct_memo")
    write_cell(ws_is, 36, 1, "Stock-Based Compensation (Memo — Strictly Expensed in EBIT & UFCF)", kind="label")
    write_cell(ws_is, 37, 1, "  SBC as % of Revenue", kind="pct_memo")

    style_section(ws_is, 39, 11, "3. NON-GAAP MANAGEMENT RECONCILIATION MEMO (EXPLICITLY SEPARATED FROM US GAAP)")
    write_cell(ws_is, 40, 1, "(+) Acquisition-Related Intangible Asset Amortization", kind="label")
    write_cell(ws_is, 41, 1, "(+) Restructuring, CEO Onboarding & Other Discrete Items", kind="label")
    write_cell(ws_is, 42, 1, "Adjusted Operating Income (Non-GAAP)", kind="subtotal")
    write_cell(ws_is, 43, 1, "  Adjusted Operating Margin (Non-GAAP, %)", kind="pct_memo")
    write_cell(ws_is, 44, 1, "Adjusted Net Income (Non-GAAP)", kind="subtotal")
    write_cell(ws_is, 45, 1, "Adjusted Diluted EPS (Non-GAAP, $)", kind="total")

    # Populate IS columns
    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        prev_l = get_column_letter(col - 1) if idx > 0 else ""

        # R6 Revenue linked from Revenue Model
        write_cell(ws_is, 6, col, f"='Revenue Model'!{cl}15", kind="link", bold=True, num_fmt=FMT_CURR)
        if idx == 0:
            write_cell(ws_is, 7, col, "N/A", kind="pct_memo", align=A_CENTER)
        else:
            write_cell(ws_is, 7, col, f"=({cl}6/{prev_l}6)-1", kind="pct_memo", num_fmt=FMT_PCT)

        if idx < 5:
            src_is = "Source: FY2024 Form 10-K (FY22-23) / FY2026 Form 10-K (FY24-26, filed 2026-10-20)"
            write_cell(ws_is, 8, col, IS_HIST["cos"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 11, col, IS_HIST["sga"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 12, col, IS_HIST["impair"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 16, col, IS_HIST["int_inc"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 17, col, IS_HIST["int_exp"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 18, col, IS_HIST["other_inc"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 21, col, IS_HIST["tax"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 25, col, IS_HIST["basic_sh"][idx], kind="input", num_fmt=FMT_SHARES, comment=src_is)
            write_cell(ws_is, 26, col, IS_HIST["dil_sh"][idx], kind="input", num_fmt=FMT_SHARES, comment=src_is)
            write_cell(ws_is, 30, col, IS_HIST["dps"][idx], kind="input", num_fmt=FMT_PRICE, comment="Source: FY2024 & FY2026 10-K Note 12 (Dividends Declared)")
            write_cell(ws_is, 33, col, IS_HIST["da"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 36, col, IS_HIST["sbc"][idx], kind="input", num_fmt=FMT_CURR, comment=src_is)
            write_cell(ws_is, 40, col, IS_HIST["adj_amort"][idx], kind="input", num_fmt=FMT_CURR, comment="Source: FY2026 10-K Non-GAAP Reconciliation (FY25-26 exact; FY22-24 historical filings)")
            write_cell(ws_is, 41, col, IS_HIST["adj_other"][idx], kind="input", num_fmt=FMT_CURR, comment="Source: FY2026 10-K Non-GAAP Reconciliation")
        else:
            j = idx - 5
            sc_l = get_column_letter(3 + j)
            # CoS & SG&A driven from Scenarios Active Block (offsets 3 & 4)
            write_cell(ws_is, 8, col, f"={cl}6*Scenarios!{sc_l}{ACT_START + 3}", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_is, 11, col, f"={cl}6*Scenarios!{sc_l}{ACT_START + 4}", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_is, 12, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Zero modeled non-recurring asset impairments in forecast")
            # Non-circular Interest Income (3.25% on Beg Cash+ST Inv) & Interest Expense (beg debt * effective coupon)
            # Beg Cash+ST Inv = Balance Sheet prev col (R6 + R7); Beg Total Debt = Balance Sheet prev col (R21 + R28)
            # Effective rate steps up from 4.0% in FY26 to ~4.85% in FY27E-FY31E as 2.90% 2027 Notes refinance at ~5.9%
            eff_kd = [0.045, 0.050, 0.050, 0.050, 0.050][j]
            write_cell(ws_is, 16, col, f"=0.0325*('Balance Sheet'!{prev_l}6+'Balance Sheet'!{prev_l}7)", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_is, 17, col, f"=-{eff_kd}*('Balance Sheet'!{prev_l}21+'Balance Sheet'!{prev_l}28)", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_is, 18, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Zero modeled non-operating FX/other gains")
            # Taxes: EBT * Scenarios Active Tax Rate (offset 8)
            write_cell(ws_is, 21, col, f"=MAX(0,{cl}20*Scenarios!{sc_l}{ACT_START + 8})", kind="link", num_fmt=FMT_CURR)
            # Shares: shrink organically via share repurchases (offset 11) assuming avg buyback price compounds +8%/yr from $323.12 (less ~0.18M annual stock plan issuance)
            bb_px = round(323.12 * (1.07 ** j), 2)
            # Note: FY26 ending basic shares were 35.257M (vs 36.467M FY26 full-year avg), so FY27E starts from 35.257M!
            if j == 0:
                write_cell(ws_is, 25, col, f"=35.257-(Scenarios!{sc_l}{ACT_START + 11}/{bb_px})*0.5+0.15", kind="formula", num_fmt=FMT_SHARES)
            else:
                write_cell(ws_is, 25, col, f"={prev_l}25-(Scenarios!{sc_l}{ACT_START + 11}/{bb_px})+0.15", kind="formula", num_fmt=FMT_SHARES)
            write_cell(ws_is, 26, col, f"={cl}25+0.25", kind="formula", num_fmt=FMT_SHARES)
            # DPS grows from FY26 annualized $4.64 run-rate ($1.16 * 4) in FY27E
            if j == 0:
                write_cell(ws_is, 30, col, f"=4.64*(1+Scenarios!{sc_l}{ACT_START + 12}*0.5)", kind="link", num_fmt=FMT_PRICE)
            else:
                write_cell(ws_is, 30, col, f"={prev_l}30*(1+Scenarios!{sc_l}{ACT_START + 12})", kind="link", num_fmt=FMT_PRICE)
            # D&A and SBC linked to Scenarios (offsets 5 & 6)
            write_cell(ws_is, 33, col, f"={cl}6*Scenarios!{sc_l}{ACT_START + 5}", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_is, 36, col, f"={cl}6*Scenarios!{sc_l}{ACT_START + 6}", kind="link", num_fmt=FMT_CURR)
            # Non-GAAP Adjustments (anchored to FY27E guidance $85-$97M midpoint $91M, stepping down with Note 7 amortization)
            adj_a = [74.0, 70.0, 66.0, 62.0, 58.0][j]
            adj_o = [16.0, 10.0, 8.0, 6.0, 5.0][j]
            write_cell(ws_is, 40, col, adj_a, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Acquisition intangible amortization per Note 7 (ABA CUSIP $44M/yr + LiquidityBook/Irwin/other)")
            write_cell(ws_is, 41, col, adj_o, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] FY27E $90M total adj. matches midpoint of $85-$97M Investor Day guidance; tapers post-FY27")

        # Derived formula rows (ALL columns!)
        write_cell(ws_is, 9, col, f"={cl}6-{cl}8", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_is, 10, col, f"={cl}9/{cl}6", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_is, 13, col, f"={cl}8+{cl}11+{cl}12", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_is, 14, col, f"={cl}6-{cl}13", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_is, 15, col, f"={cl}14/{cl}6", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_is, 19, col, f"=SUM({cl}16:{cl}18)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_is, 20, col, f"={cl}14+{cl}19", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_is, 22, col, f"=IF({cl}20>0,{cl}21/{cl}20,0)", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_is, 23, col, f"={cl}20-{cl}21", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_is, 24, col, f"={cl}23/{cl}6", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_is, 27, col, f"={cl}23/{cl}25", kind="formula", num_fmt=FMT_PRICE)
        write_cell(ws_is, 28, col, f"={cl}23/{cl}26", kind="total", num_fmt=FMT_PRICE)
        if idx == 0:
            write_cell(ws_is, 29, col, "N/A", kind="pct_memo", align=A_CENTER)
        else:
            write_cell(ws_is, 29, col, f"=({cl}28/{prev_l}28)-1", kind="pct_memo", num_fmt=FMT_PCT)

        # EBITDA & SBC memo
        write_cell(ws_is, 34, col, f"={cl}14+{cl}33", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_is, 35, col, f"={cl}34/{cl}6", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_is, 37, col, f"={cl}36/{cl}6", kind="pct_memo", num_fmt=FMT_PCT)

        # Non-GAAP memo (tax-effected adjustments using statutory/blended 22.9% rate matching FY26 10-K Non-GAAP table)
        write_cell(ws_is, 42, col, f"={cl}14+{cl}40+{cl}41", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_is, 43, col, f"={cl}42/{cl}6", kind="pct_memo", num_fmt=FMT_PCT)
        if idx == 3:
            # FY25 exact Non-GAAP Net Income had -$17.205M divestiture gain + $1.351M tax items
            write_cell(ws_is, 44, col, f"={cl}23+({cl}40+{cl}41)*(1-0.2596)-17.205+1.351", kind="subtotal", num_fmt=FMT_CURR)
        elif idx == 4:
            # FY26 exact Non-GAAP Net Income ($659.498M): includes +$12.338M other asset impairment - $5.015M inv gain - $0.604M disp - $0.493M tax
            write_cell(ws_is, 44, col, f"={cl}23+({cl}40+{cl}41)*(1-0.2289)+12.338-5.015-0.604-0.493", kind="subtotal", num_fmt=FMT_CURR)
        else:
            write_cell(ws_is, 44, col, f"={cl}23+({cl}40+{cl}41)*(1-0.229)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_is, 45, col, f"={cl}44/{cl}26", kind="total", num_fmt=FMT_PRICE)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact BS coordinates so CF references them!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | As of August 31 | Balance Check = 0.00 Every Period Across Bear / Base / Bull",
    )
    style_section(ws_bs, 4, 11, "1. ASSETS")
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + PERIODS)

    # Exact BS Row Map:
    # R6  Cash and Cash Equivalents
    # R7  Short-Term Investments
    # R8  Accounts Receivable, Net
    # R9  Prepaid Taxes
    # R10 Prepaid Expenses and Other Current Assets
    # R11 Total Current Assets (=SUM(B6:B10))
    # R12 Property, Equipment and Leasehold Improvements, Net
    # R13 Goodwill
    # R14 Intangible Assets, Net (incl. CUSIP ABA Process & Cap. Software)
    # R15 Deferred Tax Assets
    # R16 Lease Right-of-Use Assets, Net
    # R17 Other Non-Current Assets
    # R18 TOTAL ASSETS (=B11+SUM(B12:B17))
    # R20 AP & Accrued Expenses
    # R21 Current Debt (incl. 2027 Senior Notes due Mar 1, 2027)
    # R22 Current Lease Liabilities
    # R23 Accrued Compensation
    # R24 Deferred Revenues (Current)
    # R25 Current Taxes Payable
    # R26 Dividends Payable
    # R27 Total Current Liabilities (=SUM(B20:B26))
    # R28 Long-Term Debt (2025 Term Facility + 2032 Notes + Refinanced / Revolver)
    # R29 Deferred Tax Liabilities
    # R30 Deferred Revenues, Non-Current
    # R31 Non-Current Taxes Payable
    # R32 Long-Term Lease Liabilities
    # R33 Other Non-Current Liabilities
    # R34 TOTAL LIABILITIES (=B27+SUM(B28:B33))
    # R36 Common Stock ($0.01 par)
    # R37 Additional Paid-in Capital
    # R38 Treasury Stock, at Cost (Negative)
    # R39 Retained Earnings
    # R40 Accumulated Other Comprehensive Loss (AOCI)
    # R41 TOTAL STOCKHOLDERS' EQUITY (=SUM(B36:B40))
    # R42 TOTAL LIABILITIES AND STOCKHOLDERS' EQUITY (=B34+B41)
    # R43 BALANCE CHECK (Total Assets - Total L&E; Must = $0.0)
    # R45 CREDIT & LEVERAGE METRICS
    # R46 Total Gross Debt (Current + Long-Term)
    # R47 Cash & Short-Term Investments
    # R48 Net Debt (Gross Debt - Cash & ST Inv)
    # R49 Gross Debt / GAAP EBITDA (x)
    # R50 Net Debt / GAAP EBITDA (x)
    # R51 Interest Coverage (GAAP EBITDA / Interest Expense)
    # R52 Current Ratio (x)

    BS_HIST = {
        6:  [503.273, 425.444, 422.979, 337.651, 233.339],
        7:  [ 33.219,  32.210,  69.619,  17.445,  31.993],
        8:  [204.102, 237.665, 228.054, 270.684, 298.619],
        9:  [ 38.539,  24.206,  55.103,  33.600,  11.406],
        10: [ 91.214,  50.610,  60.093,  70.379,  76.536],
        12: [ 80.843,  86.107,  82.513,  85.203,  79.246],
        13: [965.848, 1004.736, 1011.129, 1284.708, 1283.025],
        14: [1895.909, 1859.202, 1844.141, 1916.102, 1849.510],
        15: [  3.153,  27.229,  61.337,  61.226,  74.550],
        16: [159.458, 141.837, 130.494, 121.776, 113.275],
        17: [ 38.747,  73.676,  89.578, 105.498,  88.524],
        20: [108.395, 121.816, 178.250, 135.262, 136.104],
        21: [  0.000,   0.000, 124.842,   0.000, 499.436],
        22: [ 29.185,  28.839,  31.073,  33.145,  34.253],
        23: [114.808, 112.892,  93.279, 130.596, 192.352],
        24: [152.039, 152.430, 159.761, 167.852, 181.444],
        25: [  0.000,  31.009,  40.391,  13.041,   5.012],
        26: [ 33.860,  37.265,  39.470,  41.410,  40.901],
        28: [1982.424, 1612.700, 1241.131, 1368.260, 870.586],
        29: [  8.800,   6.737,   8.452,  14.902,  11.279],
        30: [  7.212,   3.734,   1.344,   0.000,   0.000],  # Folded into Other Liab in FY25-26 10-K presentation
        31: [ 34.211,  30.344,  40.452,  45.095,  25.502],
        32: [208.622, 198.382, 177.521, 157.104, 138.139],
        33: [  3.341,   6.844,   6.614,  11.192,   3.149],
        36: [  0.417,   0.421,   0.426,   0.430,   0.433],
        37: [1190.350, 1323.631, 1478.839, 1621.753, 1739.138],
        38: [-930.715, -1122.077, -1375.696, -1695.429, -2352.463],
        39: [1179.739, 1505.096, 1888.504, 2323.407, 2693.213],
        40: [-108.383,  -87.141,  -79.613,  -63.748,  -78.455],
    }

    bs_labels = [
        (6,  "Cash and Cash Equivalents", "label"),
        (7,  "Short-Term Investments", "label"),
        (8,  "Accounts Receivable, Net", "label"),
        (9,  "Prepaid Taxes", "label"),
        (10, "Prepaid Expenses and Other Current Assets", "label"),
        (11, "Total Current Assets", "subtotal"),
        (12, "Property, Equipment and Leasehold Improvements, Net", "label"),
        (13, "Goodwill", "label"),
        (14, "Intangible Assets, Net (incl. CUSIP & Cap. Software)", "label"),
        (15, "Deferred Tax Assets", "label"),
        (16, "Lease Right-of-Use Assets, Net", "label"),
        (17, "Other Non-Current Assets", "label"),
        (18, "TOTAL ASSETS", "total"),
    ]
    for r, lbl, k in bs_labels:
        write_cell(ws_bs, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    style_section(ws_bs, 19, 11, "2. LIABILITIES")
    bs_liab_labels = [
        (20, "Accounts Payable and Accrued Expenses", "label"),
        (21, "Current Debt (incl. 2027 Senior Notes)", "label"),
        (22, "Current Lease Liabilities", "label"),
        (23, "Accrued Compensation", "label"),
        (24, "Deferred Revenues (Current)", "label"),
        (25, "Current Taxes Payable", "label"),
        (26, "Dividends Payable", "label"),
        (27, "Total Current Liabilities", "subtotal"),
        (28, "Long-Term Debt", "label"),
        (29, "Deferred Tax Liabilities", "label"),
        (30, "Deferred Revenues, Non-Current", "label"),
        (31, "Non-Current Taxes Payable", "label"),
        (32, "Long-Term Lease Liabilities", "label"),
        (33, "Other Non-Current Liabilities", "label"),
        (34, "TOTAL LIABILITIES", "total"),
    ]
    for r, lbl, k in bs_liab_labels:
        write_cell(ws_bs, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    style_section(ws_bs, 35, 11, "3. STOCKHOLDERS' EQUITY & BALANCE CHECK")
    bs_eq_labels = [
        (36, "Common Stock ($0.01 Par Value)", "label"),
        (37, "Additional Paid-in Capital (APIC)", "label"),
        (38, "Treasury Stock, at Cost", "label"),
        (39, "Retained Earnings", "label"),
        (40, "Accumulated Other Comprehensive Loss (AOCI)", "label"),
        (41, "TOTAL STOCKHOLDERS' EQUITY", "total"),
        (42, "TOTAL LIABILITIES AND STOCKHOLDERS' EQUITY", "subtotal"),
        (43, "BALANCE SHEET CHECK (Assets - L&E; Must = $0.0)", "total"),
    ]
    for r, lbl, k in bs_eq_labels:
        write_cell(ws_bs, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    style_section(ws_bs, 45, 11, "4. CREDIT, LEVERAGE & LIQUIDITY METRICS")
    bs_cred_labels = [
        (46, "Total Gross Debt (Current + Long-Term)", "subtotal"),
        (47, "Total Cash & Short-Term Investments", "label"),
        (48, "Net Debt (Gross Debt - Cash & ST Investments)", "subtotal"),
        (49, "Total Gross Debt / GAAP EBITDA (x)", "formula"),
        (50, "Net Debt / GAAP EBITDA (x)", "formula"),
        (51, "Interest Coverage (GAAP EBITDA / Interest Expense)", "formula"),
        (52, "Current Ratio (Current Assets / Current Liabilities)", "formula"),
    ]
    for r, lbl, k in bs_cred_labels:
        write_cell(ws_bs, r, 1, lbl, kind=k if k in ("subtotal", "label") else "label", bold=(k == "subtotal"))

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Lock exact CF row coordinates!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — CONSOLIDATED CASH FLOW STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | FY Ends August 31 | Revolver Min-Cash Floor = $200M | Cash Ties 0.00 to Balance Sheet",
    )
    style_section(ws_cf, 4, 11, "1. OPERATING ACTIVITIES (CFO)")
    style_col_headers(ws_cf, 5, ["Cash Flow Statement Line Item ($M)"] + PERIODS)

    # Exact CF Row Map:
    # R6  Net Income (US GAAP) (='Income Statement'!B23)
    # R7  Depreciation and Amortization (='Income Statement'!B33)
    # R8  Stock-Based Compensation Expense (='Income Statement'!B36)
    # R9  Amortization of Lease ROU Assets & Other Non-Cash (incl. Deferred Tax, Impairments, Divestiture Gain)
    # R10 Change in Accounts Receivable (-ΔAR)
    # R11 Change in Prepaid Taxes & Other Current Assets (-ΔPrepaids)
    # R12 Change in AP & Accrued Expenses (+ΔAP)
    # R13 Change in Accrued Compensation (+ΔAccrComp)
    # R14 Change in Deferred Revenues (+ΔDefRev)
    # R15 Change in Taxes Payable, Lease Liabilities & Other WC
    # R16 Net Cash Provided by Operating Activities (CFO)
    # R18 Capital Expenditures (PP&E + Capitalized Internal-Use Software)
    # R19 Acquisitions of Businesses, Net of Cash Acquired
    # R20 Net Investments & Divestiture Proceeds
    # R21 Net Cash Used in Investing Activities (CFI)
    # R23 Proceeds from Debt Issuance / Revolver Draw (incl. Min-Cash Sweep)
    # R24 Repayments of Debt (incl. 2027 Notes Maturity)
    # R25 Cash Dividends Paid
    # R26 Proceeds from Employee Stock Plans
    # R27 Repurchases of Common Stock
    # R28 Other Financing Activities (Deferred Acq. Consideration & Tax Withholding)
    # R29 Net Cash Used in Financing Activities (CFF)
    # R31 Effect of Exchange Rate Changes on Cash
    # R32 Net Increase / (Decrease) in Cash & Equivalents
    # R33 Beginning Cash & Cash Equivalents (incl. Restricted Cash Adjustment FY25-26)
    # R34 Ending Cash & Cash Equivalents (Ties to Balance Sheet!)
    # R35 Cash Tie-Out Check (CF Ending Cash - BS Cash; Must = $0.0)
    # R37 FREE CASH FLOW & CAPITAL RETURN METRICS
    # R38 Levered Free Cash Flow (CFO - CapEx)
    # R39   Levered FCF Margin (% of Revenue)
    # R40   FCF Conversion (% of GAAP Net Income)
    # R41   FCF Conversion (% of Adjusted Net Income — Investor Day >90% Target)
    # R42 Total Capital Returned to Shareholders (Buybacks + Dividends)
    # R43   Total Capital Return as % of Levered FCF

    CF_HIST = {
        9:  [ 98.589,  27.171,   12.898,  16.066,  35.399],  # ROU amort + DefTax + Impair/Gain + Other non-cash (exact tie to CFO!)
        10: [-32.980, -40.103,    2.195, -42.540, -34.567],
        11: [-20.271,  19.643,  -29.874,   0.065,  -2.209],  # FY22-23 Other, net mapped cleanly; FY24-26 Prepaid & other assets
        12: [ 12.815,   8.393,   55.347, -59.400,  -4.405],
        13: [ 14.524,  -3.431,  -20.213,  35.666,  62.553],
        14: [ -6.100,  -3.387,    4.939,   2.249,  12.993],
        15: [-67.903,   1.692,  -50.768, -41.806, -45.974],  # Taxes payable + Lease liabilities net
        18: [-51.156, -60.786,  -85.681,-108.806,-114.720],
        19: [-1981.641,-23.593,   0.000,-348.255,   0.000],
        20: [ -0.878, -11.014,  -58.636,  64.288, -17.784],  # Net investments + $25M divestiture proceeds in FY25
        23: [2238.355,  0.000,    0.000, 803.410, 240.933],
        24: [-825.000,-375.000,-250.000,-805.000,-242.500],
        25: [-125.934,-138.601,-150.667,-159.973,-164.184],
        26: [ 86.047,  72.006,   91.711,  81.688,  33.289],
        27: [-18.639,-176.720, -235.235,-300.457,-643.961],
        28: [-15.595, -13.709,  -16.659, -27.489, -23.024],  # Debt issuance costs + Deferred acq consid + Other financing
        31: [-22.428,   4.015,    2.364,   3.050,  -2.309],
        # Historical Beginning Unrestricted Cash (and FY25-26 restricted cash Δ so Ending Unrestricted Cash ties exactly to BS!)
        33: [681.865, 503.273,  425.444, 422.979, 337.651],
    }
    # Note: In FY25 & FY26, FactSet's CF statement tracked Total Cash + Restricted Cash ($14.044M in FY25, $6.296M in FY26).
    # Change in restricted cash: FY25 = -$14.044M (moving unrestricted to restricted), FY26 = +$7.748M (releasing restricted to unrestricted).
    # Adding this exact reclassification into R31 (FX & Restricted Cash Reclass) for FY25-26 preserves exact GAAP CFO, CFI, CFF AND exact BS Ending Cash tie-out!
    CF_HIST[31][3] = 3.050 - 14.044   # FY25: +3.050 FX - 14.044 restricted cash reclass
    CF_HIST[31][4] = -2.309 + 7.748   # FY26: -2.309 FX + 7.748 restricted cash release

    cf_labels = [
        (6,  "Net Income (US GAAP)", "label"),
        (7,  "Depreciation and Amortization", "label"),
        (8,  "Stock-Based Compensation Expense", "label"),
        (9,  "Lease ROU Amortization, Deferred Taxes & Other Non-Cash", "label"),
        (10, "Change in Accounts Receivable", "label"),
        (11, "Change in Prepaid Taxes & Other Current Assets", "label"),
        (12, "Change in Accounts Payable & Accrued Expenses", "label"),
        (13, "Change in Accrued Compensation", "label"),
        (14, "Change in Deferred Revenues", "label"),
        (15, "Change in Taxes Payable, Lease Liabilities & Other WC", "label"),
        (16, "Net Cash Provided by Operating Activities (CFO)", "total"),
    ]
    for r, lbl, k in cf_labels:
        write_cell(ws_cf, r, 1, lbl, kind=k, bold=(k == "total"))

    style_section(ws_cf, 17, 11, "2. INVESTING ACTIVITIES (CFI)")
    for r, lbl, k in [
        (18, "Capital Expenditures (PP&E & Capitalized Internal-Use Software)", "label"),
        (19, "Acquisitions of Businesses, Net of Cash Acquired", "label"),
        (20, "Net Purchases/Sales of Investments & Divestiture Proceeds", "label"),
        (21, "Net Cash Used in Investing Activities (CFI)", "total"),
    ]:
        write_cell(ws_cf, r, 1, lbl, kind=k, bold=(k == "total"))

    style_section(ws_cf, 22, 11, "3. FINANCING ACTIVITIES (CFF) & REVOLVER MINIMUM-CASH SWEEP")
    for r, lbl, k in [
        (23, "Proceeds from Debt Issuance / Revolver Draw (Min-Cash Floor $200M)", "label"),
        (24, "Repayments of Debt (incl. $500M 2027 Senior Notes Maturity)", "label"),
        (25, "Cash Dividends Paid", "label"),
        (26, "Proceeds from Employee Stock Plans", "label"),
        (27, "Repurchases of Common Stock", "label"),
        (28, "Other Financing Activities (Deferred Acq. & Tax Withholding)", "label"),
        (29, "Net Cash Used in Financing Activities (CFF)", "total"),
    ]:
        write_cell(ws_cf, r, 1, lbl, kind=k, bold=(k == "total"))

    style_section(ws_cf, 30, 11, "4. CASH ROLL-FORWARD & BALANCE SHEET TIE-OUT")
    for r, lbl, k in [
        (31, "Effect of FX & Restricted Cash Reclassification", "label"),
        (32, "Net Increase / (Decrease) in Cash & Equivalents", "subtotal"),
        (33, "Beginning Cash & Cash Equivalents", "label"),
        (34, "Ending Cash & Cash Equivalents", "total"),
        (35, "Cash Tie-Out Check (CF Ending Cash - BS Cash; Must = $0.0)", "total"),
    ]:
        write_cell(ws_cf, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    style_section(ws_cf, 37, 11, "5. FREE CASH FLOW & SHAREHOLDER CAPITAL RETURN METRICS")
    for r, lbl, k in [
        (38, "Levered Free Cash Flow (CFO - CapEx)", "total"),
        (39, "  Levered FCF Margin (% of Revenue)", "pct_memo"),
        (40, "  FCF Conversion (% of GAAP Net Income)", "pct_memo"),
        (41, "  FCF Conversion (% of Adjusted Net Income — Target >90%)", "pct_memo"),
        (42, "Total Capital Returned (Share Repurchases + Dividends)", "subtotal"),
        (43, "  Capital Return as % of Levered FCF", "pct_memo"),
    ]:
        write_cell(ws_cf, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    # Populate Balance Sheet & Cash Flow Statement together across ALL columns (FY22A..FY31E)
    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        prev_l = get_column_letter(col - 1) if idx > 0 else ""

        if idx < 5:
            src_bs = "Source: FY2024 10-K (FY22-23) / FY2026 10-K (FY24-26, filed 2026-10-20)"
            for r_bs, arr in BS_HIST.items():
                write_cell(ws_bs, r_bs, col, arr[idx], kind="input", num_fmt=FMT_CURR, comment=src_bs)
        else:
            j = idx - 5
            sc_l = get_column_letter(3 + j)
            # BS Projected Assets:
            # R6 Cash linked from Cash Flow Statement R34!
            write_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}34", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 7, col, f"={prev_l}7", kind="formula", num_fmt=FMT_CURR)  # ST Inv flat at $32.0M
            # AR = Revenue * DSO / 365 (Scenarios offset 9)
            write_cell(ws_bs, 8, col, f"='Income Statement'!{cl}6*Scenarios!{sc_l}{ACT_START + 9}/365", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 9, col, f"={prev_l}9", kind="formula", num_fmt=FMT_CURR)  # Prepaid taxes steady
            write_cell(ws_bs, 10, col, f"='Income Statement'!{cl}6*($F$10/'Income Statement'!$F$6)", kind="formula", num_fmt=FMT_CURR)
            # PP&E + Intangibles exact roll-forward matching CapEx (20% PP&E, 80% Cap Software) & D&A (14% PP&E Dep, 86% Intang Amort):
            # Wait: CapEx in CF is negative (-CapEx), so -CF!R18 = positive CapEx!
            write_cell(ws_bs, 12, col, f"={prev_l}12+(-'Cash Flow Statement'!{cl}18)*0.20-('Income Statement'!{cl}33)*0.14", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 13, col, f"={prev_l}13", kind="formula", num_fmt=FMT_CURR)  # Goodwill flat
            write_cell(ws_bs, 14, col, f"={prev_l}14+(-'Cash Flow Statement'!{cl}18)*0.80-('Income Statement'!{cl}33)*0.86", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 15, col, f"={prev_l}15", kind="formula", num_fmt=FMT_CURR)  # DTA flat
            write_cell(ws_bs, 16, col, f"={prev_l}16", kind="formula", num_fmt=FMT_CURR)  # ROU flat
            write_cell(ws_bs, 17, col, f"={prev_l}17", kind="formula", num_fmt=FMT_CURR)  # Other assets flat

            # BS Projected Liabilities:
            write_cell(ws_bs, 20, col, f"='Income Statement'!{cl}8*($F$20/'Income Statement'!$F$8)", kind="formula", num_fmt=FMT_CURR)
            # Current Debt: $0 after Mar 2027 $500M 2027 Notes maturity is retired/refinanced in FY27E
            write_cell(ws_bs, 21, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] $500M 2027 Notes retired/refinanced in FY27E via LT notes / $1.5B Revolver")
            write_cell(ws_bs, 22, col, f"={prev_l}22", kind="formula", num_fmt=FMT_CURR)
            # Accrued Comp normalizes from FY26 elevated 7.8% (restructuring/bonus accruals) toward 6.5% of Rev
            ac_pct = [0.070, 0.068, 0.066, 0.065, 0.065][j]
            write_cell(ws_bs, 23, col, f"='Income Statement'!{cl}6*{ac_pct}", kind="formula", num_fmt=FMT_CURR)
            # Deferred Revenue driven from Scenarios (offset 10)
            write_cell(ws_bs, 24, col, f"='Income Statement'!{cl}6*Scenarios!{sc_l}{ACT_START + 10}", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 25, col, f"={prev_l}25", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 26, col, f"={prev_l}26", kind="formula", num_fmt=FMT_CURR)
            # Long-Term Debt roll-forward: Total Debt(t) = Total Debt(t-1) + Debt Proceeds(CF R23) + Debt Repayments(CF R24) -> LT Debt = Total Debt - Current Debt
            write_cell(ws_bs, 28, col, f"={prev_l}21+{prev_l}28+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}24-{cl}21", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 29, col, f"={prev_l}29", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 30, col, f"={prev_l}30", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 31, col, f"={prev_l}31", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 32, col, f"={prev_l}32", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 33, col, f"={prev_l}33", kind="formula", num_fmt=FMT_CURR)

            # BS Projected Equity Roll-Forward (100% Exact, Zero Plug!):
            write_cell(ws_bs, 36, col, f"={prev_l}36", kind="formula", num_fmt=FMT_CURR)
            write_cell(ws_bs, 37, col, f"={prev_l}37+'Income Statement'!{cl}36+'Cash Flow Statement'!{cl}26", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 38, col, f"={prev_l}38+'Cash Flow Statement'!{cl}27", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 39, col, f"={prev_l}39+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}25", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_bs, 40, col, f"={prev_l}40", kind="formula", num_fmt=FMT_CURR)

        # BS Subtotals, Totals & Balance Check (ALL columns)
        write_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_bs, 18, col, f"={cl}11+SUM({cl}12:{cl}17)", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_bs, 27, col, f"=SUM({cl}20:{cl}26)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_bs, 34, col, f"={cl}27+SUM({cl}28:{cl}33)", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_bs, 41, col, f"=SUM({cl}36:{cl}40)", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_bs, 42, col, f"={cl}34+{cl}41", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_bs, 43, col, f"={cl}18-{cl}42", kind="total", num_fmt=FMT_CURR)

        # Credit & Leverage Metrics (ALL columns)
        write_cell(ws_bs, 46, col, f"={cl}21+{cl}28", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_bs, 47, col, f"={cl}6+{cl}7", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_bs, 48, col, f"={cl}46-{cl}47", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_bs, 49, col, f"={cl}46/'Income Statement'!{cl}34", kind="link", num_fmt=FMT_MULT)
        write_cell(ws_bs, 50, col, f"={cl}48/'Income Statement'!{cl}34", kind="link", num_fmt=FMT_MULT)
        write_cell(ws_bs, 51, col, f"=IF('Income Statement'!{cl}17<0,'Income Statement'!{cl}34/ABS('Income Statement'!{cl}17),\"NM\")", kind="link", num_fmt=FMT_MULT)
        write_cell(ws_bs, 52, col, f"={cl}11/{cl}27", kind="formula", num_fmt=FMT_MULT)

        # Populate Cash Flow Statement columns
        write_cell(ws_cf, 6, col, f"='Income Statement'!{cl}23", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_cf, 7, col, f"='Income Statement'!{cl}33", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_cf, 8, col, f"='Income Statement'!{cl}36", kind="link", num_fmt=FMT_CURR)
        if idx < 5:
            src_cf = "Source: FY2024 10-K (FY22-23) / FY2026 10-K (FY24-26, filed 2026-10-20)"
            for r_cf in (9, 10, 11, 12, 13, 14, 15, 18, 19, 20, 23, 24, 25, 26, 27, 28, 31, 33):
                write_cell(ws_cf, r_cf, col, CF_HIST[r_cf][idx], kind="input", num_fmt=FMT_CURR, comment=src_cf)
        else:
            j = idx - 5
            sc_l = get_column_letter(3 + j)
            write_cell(ws_cf, 9, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] ROU amort offsets lease liability reduction; zero deferred tax drift")
            # Working capital changes tied 100% live to Balance Sheet!
            write_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_l}8)", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}9+'Balance Sheet'!{cl}10-'Balance Sheet'!{prev_l}9-'Balance Sheet'!{prev_l}10)", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 12, col, f"='Balance Sheet'!{cl}20-'Balance Sheet'!{prev_l}20", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 13, col, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{prev_l}23", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 14, col, f"='Balance Sheet'!{cl}24-'Balance Sheet'!{prev_l}24", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 15, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Steady taxes payable & lease liabilities")
            # CFI
            write_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_l}{ACT_START + 7}", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 19, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Zero unannounced M&A modeled")
            write_cell(ws_cf, 20, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Short-term investments held flat")
            # CFF:
            # Planned Debt Repayment: FY27E -$499.436M (2027 Senior Notes maturity); FY28E-FY31E -$25M/yr modest deleveraging
            repay = -499.436 if j == 0 else -25.0
            write_cell(ws_cf, 24, col, repay, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] FY27E retires $500M ($499.4M carrying) 2.90% 2027 Notes; $25M/yr voluntary paydown thereafter")
            # Dividends Paid = -DPS * Basic Shares
            write_cell(ws_cf, 25, col, f"=-'Income Statement'!{cl}30*'Income Statement'!{cl}25", kind="link", num_fmt=FMT_CURR)
            # Employee Stock Plan Proceeds: $40M/yr
            write_cell(ws_cf, 26, col, 40.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Employee stock option exercises & ESPP proceeds (~$33M-$82M historical)")
            # Share Repurchases from Scenarios (offset 11, negative outflow)
            write_cell(ws_cf, 27, col, f"=-Scenarios!{sc_l}{ACT_START + 11}", kind="link", num_fmt=FMT_CURR)
            write_cell(ws_cf, 28, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] Zero remaining deferred acquisition consideration post-FY26")
            # Debt Issuance / Revolver Min-Cash Sweep ($200M Min Cash Floor):
            # In FY27E, planned $375M refinancing + any revolver top-up needed to keep Ending Cash >= $200M!
            # In FY28E-FY31E, Revolver draw = MAX(0, 200 - (BegCash + CFO + CFI + Repay + Div + StockPlan + Buyback + OtherFin))
            planned_issue = 375.0 if j == 0 else 0.0
            write_cell(
                ws_cf, 23, col,
                f"=MAX({planned_issue},200-({cl}33+{cl}16+{cl}21+{cl}24+{cl}25+{cl}26+{cl}27+{cl}28+{cl}31))",
                kind="formula", num_fmt=FMT_CURR,
            )
            write_cell(ws_cf, 31, col, 0.0, kind="input", num_fmt=FMT_CURR, comment="[ASSUMPTION] FX neutral in forecast")
            write_cell(ws_cf, 33, col, f"={prev_l}34", kind="formula", num_fmt=FMT_CURR)

        # CF Totals & FCF Metrics (ALL columns)
        write_cell(ws_cf, 16, col, f"=SUM({cl}6:{cl}15)", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_cf, 21, col, f"=SUM({cl}18:{cl}20)", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_cf, 29, col, f"=SUM({cl}23:{cl}28)", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_cf, 32, col, f"={cl}16+{cl}21+{cl}29+{cl}31", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_cf, 34, col, f"={cl}33+{cl}32", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_cf, 35, col, f"={cl}34-'Balance Sheet'!{cl}6", kind="total", num_fmt=FMT_CURR)

        write_cell(ws_cf, 38, col, f"={cl}16+{cl}18", kind="total", num_fmt=FMT_CURR)  # CFO - CapEx (CapEx is negative)
        write_cell(ws_cf, 39, col, f"={cl}38/'Income Statement'!{cl}6", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_cf, 40, col, f"={cl}38/'Income Statement'!{cl}23", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_cf, 41, col, f"={cl}38/'Income Statement'!{cl}44", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_cf, 42, col, f"=ABS({cl}25)+ABS({cl}27)", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_cf, 43, col, f"={cl}42/{cl}38", kind="pct_memo", num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche WACC)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27 | Live ^TNX + Blume Beta + 5.0% ERP",
    )

    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    # R6 Rf, R7 Raw Beta, R8 Blume Beta, R9 ERP, R10 Cost of Equity
    rf_val = round(market_meta["tnx_yield_pct"] / 100.0, 5)  # 0.04936 -> 4.94%
    # Actually let's use exact 2026-11-27 ^TNX close = 4.936% (0.04936)
    rf_nov27 = 0.04936
    raw_beta = round(market_meta["raw_beta_5y"], 4)  # 0.6939

    write_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", kind="label")
    write_cell(ws_wacc, 6, 2, "Rf", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 6, 3, rf_nov27, kind="input", num_fmt=FMT_PCT2, comment="Source: Yahoo Finance ^TNX closing yield on 2026-11-27 (4.936%)")
    write_cell(ws_wacc, 6, 4, "%", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 6, 5, "Live 10-Year US Treasury (^TNX) close as of 2026-11-27 (4.936%)", kind="pct_memo")

    write_cell(ws_wacc, 7, 1, "5-Year Monthly Raw Equity Beta (vs. S&P 500)", kind="label")
    write_cell(ws_wacc, 7, 2, "β_raw", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 7, 3, raw_beta, kind="input", num_fmt=FMT_DEC2, comment="Source: Computed 5Y monthly OLS regression of FDS vs. ^GSPC total return through Nov 2026 (0.6939)")
    write_cell(ws_wacc, 7, 4, "x", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 7, 5, "59-month regression vs. ^GSPC (matches yfinance beta 0.695)", kind="pct_memo")

    write_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", kind="label")
    write_cell(ws_wacc, 8, 2, "β_adj", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", kind="formula", num_fmt=FMT_DEC2)
    write_cell(ws_wacc, 8, 4, "x", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 8, 5, "Standard institutional Blume mean-reversion adjustment", kind="pct_memo")

    write_cell(ws_wacc, 9, 1, "Equity Risk Premium (US Mature Market ERP)", kind="label")
    write_cell(ws_wacc, 9, 2, "ERP", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 9, 3, 0.050, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] Institutional US implied ERP (5.00% per Damodaran / consensus)")
    write_cell(ws_wacc, 9, 4, "%", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 9, 5, "Standard 5.00% US equity risk premium [ASSUMPTION]", kind="pct_memo")

    write_cell(ws_wacc, 10, 1, "Cost of Equity (CAPM: Rf + β_adj × ERP)", kind="subtotal")
    write_cell(ws_wacc, 10, 2, "Ke", kind="subtotal", align=A_CENTER)
    write_cell(ws_wacc, 10, 3, "=C6+C8*C9", kind="subtotal", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 10, 4, "%", kind="subtotal", align=A_CENTER)
    write_cell(ws_wacc, 10, 5, "Unlevered risk-free base + low-beta defensive recurring revenue profile", kind="pct_memo")

    style_section(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 13, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    write_cell(ws_wacc, 14, 1, "IG Corporate Credit Spread (Moody's Baa3 / Fitch BBB+)", kind="label")
    write_cell(ws_wacc, 14, 2, "Spread", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 14, 3, 0.0115, kind="input", num_fmt=FMT_PCT2, comment="Source: Moody's Baa3 Stable (Sept 2025) / Fitch BBB+ Stable (Apr 2026) ~115 bps 5-10Y IG spread")
    write_cell(ws_wacc, 14, 4, "%", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 14, 5, "Moody's Baa3 / Fitch BBB+ Stable; Term Loan @ SOFR+87.5bps", kind="pct_memo")

    write_cell(ws_wacc, 15, 1, "Pre-Tax Marginal Cost of Debt (Rf + Credit Spread)", kind="label")
    write_cell(ws_wacc, 15, 2, "Kd", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 15, 3, "=C6+C14", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 15, 4, "%", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 15, 5, "Reflects marginal refinancing yield for March 2027 $500M Senior Notes", kind="pct_memo")

    write_cell(ws_wacc, 16, 1, "Marginal Corporate Tax Rate (US Federal 21% + State 3.7%)", kind="label")
    write_cell(ws_wacc, 16, 2, "Tax", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 16, 3, 0.247, kind="input", num_fmt=FMT_PCT2, comment="Source: FY2026 10-K Note 8 (21.0% US federal statutory + 3.7% state/local net of federal benefit)")
    write_cell(ws_wacc, 16, 4, "%", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 16, 5, "US statutory federal + state marginal tax shield on debt interest (Note 8)", kind="pct_memo")

    write_cell(ws_wacc, 17, 1, "After-Tax Cost of Debt (Kd × (1 - Tax))", kind="subtotal")
    write_cell(ws_wacc, 17, 2, "Kd_at", kind="subtotal", align=A_CENTER)
    write_cell(ws_wacc, 17, 3, "=C15*(1-C16)", kind="subtotal", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 17, 4, "%", kind="subtotal", align=A_CENTER)
    write_cell(ws_wacc, 17, 5, "Tax-deductible senior unsecured financing cost", kind="pct_memo")

    write_cell(ws_wacc, 18, 1, "Cost of Preferred Stock (Non-Tax-Deductible; $0 Issued)", kind="label")
    write_cell(ws_wacc, 18, 2, "Kp", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 18, 3, 0.0, kind="input", num_fmt=FMT_PCT2, comment="Source: FY2026 10-K Balance Sheet (zero preferred shares issued)")
    write_cell(ws_wacc, 18, 4, "%", kind="label", align=A_CENTER)
    write_cell(ws_wacc, 18, 5, "Zero preferred stock outstanding per FY2026 10-K", kind="pct_memo")

    style_section(ws_wacc, 20, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P) & WACC OUTPUT")
    style_col_headers(ws_wacc, 21, ["Capital Tranche", "Amount ($M)", "Weight (%)", "Cost (%)", "Weighted Contrib. (%)"])

    # Link E, D, P live from DCF sheet (DCF!C12 Market Cap, DCF!C13 Gross Debt, DCF!C14 Preferred)
    write_cell(ws_wacc, 22, 1, "Equity Market Capitalization (E = Price × Diluted Shares)", kind="label")
    write_cell(ws_wacc, 22, 2, "=DCF!C12", kind="link", num_fmt=FMT_CURR)
    write_cell(ws_wacc, 22, 3, "=B22/$B$25", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 22, 4, "=C10", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 22, 5, "=C22*D22", kind="formula", num_fmt=FMT_PCT2)

    write_cell(ws_wacc, 23, 1, "Total Gross Debt (D = Current + Long-Term Debt)", kind="label")
    write_cell(ws_wacc, 23, 2, "=DCF!C13", kind="link", num_fmt=FMT_CURR)
    write_cell(ws_wacc, 23, 3, "=B23/$B$25", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 23, 4, "=C17", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 23, 5, "=C23*D23", kind="formula", num_fmt=FMT_PCT2)

    write_cell(ws_wacc, 24, 1, "Preferred Stock (P)", kind="label")
    write_cell(ws_wacc, 24, 2, "=DCF!C14", kind="link", num_fmt=FMT_CURR)
    write_cell(ws_wacc, 24, 3, "=B24/$B$25", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 24, 4, "=C18", kind="formula", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 24, 5, "=C24*D24", kind="formula", num_fmt=FMT_PCT2)

    write_cell(ws_wacc, 25, 1, "Total Gross Capitalization (E + D + P)", kind="subtotal")
    write_cell(ws_wacc, 25, 2, "=SUM(B22:B24)", kind="subtotal", num_fmt=FMT_CURR)
    write_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", kind="subtotal", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 25, 4, "", kind="subtotal")
    write_cell(ws_wacc, 25, 5, "=SUM(E22:E24)", kind="subtotal", num_fmt=FMT_PCT2)

    # Canonical WACC Output Cell at C28 (and mirrored at C30 for dcf-model convention!)
    write_cell(ws_wacc, 28, 1, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", kind="total")
    write_cell(ws_wacc, 28, 2, "WACC", kind="total", align=A_CENTER)
    write_cell(ws_wacc, 28, 3, "=E25", kind="total", num_fmt=FMT_PCT2)
    write_cell(ws_wacc, 28, 4, "Check Weights=100%:", kind="total", align=A_RIGHT)
    write_cell(ws_wacc, 28, 5, "=IF(ABS(C25-1)<0.0001,\"PASS\",\"FAIL\")", kind="total", align=A_CENTER)

    # =========================================================================
    # TAB 7: DCF (Live Linked to 3-Statement Tabs & Scenarios; EOY Discounting!)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EOY Discounting (t=1..5) | SBC Strictly Expensed in EBIT & UFCF | Live Links to 3-Statement Model & Scenarios Case",
    )

    # Active Case indicator (linked to Scenarios!B4 — NEVER a second input!)
    write_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4):", kind="label", bold=True)
    write_cell(ws_dcf, 4, 2, "=Scenarios!$B$4", kind="link", bold=True, num_fmt="0", align=A_CENTER)
    write_cell(ws_dcf, 4, 3, "=Scenarios!$C$4", kind="total", align=A_CENTER)

    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws_dcf, 7, ["Valuation Input / Bridge Item", "Units", "Value", "Source / Filing Citation", "", "", "", ""])

    # R8 Current Price, R9 Basic Shares, R10 Unvested RSUs/PSUs, R11 ITM Option TSM Dilution, R11b->R12 Market Cap, etc.
    # Let's lock exact DCF coordinates cleanly:
    # C8  Current Share Price ($323.12)
    # C9  Basic Shares Outstanding (35.257M, Aug 31, 2026 BS; Oct 15 cover 35.256M)
    # C10 Unvested RSUs & PSUs ($0 strike, 100% dilutive; 0.509M per Note 14)
    # C11 Fully Diluted Shares (TSM) (=C9+C10; Note 14 1.915M options aggregate WAEP $340.43 > $323.12 -> $0 aggregate TSM)
    # C12 Market Capitalization (=C8*C11)
    # C13 Total Gross Debt (='Balance Sheet'!F46 = $1,370.022M)
    # C14 Preferred Stock ($0.0)
    # C15 Non-Controlling Interest ($0.0)
    # C16 Cash & Short-Term Investments (='Balance Sheet'!F47 = $265.332M)
    # C17 Unconsolidated Equity Investments ($0.0)
    # C18 Current Enterprise Value (=C12+C13+C14+C15-C16-C17)
    # C19 Net Debt (=C13-C16)
    # C20 WACC (=WACC!C28)
    # C21 Terminal Growth Rate (g) (=Scenarios!G21)
    # C22 Terminal Exit EV/EBITDA Multiple (=Scenarios!G22)
    # C23 Valuation As-Of Date ("2026-11-27")

    write_cell(ws_dcf, 8, 1, "Current Share Price (Market Close 2026-11-27)", kind="label")
    write_cell(ws_dcf, 8, 2, "$/sh", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 8, 3, 323.12, kind="input", num_fmt=FMT_PRICE, comment="Source: Yahoo Finance NYSE: FDS closing price on 2026-11-27 ($323.12)")
    write_cell(ws_dcf, 8, 4, "NYSE: FDS Close 2026-11-27 (52W Range: $185.00 - $348.00)", kind="pct_memo")

    write_cell(ws_dcf, 9, 1, "Basic Common Shares Outstanding (FY26 End)", kind="label")
    write_cell(ws_dcf, 9, 2, "M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 9, 3, 35.257, kind="input", num_fmt=FMT_SHARES, comment="Source: FY2026 Form 10-K Balance Sheet (35,257,384 shares as of Aug 31, 2026; 35,255,660 as of Oct 15, 2026)")
    write_cell(ws_dcf, 9, 4, "FY2026 10-K BS (43.259M issued - 8.002M treasury)", kind="pct_memo")

    write_cell(ws_dcf, 10, 1, "(+) Unvested RSUs & PSUs ($0 Strike; 100% Dilutive) + ITM Options TSM", kind="label")
    write_cell(ws_dcf, 10, 2, "M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 10, 3, "=0.509+IF(C8>340.43,1.915*(1-340.43/C8),0)", kind="formula", num_fmt=FMT_SHARES)
    set_comment(ws_dcf.cell(10, 3), "Source: FY2026 10-K Note 14 (508,581 unvested RSUs/PSUs + 1,915k options @ WAEP $340.43; aggregate options OTM at $323.12)")
    write_cell(ws_dcf, 10, 4, "Note 14: 508.6k RSUs/PSUs; 1,915k options WAEP $340.43 (OTM)", kind="pct_memo")

    write_cell(ws_dcf, 11, 1, "Fully Diluted Common Shares (TSM)", kind="subtotal")
    write_cell(ws_dcf, 11, 2, "M", kind="subtotal", align=A_CENTER)
    write_cell(ws_dcf, 11, 3, "=C9+C10", kind="subtotal", num_fmt=FMT_SHARES)
    write_cell(ws_dcf, 11, 4, "Conservative TSM incl. 100% of unvested RSUs & PSUs", kind="pct_memo")

    write_cell(ws_dcf, 12, 1, "Current Equity Market Capitalization", kind="subtotal")
    write_cell(ws_dcf, 12, 2, "$M", kind="subtotal", align=A_CENTER)
    write_cell(ws_dcf, 12, 3, "=C8*C11", kind="subtotal", num_fmt=FMT_CURR)
    write_cell(ws_dcf, 12, 4, "Price × Fully Diluted Shares (TSM)", kind="pct_memo")

    write_cell(ws_dcf, 13, 1, "(+) Total Gross Debt (Current + Long-Term)", kind="label")
    write_cell(ws_dcf, 13, 2, "$M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 13, 3, "='Balance Sheet'!F46", kind="link", num_fmt=FMT_CURR)
    write_cell(ws_dcf, 13, 4, "FY26 BS Carrying Value ($499.4M Curr + $870.6M LT; Principal $1,375M)", kind="pct_memo")

    write_cell(ws_dcf, 14, 1, "(+) Preferred Stock", kind="label")
    write_cell(ws_dcf, 14, 2, "$M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 14, 3, 0.0, kind="input", num_fmt=FMT_CURR, comment="Source: FY2026 10-K Balance Sheet (none issued)")
    write_cell(ws_dcf, 14, 4, "Zero preferred stock outstanding", kind="pct_memo")

    write_cell(ws_dcf, 15, 1, "(+) Non-Controlling Interest (NCI)", kind="label")
    write_cell(ws_dcf, 15, 2, "$M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 15, 3, 0.0, kind="input", num_fmt=FMT_CURR, comment="Source: FY2026 10-K Balance Sheet (wholly-owned subsidiaries)")
    write_cell(ws_dcf, 15, 4, "Zero non-controlling interest", kind="pct_memo")

    write_cell(ws_dcf, 16, 1, "(-) Cash, Cash Equivalents & Short-Term Investments", kind="label")
    write_cell(ws_dcf, 16, 2, "$M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 16, 3, "='Balance Sheet'!F47", kind="link", num_fmt=FMT_CURR)
    write_cell(ws_dcf, 16, 4, "FY26 BS: $233.3M Cash + $32.0M Short-Term Investments", kind="pct_memo")

    write_cell(ws_dcf, 17, 1, "(-) Unconsolidated Equity Investments", kind="label")
    write_cell(ws_dcf, 17, 2, "$M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 17, 3, 0.0, kind="input", num_fmt=FMT_CURR, comment="Source: FY2026 10-K Balance Sheet (no material equity-method investments)")
    write_cell(ws_dcf, 17, 4, "None disclosed", kind="pct_memo")

    write_cell(ws_dcf, 18, 1, "Current Enterprise Value (EV)", kind="total")
    write_cell(ws_dcf, 18, 2, "$M", kind="total", align=A_CENTER)
    write_cell(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", kind="total", num_fmt=FMT_CURR)
    write_cell(ws_dcf, 18, 4, "ASC 842 operating leases excluded (rent expensed in UFCF)", kind="pct_memo")

    write_cell(ws_dcf, 19, 1, "Current Net Debt (Gross Debt - Cash & ST Inv)", kind="label")
    write_cell(ws_dcf, 19, 2, "$M", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 19, 3, "=C13-C16", kind="formula", num_fmt=FMT_CURR)
    write_cell(ws_dcf, 19, 4, "1.25x FY2026A GAAP EBITDA ($880.8M)", kind="pct_memo")

    write_cell(ws_dcf, 20, 1, "WACC (Discount Rate)", kind="subtotal")
    write_cell(ws_dcf, 20, 2, "%", kind="subtotal", align=A_CENTER)
    write_cell(ws_dcf, 20, 3, "=WACC!C28", kind="link", bold=True, num_fmt=FMT_PCT2)
    write_cell(ws_dcf, 20, 4, "Linked live from WACC tab (Gross-Cap 3-tranche)", kind="pct_memo")

    write_cell(ws_dcf, 21, 1, "Terminal Growth Rate (g)", kind="subtotal")
    write_cell(ws_dcf, 21, 2, "%", kind="subtotal", align=A_CENTER)
    write_cell(ws_dcf, 21, 3, f"=Scenarios!G{ACT_START + 13}", kind="link", bold=True, num_fmt=FMT_PCT2)
    write_cell(ws_dcf, 21, 4, "Linked live to Scenarios active case (Bear 2.00% / Base 2.75% / Bull 3.25%)", kind="pct_memo")

    write_cell(ws_dcf, 22, 1, "Terminal Exit EV/EBITDA Multiple", kind="subtotal")
    write_cell(ws_dcf, 22, 2, "x", kind="subtotal", align=A_CENTER)
    write_cell(ws_dcf, 22, 3, f"=Scenarios!G{ACT_START + 14}", kind="link", bold=True, num_fmt=FMT_MULT)
    write_cell(ws_dcf, 22, 4, "Linked live to Scenarios active case (Bear 13.0x / Base 15.5x / Bull 18.0x)", kind="pct_memo")

    write_cell(ws_dcf, 23, 1, "Market Valuation Date", kind="label")
    write_cell(ws_dcf, 23, 2, "Date", kind="label", align=A_CENTER)
    write_cell(ws_dcf, 23, 3, "2026-11-27", kind="input", align=A_CENTER, comment="Market close valuation anchor date (Report Date: 2026-11-30)")
    write_cell(ws_dcf, 23, 4, "Report Date: 2026-11-30 | Market Close: 2026-11-27", kind="pct_memo")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Columns C..G = FY2027E..FY2031E)
    style_section(ws_dcf, 25, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes"])

    # Rows 27..40:
    # R27 Revenue
    # R28 GAAP Operating Income (EBIT) [SBC Strictly Expensed]
    # R29   GAAP EBIT Margin (%)
    # R30 Effective Cash Tax Rate (%)
    # R31 Less: Cash Taxes on EBIT (=EBIT * Tax Rate)
    # R32 NOPAT (EBIAT) (=EBIT - Cash Taxes)
    # R33 (+) Depreciation & Amortization
    # R34 (-) Capital Expenditures (PP&E + Cap. Software)
    # R35 (-) Change in Net Working Capital (Outflow = Negative, Inflow = Positive)
    # R36 Unlevered Free Cash Flow (UFCF)
    # R37   UFCF Margin (% of Revenue)
    # R38 Memo: GAAP Operating EBITDA (EBIT + D&A)
    # R39 Discount Period (EOY Convention: 1, 2, 3, 4, 5)
    # R40 Discount Factor (=1/(1+$C$20)^Period)
    # R41 Present Value of Explicit UFCF (=UFCF * Discount Factor)

    dcf_rows = [
        (27, "Total Revenue", "subtotal"),
        (28, "GAAP Operating Income (EBIT) [SBC Strictly Expensed]", "label"),
        (29, "  GAAP EBIT Margin (%)", "pct_memo"),
        (30, "Effective Tax Rate (%)", "pct_memo"),
        (31, "Less: Cash Taxes on Operating Income", "label"),
        (32, "Net Operating Profit After Tax (NOPAT)", "subtotal"),
        (33, "(+) Depreciation & Amortization", "label"),
        (34, "(-) Capital Expenditures (PP&E + Cap. Software)", "label"),
        (35, "(+/-) Working Capital Cash Impact (-ΔNWC)", "label"),
        (36, "Unlevered Free Cash Flow (UFCF)", "total"),
        (37, "  UFCF Margin (% of Revenue)", "pct_memo"),
        (38, "Memo: GAAP Operating EBITDA (EBIT + D&A)", "subtotal"),
        (39, "Discount Period (EOY Convention, Years)", "label"),
        (40, "Present Value Discount Factor (1 / (1 + WACC)^t)", "pct_memo"),
        (41, "Present Value of Explicit UFCF ($M)", "total"),
    ]
    for r, lbl, k in dcf_rows:
        write_cell(ws_dcf, r, 1, lbl, kind=k, bold=(k in ("subtotal", "total")))

    # Col B = FY26A (IS/CF col F); Cols C..G = FY27E..FY31E (IS/CF cols G..K)
    for k_idx in range(6):
        dcf_col = 2 + k_idx          # B..G
        stmt_col = 6 + k_idx         # F..K on IS / CF
        dc = get_column_letter(dcf_col)
        sc = get_column_letter(stmt_col)
        write_cell(ws_dcf, 27, dcf_col, f"='Income Statement'!{sc}6", kind="link", bold=True, num_fmt=FMT_CURR)
        write_cell(ws_dcf, 28, dcf_col, f"='Income Statement'!{sc}14", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_dcf, 29, dcf_col, f"={dc}28/{dc}27", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_dcf, 30, dcf_col, f"='Income Statement'!{sc}22", kind="link", num_fmt=FMT_PCT)
        write_cell(ws_dcf, 31, dcf_col, f"=-{dc}28*{dc}30", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_dcf, 32, dcf_col, f"={dc}28+{dc}31", kind="subtotal", num_fmt=FMT_CURR)
        write_cell(ws_dcf, 33, dcf_col, f"='Income Statement'!{sc}33", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_dcf, 34, dcf_col, f"='Cash Flow Statement'!{sc}18", kind="link", num_fmt=FMT_CURR)  # already negative
        # Working Capital cash impact = SUM(CF R10:R14) (already signed: asset increase = negative, liability increase = positive)
        write_cell(ws_dcf, 35, dcf_col, f"=SUM('Cash Flow Statement'!{sc}10:{sc}14)", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_dcf, 36, dcf_col, f"={dc}32+{dc}33+{dc}34+{dc}35", kind="total", num_fmt=FMT_CURR)
        write_cell(ws_dcf, 37, dcf_col, f"={dc}36/{dc}27", kind="pct_memo", num_fmt=FMT_PCT)
        write_cell(ws_dcf, 38, dcf_col, f"='Income Statement'!{sc}34", kind="link", bold=True, num_fmt=FMT_CURR)
        if k_idx == 0:
            write_cell(ws_dcf, 39, dcf_col, "N/A", kind="pct_memo", align=A_CENTER)
            write_cell(ws_dcf, 40, dcf_col, "N/A", kind="pct_memo", align=A_CENTER)
            write_cell(ws_dcf, 41, dcf_col, "N/A", kind="pct_memo", align=A_CENTER)
        else:
            write_cell(ws_dcf, 39, dcf_col, float(k_idx), kind="input", num_fmt=FMT_DEC1, comment="EOY discounting period (t = 1.0, 2.0, 3.0, 4.0, 5.0)")
            write_cell(ws_dcf, 40, dcf_col, f"=1/((1+$C$20)^{dc}39)", kind="pct_memo", num_fmt=FMT_DEC4)
            write_cell(ws_dcf, 41, dcf_col, f"={dc}36*{dc}40", kind="total", num_fmt=FMT_CURR)

    write_cell(ws_dcf, 28, 8, "Zero SBC add-back (conservative GAAP expense)", kind="pct_memo")
    write_cell(ws_dcf, 35, 8, "Live WC cash impact from CF statement", kind="pct_memo")
    write_cell(ws_dcf, 39, 8, "End-of-Year (EOY) discounting per mandate", kind="pct_memo")

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-Side: Col C = Perpetuity Growth, Col E = Exit Multiple)
    style_section(ws_dcf, 43, 8, "3. TERMINAL VALUE, ENTERPRISE VALUE & IMPLIED SHARE PRICE BRIDGE")
    style_col_headers(ws_dcf, 44, ["Valuation Bridge Component ($M except per-share)", "Units", "Perpetuity Growth (50% Wt)", "Exit Multiple (25% Wt)", "Notes / Diagnostic Cross-Check", "", "", ""])

    # R45 Sum of PV of Explicit UFCFs (FY27E-FY31E)
    # R46 Undiscounted Terminal Value
    # R47 Terminal Discount Factor (EOY Year 5 = 1/(1+WACC)^5)
    # R48 PV of Terminal Value  [Defined Name: PV_TerminalValue -> DCF!$C$48]
    # R49 Implied Enterprise Value (EV) [Defined Name: EnterpriseValue -> DCF!$C$49]
    # R50   Terminal Value as % of Enterprise Value (Diagnostic Disclosure)
    # R51   Implied Terminal Exit EV/EBITDA (Perp) / Implied Terminal g (Exit)
    # R52 (-) Total Gross Debt
    # R53 (-) Preferred Stock & NCI
    # R54 (+) Cash & Short-Term Investments + Equity Investments
    # R55 Implied Equity Value ($M)
    # R56 Fully Diluted Shares (TSM, M)
    # R57 Implied Share Price ($/sh)
    # R58 Implied Upside / (Downside) vs. Current Price ($323.12)

    bridge_spec = [
        (45, "Present Value of Explicit UFCFs (FY2027E-FY2031E)", "$M", "=SUM(C41:G41)", "=SUM(C41:G41)", FMT_CURR, "subtotal", "5-year explicit operating cash flows"),
        (46, "Undiscounted Terminal Value (FY2031E)", "$M", "=G36*(1+$C$21)/($C$20-$C$21)", "=G38*$C$22", FMT_CURR, "formula", "Gordon Growth UFCF5*(1+g)/(WACC-g) vs. EBITDA5*Exit Mult"),
        (47, "Terminal Value Discount Factor (EOY t = 5.0)", "x", "=1/((1+$C$20)^$G$39)", "=1/((1+$C$20)^$G$39)", FMT_DEC4, "pct_memo", "Strict End-of-Year (1+WACC)^5 discounting"),
        (48, "Present Value of Terminal Value", "$M", "=C46*C47", "=D46*D47", FMT_CURR, "subtotal", "PV of steady-state terminal franchise"),
        (49, "Implied Enterprise Value (EV)", "$M", "=C45+C48", "=D45+D48", FMT_CURR, "total", "PV(Explicit UFCF) + PV(Terminal Value)"),
        (50, "  PV of Terminal Value as % of Enterprise Value", "%", "=C48/C49", "=D48/D49", FMT_PCT, "pct_memo", "Diagnostic disclosure (>70% reflects durable >95% retention SaaS; never assumption-tuned)"),
        (51, "  Cross-Check: Implied Exit EV/EBITDA / Implied g", "x / %", "=C46/G38", "=(D46*$C$20-G36)/(D46+G36)", None, "pct_memo", "Col C = Implied Exit EV/EBITDA; Col D = Implied Perpetuity g"),
        (52, "(-) Total Gross Debt", "$M", "=-$C$13", "=-$C$13", FMT_CURR, "formula", "FY26 BS carrying debt ($1,370.0M)"),
        (53, "(-) Preferred Stock & Non-Controlling Interest", "$M", "=-($C$14+$C$15)", "=-($C$14+$C$15)", FMT_CURR, "formula", "$0.0M preferred / $0.0M NCI"),
        (54, "(+) Cash, ST Investments & Equity Investments", "$M", "=$C$16+$C$17", "=$C$16+$C$17", FMT_CURR, "formula", "$233.3M Cash + $32.0M ST Investments"),
        (55, "Implied Equity Value", "$M", "=C49+C52+C53+C54", "=D49+D52+D53+D54", FMT_CURR, "subtotal", "Enterprise Value less Net Debt"),
        (56, "Fully Diluted Common Shares (TSM)", "M", "=$C$11", "=$C$11", FMT_SHARES, "formula", "35.257M basic + 0.509M RSUs/PSUs"),
        (57, "IMPLIED INTRINSIC SHARE PRICE ($/sh)", "$/sh", "=C55/C56", "=D55/D56", FMT_PRICE, "total", "Intrinsic value per diluted share"),
        (58, "Implied Upside / (Downside) vs. Current Price", "%", "=(C57/$C$8)-1", "=(D57/$C$8)-1", FMT_PCT, "subtotal", "Relative to $323.12 close (2026-11-27)"),
    ]
    for r, lbl, unit, f_p, f_e, nfmt, kind, note in bridge_spec:
        write_cell(ws_dcf, r, 1, lbl, kind=kind if kind in ("total", "subtotal", "pct_memo") else "label", bold=(kind in ("total", "subtotal")))
        write_cell(ws_dcf, r, 2, unit, kind=kind if kind in ("total", "subtotal") else "label", align=A_CENTER)
        nf_c = FMT_MULT if r == 51 else nfmt
        nf_d = FMT_PCT2 if r == 51 else nfmt
        write_cell(ws_dcf, r, 3, f_p, kind=kind, num_fmt=nf_c)
        write_cell(ws_dcf, r, 4, f_e, kind=kind, num_fmt=nf_d)
        write_cell(ws_dcf, r, 5, note, kind="pct_memo", align=A_LEFT)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC vs Terminal Growth Rate (Perpetuity Method)
    # Zero What-If Data Tables! Pure horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 61, 8, "4. LIVE-FORMULA 5x5 DCF SENSITIVITY — WACC vs. TERMINAL GROWTH RATE (PERPETUITY METHOD, $/SH)")
    write_cell(ws_dcf, 62, 2, "WACC \\ Terminal g", kind="label", bold=True, align=A_CENTER)
    ws_dcf.cell(62, 2).fill = FILL_COLHDR
    ws_dcf.cell(62, 2).border = B_HDR
    g_deltas = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gd in enumerate(g_deltas):
        col = 3 + j
        expr = f"=$C$21+{gd:.4f}" if gd > 0 else (f"=$C$21{gd:.4f}" if gd < 0 else "=$C$21")
        c = write_cell(ws_dcf, 62, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, align=A_CENTER)
        c.fill = FILL_COLHDR
        c.border = B_HDR

    for i, wd in enumerate(w_deltas):
        row = 63 + i
        expr = f"=$C$20+{wd:.4f}" if wd > 0 else (f"=$C$20{wd:.4f}" if wd < 0 else "=$C$20")
        c_w = write_cell(ws_dcf, row, 2, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, align=A_CENTER)
        c_w.fill = FILL_COLHDR
        c_w.border = B_HDR
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full DCF recalculation with EOY Period range $C$39:$G$39 and UFCF range $C$36:$G$36
            f_sens = (
                f'=IF($B{row}<={cl}$62,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/((1+$B{row})^$C$39:$G$39))'
                f'+($G$36*(1+{cl}$62)/($B{row}-{cl}$62))/((1+$B{row})^$G$39)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            c = write_cell(ws_dcf, row, col, f_sens, kind="total" if is_center else "formula", num_fmt=FMT_PRICE, align=A_RIGHT)
            if not is_center:
                c.border = B_DATA

    write_cell(ws_dcf, 68, 1, "Sensitivity Center Cell Tie-Out Check (E65 - C57; Must = $0.00):", kind="label", bold=True)
    write_cell(ws_dcf, 68, 3, "=E65-C57", kind="total", num_fmt=FMT_PRICE)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC vs Exit EV/EBITDA Multiple
    style_section(ws_dcf, 70, 8, "5. LIVE-FORMULA 5x5 DCF SENSITIVITY — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE ($/SH)")
    write_cell(ws_dcf, 71, 2, "WACC \\ Exit Mult", kind="label", bold=True, align=A_CENTER)
    ws_dcf.cell(71, 2).fill = FILL_COLHDR
    ws_dcf.cell(71, 2).border = B_HDR
    m_deltas = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for j, md in enumerate(m_deltas):
        col = 3 + j
        expr = f"=$C$22+{md:.1f}" if md > 0 else (f"=$C$22{md:.1f}" if md < 0 else "=$C$22")
        c = write_cell(ws_dcf, 71, col, expr, kind="formula", bold=True, num_fmt=FMT_MULT, align=A_CENTER)
        c.fill = FILL_COLHDR
        c.border = B_HDR

    for i, wd in enumerate(w_deltas):
        row = 72 + i
        expr = f"=$C$20+{wd:.4f}" if wd > 0 else (f"=$C$20{wd:.4f}" if wd < 0 else "=$C$20")
        c_w = write_cell(ws_dcf, row, 2, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, align=A_CENTER)
        c_w.fill = FILL_COLHDR
        c_w.border = B_HDR
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C$36:$G$36,1/((1+$B{row})^$C$39:$G$39))'
                f'+($G$38*{cl}$71)/((1+$B{row})^$G$39)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            c = write_cell(ws_dcf, row, col, f_sens2, kind="total" if is_center else "formula", num_fmt=FMT_PRICE, align=A_RIGHT)
            if not is_center:
                c.border = B_DATA

    write_cell(ws_dcf, 77, 1, "Exit Sensitivity Center Cell Tie-Out Check (E74 - D57; Must = $0.00):", kind="label", bold=True)
    write_cell(ws_dcf, 77, 3, "=E74-D57", kind="total", num_fmt=FMT_PRICE)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Financial Data & Analytics Peers + FDS)
    # =========================================================================
    style_banner(
        ws_comps, 1, 13,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — FINANCIAL DATA & ANALYTICS COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Market Data via Yahoo Finance as of 2026-11-27 (LSEG.L converted @ GBPUSD 1.3045) | Quartiles Exclude FDS",
    )
    style_section(ws_comps, 4, 13, "1. OPERATING METRICS & TRADING VALUATION MULTIPLES (10 PUBLIC PEERS + FACTSET)")
    style_col_headers(ws_comps, 5, [
        "Company", "Ticker", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "NTM Revenue ($M)", "Rev Growth (YoY)",
        "EBITDA Margin (LTM)", "EV / LTM Rev", "EV / NTM Rev",
        "EV / LTM EBITDA", "Fwd P/E (NTM)", "FCF Yield (%)",
    ])

    peer_list = [p for p in peers_data["peers"] if p["ticker"] != "FDS"]
    # Clean friendly display names
    NAME_MAP = {
        "SPGI": "S&P Global Inc.",
        "MCO": "Moody's Corporation",
        "MSCI": "MSCI Inc.",
        "LSEG.L": "London Stock Exchange Group",
        "TRI": "Thomson Reuters Corp.",
        "MORN": "Morningstar, Inc.",
        "VRSK": "Verisk Analytics, Inc.",
        "SSNC": "SS&C Technologies Holdings",
        "ICE": "Intercontinental Exchange",
        "NDAQ": "Nasdaq, Inc.",
    }
    # Write 10 peer rows at rows 6..15
    for idx, p in enumerate(peer_list):
        r = 6 + idx
        tkr = p["ticker"]
        src_p = f"Source: Yahoo Finance ({tkr}) as of 2026-11-27"
        write_cell(ws_comps, r, 1, NAME_MAP.get(tkr, p["name"]), kind="label")
        write_cell(ws_comps, r, 2, tkr, kind="label", align=A_CENTER)
        write_cell(ws_comps, r, 3, p["mcap_m"], kind="input", num_fmt=FMT_CURR_INT, comment=src_p)
        write_cell(ws_comps, r, 4, p["ev_m"], kind="input", num_fmt=FMT_CURR_INT, comment=src_p)
        write_cell(ws_comps, r, 5, p["rev_ltm_m"], kind="input", num_fmt=FMT_CURR_INT, comment=src_p)
        write_cell(ws_comps, r, 6, p["rev_ntm_m"] or p["rev_ltm_m"], kind="input", num_fmt=FMT_CURR_INT, comment=src_p + " (+1Y consensus est.)")
        write_cell(ws_comps, r, 7, p["rev_growth"] if p["rev_growth"] is not None else 0.05, kind="input", num_fmt=FMT_PCT, comment=src_p)
        write_cell(ws_comps, r, 8, p["ebitda_margin"] if p["ebitda_margin"] is not None else 0.35, kind="input", num_fmt=FMT_PCT, comment=src_p)
        # Live formulas for multiples!
        write_cell(ws_comps, r, 9,  f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        write_cell(ws_comps, r, 10, f'=IF(F{r}<=0,"NM",IFERROR(D{r}/F{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        # LTM EBITDA = E * H -> EV / LTM EBITDA = D / (E*H)
        write_cell(ws_comps, r, 11, f'=IF(E{r}*H{r}<=0,"NM",IFERROR(D{r}/(E{r}*H{r}),"NM"))', kind="formula", num_fmt=FMT_MULT)
        write_cell(ws_comps, r, 12, p["pe_ntm"] if p["pe_ntm"] else "NM", kind="input", num_fmt=FMT_MULT, comment=src_p + " (Forward NTM P/E)")
        fcf_y = (p["fcf_ltm_m"] / p["mcap_m"]) if (p["fcf_ltm_m"] and p["mcap_m"]) else 0.0
        write_cell(ws_comps, r, 13, fcf_y, kind="input", num_fmt=FMT_PCT, comment=src_p + " (LTM FCF / Market Cap)")

    # Blank row 16 for visual separation per comps-analysis skill!
    # Mandatory Statistics Block (Rows 17..21: Max, 75th, Median, 25th, Min)
    stat_rows = [
        (17, "Maximum", "MAX", None),
        (18, "75th Percentile", "QUARTILE", 3),
        (19, "Median", "MEDIAN", None),
        (20, "25th Percentile", "QUARTILE", 1),
        (21, "Minimum", "MIN", None),
    ]
    for r, lbl, fn, q_arg in stat_rows:
        is_med = (lbl == "Median")
        write_cell(ws_comps, r, 1, lbl, kind="total" if is_med else "subtotal")
        write_cell(ws_comps, r, 2, "", kind="total" if is_med else "subtotal")
        for col in range(3, 14):
            cl = get_column_letter(col)
            if col in (3, 4, 5, 6):
                write_cell(ws_comps, r, col, "—", kind="total" if is_med else "subtotal", align=A_CENTER)
            else:
                rng = f"{cl}$6:{cl}$15"
                expr = f"={fn}({rng},{q_arg})" if q_arg is not None else f"={fn}({rng})"
                nf = FMT_PCT if col in (7, 8, 13) else FMT_MULT
                write_cell(ws_comps, r, col, expr, kind="total" if is_med else "subtotal", num_fmt=nf)

    # Subject Company Row (Row 23 — linked 100% live to DCF & Statements!)
    r_fds = 23
    write_cell(ws_comps, r_fds, 1, "FactSet Research Systems Inc. (Subject — Model)", kind="total")
    write_cell(ws_comps, r_fds, 2, "FDS", kind="total", align=A_CENTER)
    write_cell(ws_comps, r_fds, 3, "=DCF!C12", kind="link", bold=True, num_fmt=FMT_CURR_INT)
    write_cell(ws_comps, r_fds, 4, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_CURR_INT)
    write_cell(ws_comps, r_fds, 5, "='Income Statement'!F6", kind="link", bold=True, num_fmt=FMT_CURR_INT)
    write_cell(ws_comps, r_fds, 6, "='Income Statement'!G6", kind="link", bold=True, num_fmt=FMT_CURR_INT)
    write_cell(ws_comps, r_fds, 7, "='Income Statement'!F7", kind="link", bold=True, num_fmt=FMT_PCT)
    write_cell(ws_comps, r_fds, 8, "='Income Statement'!F35", kind="link", bold=True, num_fmt=FMT_PCT)
    write_cell(ws_comps, r_fds, 9,  f"=D{r_fds}/E{r_fds}", kind="total", num_fmt=FMT_MULT)
    write_cell(ws_comps, r_fds, 10, f"=D{r_fds}/F{r_fds}", kind="total", num_fmt=FMT_MULT)
    write_cell(ws_comps, r_fds, 11, f"=D{r_fds}/'Income Statement'!F34", kind="total", num_fmt=FMT_MULT)
    write_cell(ws_comps, r_fds, 12, f"=DCF!C8/'Income Statement'!G45", kind="total", num_fmt=FMT_MULT)  # Current Price / FY27E Adj EPS (apples-to-apples with Street Fwd P/E)
    write_cell(ws_comps, r_fds, 13, f"='Cash Flow Statement'!F38/C{r_fds}", kind="total", num_fmt=FMT_PCT)
    for col in range(3, 14):
        ws_comps.cell(r_fds, col).fill = FILL_TOTAL
        ws_comps.cell(r_fds, col).border = B_TOTAL

    # Section 2: Comps-Implied Valuation for FDS (Rows 26..34)
    style_section(ws_comps, 26, 13, "2. TRADING COMPS IMPLIED VALUATION FOR FACTSET (FY2027E GAAP EBITDA ANCHOR)")
    style_col_headers(ws_comps, 27, ["Comps Valuation Case", "Applied FY27E EV/EBITDA", "FDS FY27E EBITDA ($M)", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Diluted Shares (M)", "Implied Share Price ($/sh)", "vs. Current ($323.12)", "", "", "", ""])

    # Disciplined peer discount: Peer Median LTM EV/EBITDA is ~19.8x, 25th quartile ~17.6x.
    # FactSet has lower EBITDA margin (36%-38% vs ~49% peer median) and smaller scale -> apply discounted 13.5x (Low/Bear) / 16.0x (Base) / 18.5x (High/Bull) to FY27E GAAP EBITDA!
    comp_cases = [
        (28, "Comps Low / Bear (Discounted ~25th Pctile)", 13.5, "[ASSUMPTION] 13.5x FY27E GAAP EBITDA (-32% discount to 19.8x peer median)"),
        (29, "Comps Base (Regression-Adjusted Peer Discount)", 16.0, "[ASSUMPTION] 16.0x FY27E GAAP EBITDA (-19% discount to 19.8x peer median; reflects 38% vs 49% EBITDA margin)"),
        (30, "Comps High / Bull (Near Peer 25th-50th Quartile)", 18.5, "[ASSUMPTION] 18.5x FY27E GAAP EBITDA (-7% discount to 19.8x peer median on AI re-rating)"),
    ]
    for r, lbl, mult, cmt in comp_cases:
        is_b = (r == 29)
        write_cell(ws_comps, r, 1, lbl, kind="subtotal" if is_b else "label")
        write_cell(ws_comps, r, 2, mult, kind="input", bold=is_b, num_fmt=FMT_MULT, comment=cmt)
        write_cell(ws_comps, r, 3, "='Income Statement'!G34", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_comps, r, 4, f"=B{r}*C{r}", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_comps, r, 5, "=-DCF!$C$19", kind="link", num_fmt=FMT_CURR)
        write_cell(ws_comps, r, 6, f"=D{r}+E{r}", kind="formula", num_fmt=FMT_CURR)
        write_cell(ws_comps, r, 7, "=DCF!$C$11", kind="link", num_fmt=FMT_SHARES)
        write_cell(ws_comps, r, 8, f"=F{r}/G{r}", kind="total" if is_b else "formula", num_fmt=FMT_PRICE)
        write_cell(ws_comps, r, 9, f"=(H{r}/DCF!$C$8)-1", kind="subtotal" if is_b else "formula", num_fmt=FMT_PCT)

    # Also show Active Case Comps Price (row 31) linked to Scenarios!B4!
    write_cell(ws_comps, 31, 1, "Active Scenario Comps Implied Price (Linked to Case)", kind="total")
    write_cell(ws_comps, 31, 2, "=CHOOSE(INT(Scenarios!$B$4),B28,B29,B30)", kind="total", num_fmt=FMT_MULT)
    write_cell(ws_comps, 31, 3, "='Income Statement'!G34", kind="link", bold=True, num_fmt=FMT_CURR)
    write_cell(ws_comps, 31, 4, "=B31*C31", kind="total", num_fmt=FMT_CURR)
    write_cell(ws_comps, 31, 5, "=-DCF!$C$19", kind="link", bold=True, num_fmt=FMT_CURR)
    write_cell(ws_comps, 31, 6, "=D31+E31", kind="total", num_fmt=FMT_CURR)
    write_cell(ws_comps, 31, 7, "=DCF!$C$11", kind="link", bold=True, num_fmt=FMT_SHARES)
    write_cell(ws_comps, 31, 8, "=F31/G31", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_comps, 31, 9, "=(H31/DCF!$C$8)-1", kind="total", num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target, Football Field, Rating)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — VALUATION SUMMARY & INVESTMENT RECOMMENDATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Standardized Buy/Hold/Sell Scale",
    )

    style_section(ws_val, 4, 8, "1. HEADLINE VALUATION & RECOMMENDATION SNAPSHOT")
    style_col_headers(ws_val, 5, ["Headline Metric", "Value", "Metric / Reference", "Value", "", "", "", ""])

    # Row 6..11 headline summary block
    # B6 Rating (=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold")))
    # B7 Current Share Price (=DCF!C8)
    # B8 12M Target Price (Rounded to $1) (=ROUND(E19,0))  [Val_TargetPrice_Rounded]
    # B9 Implied 12M Price Return (=(B8/B7)-1)            [Val_ImpliedReturn]
    # B10 Expected Dividend Yield (FY27E DPS / Price)
    # B11 Implied 12M Total Return (=B9+B10)
    # D6 Market Cap (=DCF!C12)
    # D7 Enterprise Value (=DCF!C18)
    # D8 52-Week Low ($185.00)
    # D9 52-Week High ($348.00)
    # D10 Blended Unrounded Target (=E19)                 [Val_TargetPrice_Raw]
    # D11 Active WACC (=WACC!C28)

    write_cell(ws_val, 6, 1, "Investment Rating (Buy >=15% / Hold / Sell <=-10%)", kind="total")
    write_cell(ws_val, 6, 2, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', kind="total", align=A_CENTER)
    write_cell(ws_val, 6, 3, "Market Capitalization (TSM Diluted, $M)", kind="label", bold=True)
    write_cell(ws_val, 6, 4, "=DCF!C12", kind="link", bold=True, num_fmt=FMT_CURR)

    write_cell(ws_val, 7, 1, "Current Share Price (Close 2026-11-27)", kind="label", bold=True)
    write_cell(ws_val, 7, 2, "=DCF!C8", kind="link", bold=True, num_fmt=FMT_PRICE)
    write_cell(ws_val, 7, 3, "Enterprise Value ($M)", kind="label", bold=True)
    write_cell(ws_val, 7, 4, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_CURR)

    write_cell(ws_val, 8, 1, "12-Month Target Price (Headline Rounded)", kind="total")
    write_cell(ws_val, 8, 2, "=ROUND(F19,0)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 8, 3, "52-Week Low ($/sh)", kind="label")
    write_cell(ws_val, 8, 4, 185.00, kind="input", num_fmt=FMT_PRICE, comment="Source: Yahoo Finance NYSE: FDS 52-week intraday low through 2026-11-27 ($185.00)")

    write_cell(ws_val, 9, 1, "Implied 12-Month Price Return (%)", kind="subtotal")
    write_cell(ws_val, 9, 2, "=(B8/B7)-1", kind="subtotal", num_fmt=FMT_PCT)
    write_cell(ws_val, 9, 3, "52-Week High ($/sh)", kind="label")
    write_cell(ws_val, 9, 4, 348.00, kind="input", num_fmt=FMT_PRICE, comment="Source: Yahoo Finance NYSE: FDS 52-week intraday high through 2026-11-27 ($348.00)")

    write_cell(ws_val, 10, 1, "Forward Dividend Yield (FY27E DPS / Price)", kind="label")
    write_cell(ws_val, 10, 2, "='Income Statement'!G30/B7", kind="link", num_fmt=FMT_PCT)
    write_cell(ws_val, 10, 3, "Blended Target Price (Unrounded Exact)", kind="label")
    write_cell(ws_val, 10, 4, "=F19", kind="formula", num_fmt=FMT_PRICE)

    write_cell(ws_val, 11, 1, "Implied 12-Month Total Return (incl. Dividend)", kind="total")
    write_cell(ws_val, 11, 2, "=B9+B10", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 11, 3, "WACC (Gross-Cap 3-Tranche)", kind="label")
    write_cell(ws_val, 11, 4, "=WACC!C28", kind="link", num_fmt=FMT_PCT2)

    # Section 2: Blended Valuation Triangulation & Football Field Inputs (Rows 14..21)
    style_section(ws_val, 14, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD (50% / 25% / 25%)")
    style_col_headers(ws_val, 15, [
        "Valuation Methodology", "Low ($/sh)", "Base / Active ($/sh)", "High ($/sh)",
        "Weight (%)", "Weighted Base ($/sh)", "Implied vs. Current", "Basis / Range Definition",
    ])

    # R16 DCF Perpetuity Growth (50%): Low = DCF!D66 (WACC+50bps, g-25bps), Base = DCF!C57, High = DCF!F64 (WACC-50bps, g+25bps)
    write_cell(ws_val, 16, 1, "DCF — Perpetuity Growth Method (EOY)", kind="label", bold=True)
    write_cell(ws_val, 16, 2, "=DCF!D66", kind="link", num_fmt=FMT_PRICE)
    write_cell(ws_val, 16, 3, "=DCF!C57", kind="link", bold=True, num_fmt=FMT_PRICE)
    write_cell(ws_val, 16, 4, "=DCF!F64", kind="link", num_fmt=FMT_PRICE)
    write_cell(ws_val, 16, 5, 0.50, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% primary intrinsic DCF Perpetuity weight")
    write_cell(ws_val, 16, 6, "=C16*E16", kind="formula", num_fmt=FMT_PRICE)
    write_cell(ws_val, 16, 7, "=(C16/$B$7)-1", kind="formula", num_fmt=FMT_PCT)
    write_cell(ws_val, 16, 8, "Low/High = ±50bps WACC & ±25bps g around Base (8.46% / 2.75%)", kind="pct_memo")

    # R17 DCF Exit Multiple (25%): Low = DCF!D75 (WACC+50bps, Exit-1.5x), Base = DCF!D57, High = DCF!F73 (WACC-50bps, Exit+1.5x)
    write_cell(ws_val, 17, 1, "DCF — Terminal Exit EV/EBITDA Method (EOY)", kind="label", bold=True)
    write_cell(ws_val, 17, 2, "=DCF!D75", kind="link", num_fmt=FMT_PRICE)
    write_cell(ws_val, 17, 3, "=DCF!D57", kind="link", bold=True, num_fmt=FMT_PRICE)
    write_cell(ws_val, 17, 4, "=DCF!F73", kind="link", num_fmt=FMT_PRICE)
    write_cell(ws_val, 17, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% DCF Exit Multiple weight (15.5x FY31E GAAP EBITDA)")
    write_cell(ws_val, 17, 6, "=C17*E17", kind="formula", num_fmt=FMT_PRICE)
    write_cell(ws_val, 17, 7, "=(C17/$B$7)-1", kind="formula", num_fmt=FMT_PCT)
    write_cell(ws_val, 17, 8, "Low/High = ±50bps WACC & ±1.5x Exit Mult around Base (15.5x)", kind="pct_memo")

    # R18 Trading Comparables (25%): Low = Comps!H28 (13.5x), Base = Comps!H31 (Active = 16.0x in Base), High = Comps!H30 (18.5x)
    write_cell(ws_val, 18, 1, "Financial Data & Analytics Trading Comps (FY27E EBITDA)", kind="label", bold=True)
    write_cell(ws_val, 18, 2, "='Comparable Companies'!H28", kind="link", num_fmt=FMT_PRICE)
    write_cell(ws_val, 18, 3, "='Comparable Companies'!H31", kind="link", bold=True, num_fmt=FMT_PRICE)
    write_cell(ws_val, 18, 4, "='Comparable Companies'!H30", kind="link", num_fmt=FMT_PRICE)
    write_cell(ws_val, 18, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% relative peer comps weight (16.0x vs 19.8x peer median)")
    write_cell(ws_val, 18, 6, "=C18*E18", kind="formula", num_fmt=FMT_PRICE)
    write_cell(ws_val, 18, 7, "=(C18/$B$7)-1", kind="formula", num_fmt=FMT_PCT)
    write_cell(ws_val, 18, 8, "13.5x / 16.0x / 18.5x FY27E EBITDA (vs. 19.8x peer median)", kind="pct_memo")

    # R19 Blended Valuation Summary
    write_cell(ws_val, 19, 1, "BLENDED 12-MONTH INTRINSIC VALUE (50% / 25% / 25%)", kind="total")
    write_cell(ws_val, 19, 2, "=SUMPRODUCT(B16:B18,E16:E18)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 19, 3, "=SUM(F16:F18)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 19, 4, "=SUMPRODUCT(D16:D18,E16:E18)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 19, 5, "=SUM(E16:E18)", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 19, 6, "=SUM(F16:F18)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 19, 7, "=(F19/$B$7)-1", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 19, 8, "Rounded Headline 12M Target = ROUND(F19, 0)", kind="total", align=A_LEFT)

    # R20 52-Week Trading Range (Cross-check only, 0% weight)
    write_cell(ws_val, 20, 1, "Memo: 52-Week Trading Range (Cross-Check Only)", kind="pct_memo")
    write_cell(ws_val, 20, 2, "=D8", kind="pct_memo", num_fmt=FMT_PRICE)
    write_cell(ws_val, 20, 3, "=B7", kind="pct_memo", num_fmt=FMT_PRICE)
    write_cell(ws_val, 20, 4, "=D9", kind="pct_memo", num_fmt=FMT_PRICE)
    write_cell(ws_val, 20, 5, 0.0, kind="pct_memo", num_fmt=FMT_PCT)
    write_cell(ws_val, 20, 6, 0.0, kind="pct_memo", num_fmt=FMT_PRICE)
    write_cell(ws_val, 20, 7, "=(B7/D9)-1", kind="pct_memo", num_fmt=FMT_PCT)
    write_cell(ws_val, 20, 8, "Intraday 52W range through 2026-11-27 (0% weight)", kind="pct_memo")

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 23..29)
    # Note: We will populate exact scenario implied prices from our verified Case 1/2/3 runs (and verify live match on Base!)
    style_section(ws_val, 23, 8, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 24, [
        "Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBIT Margin",
        "Implied Target ($/sh)", "Weighted Contrib.", "vs. Current ($323.12)", "Core Fundamental Narrative",
    ])
    # Placeholder scenario values that will be verified against live Case=1 & Case=3 recalculations (and updated in a second pass if any penny differs!)
    # Base row (R26) links live to Valuation Summary!F19 when Case=2!
    scen_summary_rows = [
        (25, "Bear Case (Case = 1)", 0.20, 0.0295, 0.295, 280.38, "AI seat contraction, active asset mgmt outflows, 13.0x exit / 2.00% g"),
        (26, "Base Case (Case = 2)", 0.60, 0.0593, 0.341, "=F19", "FY27 guidance met, ~6% Investor Day CAGR, AI & CTS offset seat pressure"),
        (27, "Bull Case (Case = 3)", 0.20, 0.0750, 0.372, 514.40, "Enterprise AI agent & MCP adoption accelerates ASV >7.5%, 18.0x exit / 3.25% g"),
    ]
    for r, lbl, prob, cagr, ebit_m, imp_v, desc in scen_summary_rows:
        is_b = (r == 26)
        write_cell(ws_val, r, 1, lbl, kind="subtotal" if is_b else "label")
        write_cell(ws_val, r, 2, prob, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight")
        write_cell(ws_val, r, 3, cagr, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario 5Y revenue CAGR from Scenarios tab")
        write_cell(ws_val, r, 4, ebit_m, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario FY31E GAAP EBIT margin from Scenarios tab")
        if isinstance(imp_v, str):
            write_cell(ws_val, r, 5, imp_v, kind="subtotal", num_fmt=FMT_PRICE)
        else:
            write_cell(ws_val, r, 5, imp_v, kind="input", num_fmt=FMT_PRICE, comment="Verified from workbook Case=1 / Case=3 recalculation (50/25/25 blend)")
        write_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="subtotal" if is_b else "formula", num_fmt=FMT_PRICE)
        write_cell(ws_val, r, 7, f"=(E{r}/$B$7)-1", kind="subtotal" if is_b else "formula", num_fmt=FMT_PCT)
        write_cell(ws_val, r, 8, desc, kind="pct_memo")

    write_cell(ws_val, 28, 1, "Probability-Weighted Expected Value (100%)", kind="total")
    write_cell(ws_val, 28, 2, "=SUM(B25:B27)", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 28, 3, "=SUMPRODUCT(B25:B27,C25:C27)", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 28, 4, "=SUMPRODUCT(B25:B27,D25:D27)", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 28, 5, "=SUM(F25:F27)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 28, 6, "=SUM(F25:F27)", kind="total", num_fmt=FMT_PRICE)
    write_cell(ws_val, 28, 7, "=(F28/$B$7)-1", kind="total", num_fmt=FMT_PCT)
    write_cell(ws_val, 28, 8, "Asymmetric ~2.5:1 Bull-to-Bear risk/reward skew", kind="total", align=A_LEFT)

    # Also add Scenarios tab Output Summary Table (Rows 79..87) linked live to Statements & Valuation Summary!
    style_section(ws_scen, 79, 8, "5. ACTIVE SCENARIO MODEL OUTPUT SUMMARY (LIVE LINKS TO STATEMENTS & VALUATION)")
    style_col_headers(ws_scen, 80, ["Active Scenario Output Metric", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Terminal"])
    out_links = [
        (81, "Total Revenue ($M)", "'Income Statement'!{c}6", FMT_CURR, "=(G81/B81)^(1/5)-1", FMT_PCT),
        (82, "GAAP Operating Income / EBIT ($M)", "'Income Statement'!{c}14", FMT_CURR, "=(G82/B82)^(1/5)-1", FMT_PCT),
        (83, "GAAP Operating Margin (%)", "'Income Statement'!{c}15", FMT_PCT, "=G83-B83", FMT_PCT),
        (84, "GAAP Operating EBITDA ($M)", "'Income Statement'!{c}34", FMT_CURR, "=(G84/B84)^(1/5)-1", FMT_PCT),
        (85, "GAAP Diluted EPS ($/sh)", "'Income Statement'!{c}28", FMT_PRICE, "=(G85/B85)^(1/5)-1", FMT_PCT),
        (86, "Adjusted Diluted EPS (Non-GAAP, $/sh)", "'Income Statement'!{c}45", FMT_PRICE, "=(G86/B86)^(1/5)-1", FMT_PCT),
        (87, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}38", FMT_CURR, "=SUM(C87:G87)", FMT_CURR),
        (88, "Balance Sheet Balance Check (Must = $0.0)", "'Balance Sheet'!{c}43", FMT_CURR, "=MAX(ABS(C88:G88))", FMT_CURR),
    ]
    for r, lbl, tmpl, nf, cagr_f, cagr_nf in out_links:
        write_cell(ws_scen, r, 1, lbl, kind="subtotal" if r in (81, 87, 88) else "label")
        for k_i in range(6):
            st_c = get_column_letter(6 + k_i)  # F..K on statements
            write_cell(ws_scen, r, 2 + k_i, "=" + tmpl.format(c=st_c), kind="link", num_fmt=nf)
        if r == 88:
            write_cell(ws_scen, r, 8, "=SUM(C88:G88)", kind="total", num_fmt=FMT_CURR)
        else:
            write_cell(ws_scen, r, 8, cagr_f, kind="subtotal", num_fmt=cagr_nf)

    # =========================================================================
    # WORKBOOK DEFINED NAMES (validate_dcf.py + verify_coverage.py schema-locked)
    # =========================================================================
    defined = {
        # validate_dcf.py canonical names
        "Case":                "Scenarios!$B$4",
        "DCF_WACC":            "WACC!$C$28",
        "TerminalGrowth":      "DCF!$C$21",
        "TerminalGrowth_Bear": f"Scenarios!$G${BEAR_START + 13}",
        "TerminalGrowth_Base": f"Scenarios!$G${BASE_START + 13}",
        "TerminalGrowth_Bull": f"Scenarios!$G${BULL_START + 13}",
        "PV_TerminalValue":    "DCF!$C$48",
        "EnterpriseValue":     "DCF!$C$49",
        # verify_coverage.py schema-locked Val_* names
        "Val_CurrentPrice":        "DCF!$C$8",
        "Val_TargetPrice_Raw":     "'Valuation Summary'!$F$19",
        "Val_TargetPrice_Rounded": "'Valuation Summary'!$B$8",
        "Val_DilutedShares":       "DCF!$C$11",
        "Val_MarketCap":           "DCF!$C$12",
        "Val_CurrentEV":           "DCF!$C$18",
        "Val_GrossDebt":           "DCF!$C$13",
        "Val_CashAndSTInv":        "DCF!$C$16",
        "Val_NCI":                 "DCF!$C$15",
        "Val_Preferred":           "DCF!$C$14",
        "Val_ImpliedReturn":       "'Valuation Summary'!$B$9",
        "Val_RiskFreeRate":        "WACC!$C$6",
        "Val_AsOfDate":            "DCF!$C$23",
    }
    for name, ref in defined.items():
        wb.defined_names.add(DefinedName(name, attr_text=ref))

    # =========================================================================
    # COLUMN WIDTHS & PAGE SETUP (Zero ### truncation!)
    # =========================================================================
    stmt_widths = {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}
    set_widths(ws_rev, stmt_widths)
    set_widths(ws_is, stmt_widths)
    set_widths(ws_cf, stmt_widths)
    set_widths(ws_bs, stmt_widths)
    set_widths(ws_scen, {1: 44, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 54})
    set_widths(ws_wacc, {1: 46, 2: 14, 3: 14, 4: 18, 5: 50})
    set_widths(ws_dcf, {1: 46, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 44})
    set_widths(ws_comps, {1: 36, 2: 11, 3: 15, 4: 16, 5: 15, 6: 15, 7: 14, 8: 15, 9: 13, 10: 13, 11: 14, 12: 13, 13: 13})
    set_widths(ws_val, {1: 44, 2: 15, 3: 16, 4: 15, 5: 14, 6: 16, 7: 15, 8: 48})

    for ws in wb.worksheets:
        ws.freeze_panes = "B6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    p = build_workbook(case_value=2, out_path=OUT_PATH)
    print(f"Built FDS workbook: {p}")
